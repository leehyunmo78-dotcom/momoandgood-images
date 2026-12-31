// 바로뷰(PeekAll) — 오프라인 PDF 보기 (pdfjs-dist 6.5.438, Apache-2.0 — 로컬 vendor 번들)
// 보안: enableScripting:false, isEvalSupported:false, PDF 내장 JavaScript·자동 링크·첨부 실행 경로 없음.
// 100% 로컬: 표준 글꼴/CMap/WASM 데이터는 Service Worker 캐시(Cache Storage)에서만 읽습니다(네트워크 0, CSP connect-src 'none').
import { AppError, CODES } from './errors.js';

const PDF_BASE = new URL('../../vendor/pdf/', import.meta.url).href;

let pdfjsLibPromise = null;
let readyWait = null;

/** Service Worker 프리캐시(pdf 자산 포함)가 준비될 때까지 잠깐 기다림 (최대 3초) */
export async function ensurePdfAssetsReady() {
  if (!readyWait) {
    readyWait = (async () => {
      try {
        if (typeof navigator !== 'undefined' && navigator.serviceWorker && navigator.serviceWorker.ready) {
          await Promise.race([navigator.serviceWorker.ready, new Promise((res) => setTimeout(res, 3000))]);
        }
      } catch (_) { /* SW 미지원 환경: 캐시가 없으면 자산 없이 렌더 시도 */ }
    })();
  }
  return readyWait;
}

async function getPdfjs() {
  if (!pdfjsLibPromise) {
    pdfjsLibPromise = import('../../vendor/pdf/pdf.min.mjs').then((lib) => {
      lib.GlobalWorkerOptions.workerSrc = new URL('../../vendor/pdf/pdf.worker.min.mjs', import.meta.url).href;
      return lib;
    });
  }
  return pdfjsLibPromise;
}

async function readCachedAsset(kind, filename) {
  const dir = kind === 'cMapUrl' ? 'cmaps/' : kind === 'standardFontDataUrl' ? 'standard_fonts/' : 'wasm/';
  const safeName = String(filename).replace(/[^A-Za-z0-9._-]/g, '');
  if (!safeName) throw new Error('bad asset name');
  const url = new URL(dir + safeName, PDF_BASE).href;
  if (typeof caches !== 'undefined') {
    try {
      const names = await caches.keys();
      for (const n of names) {
        const cache = await caches.open(n);
        const res = await cache.match(url);
        if (res) return new Uint8Array(await res.arrayBuffer());
      }
    } catch (_) { /* Cache API 불가(비보안 컨텍스트 등) → 아래에서 실패 처리 */ }
  }
  throw new Error('PDF asset not cached: ' + safeName);
}

class LocalBinaryDataFactory {
  // pdf.js는 BinaryDataFactory 옵션에 '클래스(생성자)'를 받아 new 로 생성합니다.
  constructor(_opts) { /* cMapUrl/standardFontDataUrl/wasmUrl 옵션은 필요하지 않음(캐시에서 직접 읽음) */ }
  fetch({ kind, filename }) {
    return readCachedAsset(kind, filename);
  }
}

export class PdfSession {
  /**
   * @param {{scrollEl:HTMLElement, stageEl:HTMLElement, askPassword:(kind:'need'|'wrong')=>Promise<string|null>, onPageChange?:Function, onZoomChange?:Function, onNotice?:Function}} opts
   */
  constructor(opts) {
    this.scrollEl = opts.scrollEl;
    this.stageEl = opts.stageEl;
    this.askPassword = opts.askPassword;
    this.onPageChange = opts.onPageChange || (() => {});
    this.onZoomChange = opts.onZoomChange || (() => {});
    this.onNotice = opts.onNotice || (() => {});
    this.doc = null;
    this.loadingTask = null;
    this.renderTask = null;
    this.renderToken = 0;
    this.page = 1;
    this.numPages = 0;
    this.zoomMul = 1;
    this.canvas = null;
    this.destroyed = false;
  }

  /** @param {Uint8Array} bytes */
  async load(bytes) {
    const lib = await getPdfjs();
    await ensurePdfAssetsReady();
    this.lib = lib;
    let passwordCanceled = false;
    const loadingTask = lib.getDocument({
      data: bytes,
      cMapUrl: new URL('cmaps/', PDF_BASE).href,
      cMapPacked: true,
      useSystemFonts: true,
      wasmUrl: new URL('wasm/', PDF_BASE).href,
      useWorkerFetch: false,
      BinaryDataFactory: LocalBinaryDataFactory,
      enableScripting: false,
      isEvalSupported: false,
      disableAutoFetch: true,
      disableStream: true,
      stopAtErrors: false,
      verbosity: 0,
    });
    this.loadingTask = loadingTask;
    loadingTask.onPassword = (updatePassword, reason) => {
      Promise.resolve(this.askPassword(reason === 2 ? 'wrong' : 'need'))
        .then((pw) => {
          if (pw == null) {
            passwordCanceled = true;
            try { loadingTask.destroy(); } catch (_) { /* noop */ }
            return;
          }
          updatePassword(String(pw));
        })
        .catch(() => {
          passwordCanceled = true;
          try { loadingTask.destroy(); } catch (_) { /* noop */ }
        });
    };
    try {
      this.doc = await loadingTask.promise;
    } catch (e) {
      if (passwordCanceled) throw new AppError(CODES.ENCRYPTED, 'pdf.passwordCanceled');
      const name = (e && e.name) || '';
      if (name === 'PasswordException' || /password/i.test(name)) throw new AppError(CODES.ENCRYPTED, 'err.DVE-104');
      if (name === 'InvalidPDFException') throw new AppError(CODES.CORRUPT, 'pdf.invalid');
      throw new AppError(CODES.CORRUPT, 'pdf.loadFail', {}, String((e && e.message) || e).slice(0, 140));
    }
    this.numPages = this.doc.numPages || 0;
    if (!this.numPages) throw new AppError(CODES.CORRUPT, 'pdf.invalid');
    this.page = 1;
    this.zoomMul = 1;
  }

  async renderCurrent() {
    if (this.destroyed || !this.doc) return;
    if (this.renderTask) {
      try { this.renderTask.cancel(); } catch (_) { /* noop */ }
      this.renderTask = null;
    }
    const token = ++this.renderToken;
    let page;
    try {
      page = await this.doc.getPage(this.page);
    } catch (e) {
      throw new AppError(CODES.CORRUPT, 'pdf.renderFail', {}, String((e && e.message) || e).slice(0, 140));
    }
    if (token !== this.renderToken || this.destroyed) return;

    const base = page.getViewport({ scale: 1 });
    // v3.1: 좌우 여백을 실제 스크롤 상자 패딩에서 계산 — 뷰어 화면 폭을 최대한 꽉 차게 사용
    let inset = 36;
    try {
      const cs = window.getComputedStyle(this.scrollEl);
      inset = (parseFloat(cs.paddingLeft) || 0) + (parseFloat(cs.paddingRight) || 0) + 6;
    } catch (_) { /* noop */ }
    const hostW = Math.max(240, (this.scrollEl.clientWidth || 800) - inset);
    const fitScale = Math.min(2.6, hostW / base.width);
    const scale = Math.max(0.15, Math.min(6, fitScale * this.zoomMul));
    const viewport = page.getViewport({ scale });
    // HiDPI(Retina·휴대폰) 선명 렌더링: 기기 화소비(devicePixelRatio)만큼 캔버스를 키우고 CSS 크기는 그대로 둔다 (최대 3배)
    const dpr = Math.min(window.devicePixelRatio || 1, 3);
    // 캔버스 최대 면적 제한 (약 60M 픽셀) — 초대형 페이지로 인한 메모리 폭주 방지
    let outScale = dpr;
    const maxArea = 60_000_000;
    if (viewport.width * viewport.height * outScale * outScale > maxArea) {
      outScale = Math.max(1, Math.sqrt(maxArea / (viewport.width * viewport.height)));
    }
    const canvas = document.createElement('canvas');
    canvas.className = 'pdf-canvas';
    canvas.width = Math.max(1, Math.floor(viewport.width * outScale));
    canvas.height = Math.max(1, Math.floor(viewport.height * outScale));
    canvas.style.width = `${Math.floor(viewport.width)}px`;
    canvas.style.height = `${Math.floor(viewport.height)}px`;
    const ctx = canvas.getContext('2d', { alpha: false });
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, canvas.width, canvas.height);

    this.canvas = canvas;
    this.stageEl.replaceChildren(canvas);
    this.onPageChange(this.page, this.numPages, true);

    const task = page.render({
      canvasContext: ctx,
      viewport,
      transform: outScale !== 1 ? [outScale, 0, 0, outScale, 0, 0] : null,
    });
    this.renderTask = task;
    try {
      await task.promise;
    } catch (e) {
      if (e && e.name === 'RenderingCancelledException') return;
      if (token !== this.renderToken) return;
      throw new AppError(CODES.CORRUPT, 'pdf.renderFail', {}, String((e && e.message) || e).slice(0, 140));
    }
    if (token !== this.renderToken || this.destroyed) return;
    this.onPageChange(this.page, this.numPages, false);
    this.onZoomChange(this.zoomMul);
  }

  async goTo(pageNum) {
    const n = Math.floor(Number(pageNum));
    if (!Number.isFinite(n) || n < 1 || n > this.numPages) return;
    this.page = n;
    await this.renderCurrent();
    if (this.scrollEl) { this.scrollEl.scrollTop = 0; this.scrollEl.scrollLeft = 0; }
  }

  async setZoom(mul) {
    // v3.1: 핀치 줌 상한 300%까지 허용 (툴바 버튼은 앱에서 50~250%로 제한)
    this.zoomMul = Math.max(0.5, Math.min(3.0, Number(mul) || 1));
    await this.renderCurrent();
  }

  /** 인쇄용 현재 페이지 이미지 (data URL) */
  getPrintImage() {
    try {
      return this.canvas ? this.canvas.toDataURL('image/png') : null;
    } catch (_) {
      return null;
    }
  }

  /** 전체 페이지 인쇄용: 화면 캔버스를 건드리지 않고 지정 쪽을 별도 캔버스에 그려 PNG data URL 반환 */
  async renderPageForPrint(pageNum, targetWidth = 1100) {
    if (this.destroyed || !this.doc) return null;
    const n = Math.max(1, Math.min(this.numPages || 1, Math.floor(Number(pageNum) || 1)));
    let page;
    try { page = await this.doc.getPage(n); } catch (_) { return null; }
    const base = page.getViewport({ scale: 1 });
    let scale = Math.min(4, Math.max(0.3, targetWidth / Math.max(1, base.width)));
    let viewport = page.getViewport({ scale });
    const maxArea = 12_000_000;
    if (viewport.width * viewport.height > maxArea) {
      scale *= Math.sqrt(maxArea / (viewport.width * viewport.height));
      viewport = page.getViewport({ scale });
    }
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.floor(viewport.width));
    canvas.height = Math.max(1, Math.floor(viewport.height));
    const ctx = canvas.getContext('2d', { alpha: false });
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    try {
      await page.render({ canvasContext: ctx, viewport }).promise;
      return canvas.toDataURL('image/png');
    } catch (_) {
      return null;
    }
  }

  destroy() {
    this.destroyed = true;
    this.renderToken++;
    if (this.renderTask) { try { this.renderTask.cancel(); } catch (_) { /* noop */ } this.renderTask = null; }
    if (this.doc) { try { this.doc.destroy(); } catch (_) { /* noop */ } this.doc = null; }
    if (this.loadingTask) { try { this.loadingTask.destroy(); } catch (_) { /* noop */ } this.loadingTask = null; }
    this.canvas = null;
  }
}
