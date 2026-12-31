// 바로뷰(PeekAll) — 오류 코드 정의
// 오류 코드 규칙: 내부 코드(DVE-1xx)를 화면에 작게 표시해, 사용자가 화면 사진만 보내면 원인을 알 수 있게 합니다.
// (외부 전송·서버 없음 — 100% 로컬)

export const CODES = Object.freeze({
  HUGE: 'DVE-101',      // 파일/리소스 한도 초과 (파일 200MB, 텍스트 20MB, 이미지 5,000만 화소)
  ZIPBOMB: 'DVE-102',   // 압축폭탄 의심 — 압축 해제 한도 초과
  CORRUPT: 'DVE-103',   // 손상되었거나 올바르지 않은 형식
  ENCRYPTED: 'DVE-104', // 암호 보호 (PDF 비밀번호, 암호 ZIP 등)
  PHASE2: 'DVE-105',    // Phase 2/3 예정 형식 (.docx/.xlsx/.pptx/.hwpx/.hwp 등)
  UNSAFE: 'DVE-106',    // 안전 차단 (실행 파일, DOCTYPE/ENTITY, 확장자 위장 등)
  UNKNOWN: 'DVE-107',   // 예상하지 못한 처리 오류
});

export class AppError extends Error {
  /**
   * @param {string} code DVE-1xx
   * @param {string} [key] i18n 메시지 키 (기본값: err.<code>)
   * @param {object} [params] 메시지 치환값
   * @param {string} [detail] 개발용 상세(화면에는 코드와 함께 작게 표시)
   */
  constructor(code, key = null, params = null, detail = null) {
    super(`${code}${detail ? ' · ' + detail : ''}`);
    this.name = 'AppError';
    this.code = code;
    this.key = key || `err.${code}`;
    this.params = params || {};
    this.detail = detail || '';
  }
}

export function isAppError(e) {
  return !!e && typeof e === 'object' && e.name === 'AppError' && typeof e.code === 'string';
}

/** 어떤 예외든 AppError로 감싸 사용자 메시지+코드를 보장한다. */
export function toAppError(e, fallbackCode = CODES.UNKNOWN) {
  if (isAppError(e)) return e;
  const detail = e && e.message ? String(e.message).slice(0, 200) : '';
  return new AppError(fallbackCode, null, {}, detail);
}
