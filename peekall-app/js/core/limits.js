// 바로뷰(PeekAll) — 리소스 안전 한도 (문서뷰어 설계 기준 §5.4)
export const LIMITS = Object.freeze({
  MAX_FILE_BYTES: 200 * 1024 * 1024,        // 입력 파일 최대 200MB
  TEXT_MAX_BYTES: 20 * 1024 * 1024,         // 텍스트 편집 최대 20MB
  ZIP_MAX_ENTRIES: 5000,                    // ZIP 항목 수 최대 5,000개
  ZIP_MAX_ENTRY_BYTES: 100 * 1024 * 1024,   // ZIP 항목 하나 최대 100MB
  ZIP_MAX_TOTAL_BYTES: 500 * 1024 * 1024,   // ZIP 전체 압축 해제 최대 500MB
  ZIP_MAX_RATIO: 100,                       // 압축비 100:1 초과 차단
  ZIP_RATIO_MIN_BYTES: 1024 * 1024,         // 압축비 검사는 해제 크기 1MB 이상 항목에만 적용(작은 파일 오탐 방지)
  MAX_IMAGE_PIXELS: 50_000_000,             // 이미지 5,000만 화소 초과 시 디코딩 거부
  PDF_MAX_PAGES: 1000,                      // PDF 1,000쪽 초과 시 안내 + 한 쪽씩 지연 렌더
});
