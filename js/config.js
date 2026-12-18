/**
 * 변환 기준표 (설정)
 * ------------------------------------------------------------
 * PDF 양식이나 분류 체계가 바뀌면 이 파일만 고치면 됩니다.
 * 실제 업무 데이터나 개인정보는 넣지 마세요.
 */

/** ① 교학팀 주간업무 시트의 파트 표시 순서 (기존 엑셀 기준) */
export const PART_ORDER = [
  '규정/점검', 'BK21사업', '학사/학적', '입시', '논문',
  '장학/학자금대출', '실험실습비', '교원인사', '원우회',
];

/**
 * PDF의 [대상/분류] 중 "분류" → 파트 변환 규칙. 위에서부터 먼저 맞는 규칙을 씁니다.
 * 분류가 없으면 업무명으로 한 번 더 판단합니다. 둘 다 안 맞으면 "미분류"로 표시됩니다.
 */
export const PART_RULES = [
  [/설치운영|규정|정원/, '규정/점검'],
  [/BK21/i, 'BK21사업'],
  [/학사|학적|성적|학점/, '학사/학적'],
  [/입시|모집|입학/, '입시'],
  [/논문/, '논문'],
  [/장학|학자금|대출/, '장학/학자금대출'],
  [/실험실습/, '실험실습비'],
  [/교원|인사|강사/, '교원인사'],
  [/원우회/, '원우회'],
];

/** PDF의 [대상/분류] 중 "대상" → 엑셀 "대상" 열 표기 */
export const TARGET_MAP = {
  '일반대학원 및 미래인재융합대학원': '공통',
  '일반대학원': '일반대학원',
  '미래인재융합대학원': '미래인재융합대학원',
  '대학원': '일반대학원',
};

/** 국책사업 종류. PDF [ ] 안의 앞부분으로 판별합니다. */
export const NATIONAL_KINDS = {
  koica: {
    sheet: '⑤KOICA사업', tab: '⑤ KOICA', roman: 'Ⅰ', title: 'KOICA 전문인재 양성프로그램',
    summaryLabel: 'KOICA 전문인재 양성프로그램', codeColumn: false, detect: /^KOICA/i,
  },
  innov: {
    sheet: '⑥대학혁신지원사업', tab: '⑥ 대학혁신', roman: 'Ⅱ', title: '대학혁신지원사업',
    summaryLabel: '대학혁신지원사업', codeColumn: true, detect: /^대학혁신/,
  },
  glocal: {
    sheet: '⑦글로컬사업', tab: '⑦ 글로컬', roman: 'Ⅲ', title: '글로컬사업',
    summaryLabel: '글로컬사업', codeColumn: true, detect: /^글로컬/,
  },
  anchor: {
    sheet: '⑧앵커사업', tab: '⑧ 앵커', roman: 'Ⅳ', title: '앵커사업 (Ⅰ-②)',
    summaryLabel: '앵커 사업 (Ⅰ-②)', codeColumn: false, detect: /^앵커/,
  },
};
export const NATIONAL_ORDER = ['koica', 'innov', 'glocal', 'anchor'];

/** 국책사업 시트 안의 ▷ 그룹 제목 (과제번호 기준). 목록에 없는 과제번호는 "그룹 미지정"으로 표시됩니다. */
export const NATIONAL_GROUPS = {
  koica: [{ name: '▷ KOICA 국제개발협력 인재양성', codes: ['KOICA'] }],
  innov: [{ name: '▷ 미래 연구 인재 양성', codes: ['113', '114', '115', '171'] }],
  glocal: [
    { name: '▷ B12. 웰에이징대학원 신설', codes: ['B121', 'B122', 'B123'] },
    { name: '▷ B13. Top-tier 연구소 육성', codes: ['B133'] },
  ],
  anchor: [
    { name: '▷ 1. MECA 교육·연구 공간 고도화', codes: ['A2-030'] },
    { name: '▷ 2. MECA 맞춤형 연구 활동 지원', codes: ['A2-031', 'A2-032', 'A2-033'] },
    { name: '▷ 3. MECA 맞춤형 교육과정 개발·운영', codes: ['A2-034', 'A2-035', 'A2-036'] },
    { name: '▷ 4. 산학연 협력기반 재직자 역량 강화', codes: ['A2-037', 'A2-038'] },
    { name: '▷ 5. 글로벌 필드 챌린지(GFC)', codes: ['A2-039'] },
  ],
};

/** 진행상태 선택지 (기존 엑셀 사용값) */
export const STATUS_OPTIONS = ['진행중', '운영완료', '착수전'];

/** PDF 레이아웃 기준 (A4 가로, pt 단위). 양식이 바뀌면 조정하세요. */
export const PDF_LAYOUT = {
  gubunMaxX: 70,      // 이보다 왼쪽: "구분" 열 (신규/진행/업무)
  dateMinX: 630,      // 이보다 오른쪽: 중간보고일·완료예정일 열
  lineTolerance: 2,   // 같은 줄로 볼 y 오차
  spaceRatio: 0.25,   // 글자 간격이 글자크기 × 이 값보다 크면 띄어쓰기로 판단
};

/** 월별 실적 열 순서 (2026학년도 3월 ~ 2월) */
export const MONTHS = ['3월', '4월', '5월', '6월', '7월', '8월', '9월', '10월', '11월', '12월', '1월', '2월'];
