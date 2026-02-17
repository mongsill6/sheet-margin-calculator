/**
 * sheet-margin-calculator - Config.gs
 * 설정값 및 채널별 수수료 프리셋
 */

const CONFIG = {
  // 시트 이름
  SHEET_INPUT: '마진계산',
  SHEET_DASHBOARD: '대시보드',

  // 입력 시트 컬럼 (1-indexed)
  COL: {
    SKU: 1,
    PRODUCT_NAME: 2,
    COST_PRICE: 3,       // 원가
    SELLING_PRICE: 4,    // 판매가
    CHANNEL: 5,          // 판매채널
    COMMISSION_RATE: 6,  // 수수료율(%)
    MARGIN_AMOUNT: 7,    // 마진액
    MARGIN_RATE: 8,      // 마진율(%)
    TARGET_MARGIN: 9,    // 목표마진율(%)
    REQUIRED_PRICE: 10,  // 필요판매가
  },

  // 헤더 행
  HEADER_ROW: 1,
  DATA_START_ROW: 2,

  // 채널별 수수료 프리셋 (%)
  CHANNEL_PRESETS: {
    '쿠팡': 10.8,
    '쿠팡로켓': 35.0,
    '네이버스마트스토어': 5.6,
    '네이버브랜드스토어': 5.6,
    '11번가': 13.0,
    'G마켓': 13.0,
    '옥션': 13.0,
    '위메프': 12.0,
    '티몬': 12.0,
    'SSG': 13.0,
    '롯데ON': 13.0,
    '카카오톡스토어': 3.3,
    '자사몰': 0.0,
  },

  // 대시보드 차트 설정
  CHART: {
    WIDTH: 600,
    HEIGHT: 400,
  }
};
