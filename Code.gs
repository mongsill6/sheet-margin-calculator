/**
 * sheet-margin-calculator - Code.gs
 * 마진율/원가/판매가 자동 계산 대시보드
 * 
 * @author mongsill6
 * @license MIT
 */

// ─── 메뉴 ───
function onOpen() {
  SpreadsheetApp.getUi().createMenu('💰 마진 계산기')
    .addItem('📊 시트 초기화', 'initSheet')
    .addItem('🔄 전체 재계산', 'recalculateAll')
    .addItem('📈 대시보드 생성', 'createDashboard')
    .addSeparator()
    .addItem('📋 채널 수수료 안내', 'showChannelPresets')
    .addToUi();
}

// ─── 시트 초기화 ───
function initSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG.SHEET_INPUT);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_INPUT);
  }

  // 헤더 설정
  const headers = [
    'SKU', '상품명', '원가', '판매가', '판매채널',
    '수수료율(%)', '마진액', '마진율(%)', '목표마진율(%)', '필요판매가'
  ];
  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setValues([headers]);
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#4285f4');
  headerRange.setFontColor('#ffffff');
  headerRange.setHorizontalAlignment('center');

  // 컬럼 너비
  [80, 200, 100, 100, 140, 100, 100, 100, 110, 110].forEach((w, i) => {
    sheet.setColumnWidth(i + 1, w);
  });

  // 숫자 서식
  const C = CONFIG.COL;
  sheet.getRange(2, C.COST_PRICE, 500).setNumberFormat('#,##0');
  sheet.getRange(2, C.SELLING_PRICE, 500).setNumberFormat('#,##0');
  sheet.getRange(2, C.COMMISSION_RATE, 500).setNumberFormat('0.0');
  sheet.getRange(2, C.MARGIN_AMOUNT, 500).setNumberFormat('#,##0');
  sheet.getRange(2, C.MARGIN_RATE, 500).setNumberFormat('0.0');
  sheet.getRange(2, C.TARGET_MARGIN, 500).setNumberFormat('0.0');
  sheet.getRange(2, C.REQUIRED_PRICE, 500).setNumberFormat('#,##0');

  // 채널 드롭다운
  const channels = Object.keys(CONFIG.CHANNEL_PRESETS);
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(channels, true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, C.CHANNEL, 500).setDataValidation(rule);

  // 결과 컬럼 배경
  sheet.getRange(2, C.MARGIN_AMOUNT, 500, 2).setBackground('#e8f5e9');
  sheet.getRange(2, C.REQUIRED_PRICE, 500).setBackground('#fff3e0');

  // 보호 (결과 컬럼 경고)
  sheet.getRange(2, C.MARGIN_AMOUNT, 500, 2).setNote('자동 계산 영역');
  sheet.getRange(2, C.REQUIRED_PRICE, 500).setNote('자동 계산 영역');

  SpreadsheetApp.getUi().alert('✅ 마진 계산 시트가 초기화되었습니다!');
}

// ─── 편집 트리거 ───
function onEdit(e) {
  const sheet = e.source.getActiveSheet();
  if (sheet.getName() !== CONFIG.SHEET_INPUT) return;

  const row = e.range.getRow();
  const col = e.range.getColumn();
  if (row < CONFIG.DATA_START_ROW) return;

  const C = CONFIG.COL;

  // 채널 선택 시 수수료율 자동 입력
  if (col === C.CHANNEL) {
    const channel = e.value;
    if (channel && CONFIG.CHANNEL_PRESETS[channel] !== undefined) {
      sheet.getRange(row, C.COMMISSION_RATE).setValue(CONFIG.CHANNEL_PRESETS[channel]);
    }
  }

  // 원가/판매가/수수료율/목표마진 변경 시 재계산
  if ([C.COST_PRICE, C.SELLING_PRICE, C.COMMISSION_RATE, C.CHANNEL, C.TARGET_MARGIN].includes(col)) {
    calculateRow(sheet, row);
  }
}

// ─── 단일 행 계산 ───
function calculateRow(sheet, row) {
  const C = CONFIG.COL;
  const cost = sheet.getRange(row, C.COST_PRICE).getValue();
  const price = sheet.getRange(row, C.SELLING_PRICE).getValue();
  const commRate = sheet.getRange(row, C.COMMISSION_RATE).getValue();
  const targetMargin = sheet.getRange(row, C.TARGET_MARGIN).getValue();

  // 마진 계산: 마진액 = 판매가 - 원가 - (판매가 × 수수료율/100)
  if (cost > 0 && price > 0) {
    const commission = price * (commRate / 100);
    const marginAmt = price - cost - commission;
    const marginRate = (marginAmt / price) * 100;

    sheet.getRange(row, C.MARGIN_AMOUNT).setValue(Math.round(marginAmt));
    sheet.getRange(row, C.MARGIN_RATE).setValue(Math.round(marginRate * 10) / 10);

    // 마진율에 따른 색상
    const cell = sheet.getRange(row, C.MARGIN_RATE);
    if (marginRate < 0) cell.setFontColor('#d32f2f');
    else if (marginRate < 10) cell.setFontColor('#f57c00');
    else cell.setFontColor('#388e3c');
  }

  // 목표 마진율 → 필요 판매가 역산
  // 필요판매가 = 원가 / (1 - 수수료율/100 - 목표마진율/100)
  if (cost > 0 && targetMargin > 0) {
    const denominator = 1 - (commRate / 100) - (targetMargin / 100);
    if (denominator > 0) {
      const requiredPrice = Math.ceil(cost / denominator);
      sheet.getRange(row, C.REQUIRED_PRICE).setValue(requiredPrice);
    } else {
      sheet.getRange(row, C.REQUIRED_PRICE).setValue('불가');
    }
  }
}

// ─── 전체 재계산 ───
function recalculateAll() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_INPUT);
  if (!sheet) { SpreadsheetApp.getUi().alert('먼저 시트를 초기화하세요.'); return; }

  const lastRow = sheet.getLastRow();
  if (lastRow < CONFIG.DATA_START_ROW) { SpreadsheetApp.getUi().alert('데이터가 없습니다.'); return; }

  for (let row = CONFIG.DATA_START_ROW; row <= lastRow; row++) {
    calculateRow(sheet, row);
  }
  SpreadsheetApp.getUi().alert(`✅ ${lastRow - 1}개 행 재계산 완료!`);
}

// ─── 대시보드 생성 ───
function createDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const inputSheet = ss.getSheetByName(CONFIG.SHEET_INPUT);
  if (!inputSheet) { SpreadsheetApp.getUi().alert('먼저 시트를 초기화하세요.'); return; }

  let dashSheet = ss.getSheetByName(CONFIG.SHEET_DASHBOARD);
  if (dashSheet) ss.deleteSheet(dashSheet);
  dashSheet = ss.insertSheet(CONFIG.SHEET_DASHBOARD);

  const lastRow = inputSheet.getLastRow();
  if (lastRow < CONFIG.DATA_START_ROW) {
    SpreadsheetApp.getUi().alert('데이터가 없습니다.');
    return;
  }

  const C = CONFIG.COL;
  const dataRows = lastRow - CONFIG.HEADER_ROW;

  // 요약 통계
  dashSheet.getRange('A1').setValue('📊 마진 분석 대시보드').setFontSize(16).setFontWeight('bold');
  dashSheet.getRange('A3').setValue('총 SKU 수');
  dashSheet.getRange('B3').setValue(dataRows);

  // 데이터 수집
  const data = inputSheet.getRange(CONFIG.DATA_START_ROW, 1, dataRows, 10).getValues();
  let totalMargin = 0, positiveCount = 0, negativeCount = 0;
  const channelMargins = {};

  data.forEach(row => {
    const marginRate = row[C.MARGIN_RATE - 1];
    const marginAmt = row[C.MARGIN_AMOUNT - 1];
    const channel = row[C.CHANNEL - 1];
    if (typeof marginRate === 'number') {
      totalMargin += marginRate;
      if (marginRate >= 0) positiveCount++; else negativeCount++;
    }
    if (channel) {
      if (!channelMargins[channel]) channelMargins[channel] = { sum: 0, count: 0, totalAmt: 0 };
      channelMargins[channel].sum += marginRate || 0;
      channelMargins[channel].count++;
      channelMargins[channel].totalAmt += marginAmt || 0;
    }
  });

  dashSheet.getRange('A4').setValue('평균 마진율(%)');
  dashSheet.getRange('B4').setValue(Math.round((totalMargin / dataRows) * 10) / 10);
  dashSheet.getRange('A5').setValue('흑자 SKU');
  dashSheet.getRange('B5').setValue(positiveCount);
  dashSheet.getRange('A6').setValue('적자 SKU');
  dashSheet.getRange('B6').setValue(negativeCount).setFontColor('#d32f2f');

  // 채널별 요약 테이블
  dashSheet.getRange('A8').setValue('📦 채널별 요약').setFontSize(14).setFontWeight('bold');
  const chHeaders = ['채널', 'SKU 수', '평균 마진율(%)', '총 마진액'];
  dashSheet.getRange(9, 1, 1, 4).setValues([chHeaders]).setFontWeight('bold').setBackground('#4285f4').setFontColor('#fff');

  let chRow = 10;
  Object.keys(channelMargins).sort().forEach(ch => {
    const d = channelMargins[ch];
    dashSheet.getRange(chRow, 1, 1, 4).setValues([[
      ch, d.count, Math.round((d.sum / d.count) * 10) / 10, Math.round(d.totalAmt)
    ]]);
    chRow++;
  });

  // 마진율 분포 차트
  const nameRange = inputSheet.getRange(CONFIG.DATA_START_ROW, C.PRODUCT_NAME, dataRows);
  const marginRange = inputSheet.getRange(CONFIG.DATA_START_ROW, C.MARGIN_RATE, dataRows);

  const chart = dashSheet.newChart()
    .setChartType(Charts.ChartType.BAR)
    .addRange(nameRange)
    .addRange(marginRange)
    .setPosition(chRow + 2, 1, 0, 0)
    .setOption('title', '상품별 마진율(%)')
    .setOption('width', CONFIG.CHART.WIDTH)
    .setOption('height', CONFIG.CHART.HEIGHT)
    .setOption('legend', { position: 'none' })
    .setOption('hAxis', { title: '마진율(%)' })
    .build();
  dashSheet.insertChart(chart);

  // 채널별 마진 파이차트 (채널 데이터가 있을 때)
  if (Object.keys(channelMargins).length > 0) {
    const chDataRange = dashSheet.getRange(9, 1, chRow - 9, 1); // 채널명
    const chMarginRange = dashSheet.getRange(9, 4, chRow - 9, 1); // 총 마진액

    const pieChart = dashSheet.newChart()
      .setChartType(Charts.ChartType.PIE)
      .addRange(chDataRange)
      .addRange(chMarginRange)
      .setPosition(chRow + 2, 5, 0, 0)
      .setOption('title', '채널별 마진 비중')
      .setOption('width', CONFIG.CHART.WIDTH)
      .setOption('height', CONFIG.CHART.HEIGHT)
      .build();
    dashSheet.insertChart(pieChart);
  }

  SpreadsheetApp.getUi().alert('✅ 대시보드가 생성되었습니다!');
}

// ─── 채널 수수료 안내 ───
function showChannelPresets() {
  let msg = '📋 채널별 수수료율 프리셋\n\n';
  Object.entries(CONFIG.CHANNEL_PRESETS)
    .sort((a, b) => a[1] - b[1])
    .forEach(([ch, rate]) => {
      msg += `${ch}: ${rate}%\n`;
    });
  msg += '\n※ 실제 수수료는 카테고리/등급에 따라 다를 수 있습니다.';
  SpreadsheetApp.getUi().alert(msg);
}
