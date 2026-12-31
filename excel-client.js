export const CATEGORIES = [
  { name: '主食米面', bg: '#FFF1CC', text: '#8C6200', excelBg: 'FFFFF1CC' },
  { name: '肉类禽蛋', bg: '#FFE0D6', text: '#9A3D24', excelBg: 'FFFFE0D6' },
  { name: '海鲜水产', bg: '#DCEEFF', text: '#215B91', excelBg: 'FFDCEEFF' },
  { name: '蔬菜菌菇', bg: '#DEF5E4', text: '#226E3E', excelBg: 'FFDEF5E4' },
  { name: '水果坚果', bg: '#FFD6E8', text: '#9F2B61', excelBg: 'FFFFD6E8' },
  { name: '饮品奶茶', bg: '#F7E5D4', text: '#7C4B24', excelBg: 'FFF7E5D4' },
  { name: '甜品零食', bg: '#EEE0FF', text: '#6437A0', excelBg: 'FFEEE0FF' },
  { name: '火锅烧烤', bg: '#FFD4DC', text: '#A12642', excelBg: 'FFFFD4DC' },
  { name: '汤粥炖品', bg: '#FFEBD1', text: '#8E5316', excelBg: 'FFFFEBD1' },
  { name: '调味香料', bg: '#F6DFF5', text: '#7B3278', excelBg: 'FFF6DFF5' },
  { name: '其他美食', bg: '#FFE5F0', text: '#9A3360', excelBg: 'FFFFE5F0' }
];

const CATEGORY_NAMES = CATEGORIES.map((c) => c.name);
const FONT_NAME = 'Microsoft YaHei';

function cellFill(argb) {
  return { type: 'pattern', pattern: 'solid', fgColor: { argb } };
}

function thinBorder(color = 'FFF4C6DA') {
  const side = { style: 'thin', color: { argb: color } };
  return { top: side, left: side, bottom: side, right: side };
}

function normalizeCategory(value) {
  const cleaned = String(value ?? '').trim();
  return CATEGORY_NAMES.includes(cleaned) ? cleaned : '其他美食';
}

function normalizePreference(value) {
  const cleaned = String(value ?? '').trim().toLowerCase();
  if (!cleaned) return 'like';
  if (
    cleaned === 'dislike' ||
    cleaned.includes('不吃') ||
    cleaned.includes('不爱') ||
    cleaned.includes('讨厌') ||
    cleaned.includes('✕') ||
    cleaned.includes('×') ||
    cleaned === 'no' ||
    cleaned === 'false'
  ) {
    return 'dislike';
  }
  return 'like';
}

function getCellText(cell) {
  const val = cell?.value;
  if (val == null) return '';
  if (typeof val === 'string' || typeof val === 'number' || typeof val === 'boolean') {
    return String(val).trim();
  }
  if (typeof val === 'object') {
    if (Array.isArray(val.richText)) {
      return val.richText.map((part) => part.text || '').join('').trim();
    }
    if (val.result !== undefined && val.result !== null) {
      return String(val.result).trim();
    }
    if (val.text !== undefined) {
      return String(val.text).trim();
    }
  }
  return '';
}

function getExcelJS() {
  if (!window.ExcelJS) {
    throw new Error('Excel 组件尚未加载完成，请刷新页面后重试');
  }
  return window.ExcelJS;
}

export async function parseExcelFile(file) {
  const ExcelJS = getExcelJS();
  const arrayBuffer = await file.arrayBuffer();
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(arrayBuffer);

  const sheet = workbook.getWorksheet('阿满的食谱') || workbook.worksheets[0];
  if (!sheet) {
    throw new Error('Excel 文件中没有可用的工作表');
  }

  let headerRowNum = -1;
  let colMap = { name: 2, category: 3, preference: 4, note: 5 };

  const maxScan = Math.min(15, sheet.rowCount || 15);
  for (let r = 1; r <= maxScan; r += 1) {
    const row = sheet.getRow(r);
    let foundName = -1;
    let foundCat = -1;
    let foundPref = -1;
    let foundNote = -1;

    for (let c = 1; c <= 10; c += 1) {
      const text = getCellText(row.getCell(c));
      if (!text) continue;
      if (
        foundName === -1 &&
        (text.includes('食物') || text.includes('菜品') || text.includes('菜名') || text === '名称')
      ) {
        foundName = c;
      } else if (foundCat === -1 && (text.includes('分类') || text.includes('类别'))) {
        foundCat = c;
      } else if (
        foundPref === -1 &&
        (text.includes('爱吃') || text.includes('喜好') || text.includes('偏好') || text.includes('不吃'))
      ) {
        foundPref = c;
      } else if (foundNote === -1 && (text.includes('备注') || text.includes('说明'))) {
        foundNote = c;
      }
    }

    if (foundName !== -1) {
      headerRowNum = r;
      colMap = {
        name: foundName,
        category: foundCat !== -1 ? foundCat : foundName + 1,
        preference: foundPref !== -1 ? foundPref : foundName + 2,
        note: foundNote !== -1 ? foundNote : foundName + 3
      };
      break;
    }
  }

  const startRow = headerRowNum !== -1 ? headerRowNum + 1 : 2;
  const items = [];

  for (let r = startRow; r <= sheet.rowCount; r += 1) {
    const row = sheet.getRow(r);
    const name = getCellText(row.getCell(colMap.name));
    if (!name) continue;
    if (name.startsWith('✿') || name === '总计') continue;

    items.push({
      name,
      category: normalizeCategory(getCellText(row.getCell(colMap.category))),
      preference: normalizePreference(getCellText(row.getCell(colMap.preference))),
      note: getCellText(row.getCell(colMap.note))
    });
  }

  return items;
}

export async function exportRecipesToExcel(recipes) {
  const ExcelJS = getExcelJS();
  const workbook = new ExcelJS.Workbook();
  workbook.creator = '阿满的专属食谱';
  workbook.created = new Date();

  const sheet = workbook.addWorksheet('阿满的食谱', {
    views: [{ state: 'frozen', ySplit: 6, showGridLines: true }]
  });

  const dataRowCount = Math.max(40, recipes.length + 10);
  const lastRow = 6 + dataRowCount;

  sheet.columns = [
    { width: 7 },
    { width: 22 },
    { width: 15 },
    { width: 14 },
    { width: 32 },
    { width: 3 },
    { width: 15 },
    { width: 11 },
    { width: 11 },
    { width: 10 },
    { width: 11 }
  ];

  sheet.getRow(1).height = 8;
  sheet.getRow(2).height = 36;
  sheet.getRow(3).height = 8;
  sheet.getRow(4).height = 28;
  sheet.getRow(5).height = 8;
  sheet.getRow(6).height = 26;

  sheet.mergeCells('A2:K2');
  const titleCell = sheet.getCell('A2');
  titleCell.value = '✿ 阿满的专属食谱 ✿';
  titleCell.fill = cellFill('FFD6457F');
  titleCell.font = { name: FONT_NAME, size: 16, bold: true, color: { argb: 'FFFFFFFF' } };
  titleCell.alignment = { horizontal: 'center', vertical: 'middle' };

  const kpiConfigs = [
    {
      range: 'A4:B4',
      cell: 'A4',
      formula: `COUNTA(B7:B${lastRow})`,
      numFmt: '"✿ 总记录："0" 项"',
      fill: 'FFFFD9E8',
      fontColor: 'FFA6265E',
      border: 'FFE88CB3'
    },
    {
      range: 'C4:D4',
      cell: 'C4',
      formula: `COUNTIF(D7:D${lastRow},"*爱吃*")-COUNTIF(D7:D${lastRow},"*不爱吃*")`,
      numFmt: '"♥ 爱吃："0" 项"',
      fill: 'FFFFE2D6',
      fontColor: 'FFB84122',
      border: 'FFF2A78F'
    },
    {
      range: null,
      cell: 'E4',
      formula: `COUNTIF(D7:D${lastRow},"*不*")`,
      numFmt: '"✕ 不吃："0" 项"',
      fill: 'FFE8D8FA',
      fontColor: 'FF5F3299',
      border: 'FFB896E6'
    },
    {
      range: 'G4:I4',
      cell: 'G4',
      formula: `COUNTA(E7:E${lastRow})`,
      numFmt: '"✎ 已填备注："0" 项"',
      fill: 'FFFFF0D1',
      fontColor: 'FF8C5B0A',
      border: 'FFE5C273'
    },
    {
      range: 'J4:K4',
      cell: 'J4',
      formula: 'IF(J19=0,0,H19/J19)',
      numFmt: '"★ 爱吃占比："0%',
      fill: 'FFFFD4E5',
      fontColor: 'FFAD2462',
      border: 'FFE88CB3'
    }
  ];

  for (const kpi of kpiConfigs) {
    if (kpi.range) sheet.mergeCells(kpi.range);
    const c = sheet.getCell(kpi.cell);
    c.value = { formula: kpi.formula };
    c.numFmt = kpi.numFmt;
    c.fill = cellFill(kpi.fill);
    c.font = { name: FONT_NAME, size: 11, bold: true, color: { argb: kpi.fontColor } };
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.border = thinBorder(kpi.border);
  }

  const mainHeaders = [
    { col: 'A', label: '序号', fill: 'FFE05C8E' },
    { col: 'B', label: '食物 / 菜品', fill: 'FFEE6D8A' },
    { col: 'C', label: '美食分类', fill: 'FFC76DC2' },
    { col: 'D', label: '♥ 爱吃 / 不吃', fill: 'FFE8567F' },
    { col: 'E', label: '✎ 备注', fill: 'FFF0807B' }
  ];

  for (const h of mainHeaders) {
    const cell = sheet.getCell(`${h.col}6`);
    cell.value = h.label;
    cell.fill = cellFill(h.fill);
    cell.font = { name: FONT_NAME, size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = thinBorder('FFFFFFFF');
  }

  sheet.autoFilter = `A6:E${lastRow}`;
  const categoryMap = new Map(CATEGORIES.map((c) => [c.name, c]));

  for (let i = 0; i < dataRowCount; i += 1) {
    const rowNum = 7 + i;
    const row = sheet.getRow(rowNum);
    row.height = 24;
    const isEven = i % 2 === 1;
    const item = recipes[i];

    const cIdx = row.getCell(1);
    const cName = row.getCell(2);
    const cCat = row.getCell(3);
    const cPref = row.getCell(4);
    const cNote = row.getCell(5);

    cIdx.value = i + 1;
    cIdx.fill = cellFill(isEven ? 'FFFFDCEB' : 'FFFFEAF2');
    cIdx.font = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FFC23A72' } };
    cIdx.alignment = { horizontal: 'center', vertical: 'middle' };
    cIdx.border = thinBorder();

    const baseFill = isEven ? 'FFFFF2F7' : 'FFFFFFFF';
    cName.value = item ? item.name : '';
    cName.fill = cellFill(baseFill);
    cName.font = { name: FONT_NAME, size: 10.5, color: { argb: 'FF3D2632' } };
    cName.alignment = { horizontal: 'left', vertical: 'middle' };
    cName.border = thinBorder();

    const catInfo = item ? categoryMap.get(item.category) : null;
    cCat.value = item ? item.category : '';
    cCat.fill = cellFill(catInfo ? catInfo.excelBg : isEven ? 'FFF8E6F5' : 'FFFDF2FA');
    cCat.font = { name: FONT_NAME, size: 10, bold: Boolean(item), color: { argb: 'FF593159' } };
    cCat.alignment = { horizontal: 'center', vertical: 'middle' };
    cCat.border = thinBorder();

    if (item) {
      const isDislike = item.preference === 'dislike';
      cPref.value = isDislike ? '✕ 不吃' : '♥ 爱吃';
      cPref.fill = cellFill(isDislike ? 'FFDEC8FA' : 'FFFFB8D5');
      cPref.font = {
        name: FONT_NAME,
        size: 10,
        bold: true,
        color: { argb: isDislike ? 'FF5B2C99' : 'FFB51F5D' }
      };
    } else {
      cPref.value = '';
      cPref.fill = cellFill(baseFill);
      cPref.font = { name: FONT_NAME, size: 10, color: { argb: 'FF3D2632' } };
    }
    cPref.alignment = { horizontal: 'center', vertical: 'middle' };
    cPref.border = thinBorder();

    cNote.value = item ? item.note : '';
    cNote.fill = cellFill(baseFill);
    cNote.font = { name: FONT_NAME, size: 10, color: { argb: 'FF5A4550' } };
    cNote.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
    cNote.border = thinBorder();
  }

  sheet.mergeCells('G6:K6');
  const dashTitle = sheet.getCell('G6');
  dashTitle.value = '✿ 分类偏好看板';
  dashTitle.fill = cellFill('FFDE5B92');
  dashTitle.font = { name: FONT_NAME, size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
  dashTitle.alignment = { horizontal: 'center', vertical: 'middle' };

  ['美食分类', '♥ 爱吃', '✕ 不吃', '合计', '爱吃率'].forEach((label, idx) => {
    const c = sheet.getRow(7).getCell(7 + idx);
    c.value = label;
    c.fill = cellFill('FFF28CB3');
    c.font = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.border = thinBorder('FFFFFFFF');
  });

  CATEGORIES.forEach((cat, idx) => {
    const r = 8 + idx;
    const numBg = idx % 2 === 1 ? 'FFFFF2F7' : 'FFFFFFFF';

    const cCat = sheet.getCell(`G${r}`);
    cCat.value = cat.name;
    cCat.fill = cellFill(cat.excelBg);
    cCat.font = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF5A3748' } };
    cCat.alignment = { horizontal: 'center', vertical: 'middle' };
    cCat.border = thinBorder();

    const cLike = sheet.getCell(`H${r}`);
    cLike.value = {
      formula: `COUNTIFS($C$7:$C$${lastRow},G${r},$D$7:$D$${lastRow},"*爱吃*")-COUNTIFS($C$7:$C$${lastRow},G${r},$D$7:$D$${lastRow},"*不爱吃*")`
    };
    cLike.fill = cellFill(numBg);
    cLike.font = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FFC22E69' } };
    cLike.alignment = { horizontal: 'center', vertical: 'middle' };
    cLike.border = thinBorder();

    const cDislike = sheet.getCell(`I${r}`);
    cDislike.value = {
      formula: `COUNTIFS($C$7:$C$${lastRow},G${r},$D$7:$D$${lastRow},"*不*")`
    };
    cDislike.fill = cellFill(numBg);
    cDislike.font = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF6B3FA0' } };
    cDislike.alignment = { horizontal: 'center', vertical: 'middle' };
    cDislike.border = thinBorder();

    const cSum = sheet.getCell(`J${r}`);
    cSum.value = { formula: `H${r}+I${r}` };
    cSum.fill = cellFill(numBg);
    cSum.font = { name: FONT_NAME, size: 10, color: { argb: 'FF4A3340' } };
    cSum.alignment = { horizontal: 'center', vertical: 'middle' };
    cSum.border = thinBorder();

    const cRate = sheet.getCell(`K${r}`);
    cRate.value = { formula: `IF(J${r}=0,0,H${r}/J${r})` };
    cRate.numFmt = '0%';
    cRate.fill = cellFill(numBg);
    cRate.font = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FFC22E69' } };
    cRate.alignment = { horizontal: 'center', vertical: 'middle' };
    cRate.border = thinBorder();
  });

  [
    { col: 'G', val: '✿ 总计', color: 'FFA6265E' },
    { col: 'H', val: { formula: 'SUM(H8:H18)' }, color: 'FFC22E69' },
    { col: 'I', val: { formula: 'SUM(I8:I18)' }, color: 'FF6B3FA0' },
    { col: 'J', val: { formula: 'SUM(J8:J18)' }, color: 'FF4A3340' },
    { col: 'K', val: { formula: 'IF(J19=0,0,H19/J19)' }, color: 'FFC22E69', numFmt: '0%' }
  ].forEach((spec) => {
    const c = sheet.getCell(`${spec.col}19`);
    c.value = spec.val;
    if (spec.numFmt) c.numFmt = spec.numFmt;
    c.fill = cellFill('FFFFD4E6');
    c.font = { name: FONT_NAME, size: 10, bold: true, color: { argb: spec.color } };
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.border = thinBorder('FFE88CB3');
  });

  sheet.mergeCells('G21:K21');
  const portraitTitle = sheet.getCell('G21');
  portraitTitle.value = '♡ 饮食画像';
  portraitTitle.fill = cellFill('FFC574CC');
  portraitTitle.font = { name: FONT_NAME, size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
  portraitTitle.alignment = { horizontal: 'center', vertical: 'middle' };

  [
    {
      r: 22,
      label: '♥ 最爱分类',
      formula: 'IF(MAX(H8:H18)=0,"—",INDEX(G8:G18,MATCH(MAX(H8:H18),H8:H18,0)))',
      bg: 'FFFFF0F6',
      color: 'FFC22E69'
    },
    {
      r: 23,
      label: '✕ 不吃最多',
      formula: 'IF(MAX(I8:I18)=0,"—",INDEX(G8:G18,MATCH(MAX(I8:I18),I8:I18,0)))',
      bg: 'FFFFF3EB',
      color: 'FFA8521A'
    },
    {
      r: 24,
      label: '✿ 记录最多',
      formula: 'IF(MAX(J8:J18)=0,"—",INDEX(G8:G18,MATCH(MAX(J8:J18),J8:J18,0)))',
      bg: 'FFF4EBFF',
      color: 'FF6B3FA0'
    },
    {
      r: 25,
      label: '✎ 备注率',
      formula: `IF(COUNTA(B7:B${lastRow})=0,0,COUNTA(E7:E${lastRow})/COUNTA(B7:B${lastRow}))`,
      bg: 'FFFFF8E8',
      color: 'FF8C5B0A',
      numFmt: '0%'
    }
  ].forEach((pr) => {
    sheet.mergeCells(`G${pr.r}:H${pr.r}`);
    sheet.mergeCells(`I${pr.r}:K${pr.r}`);
    const labelCell = sheet.getCell(`G${pr.r}`);
    labelCell.value = pr.label;
    labelCell.fill = cellFill(pr.bg);
    labelCell.font = { name: FONT_NAME, size: 10, bold: true, color: { argb: pr.color } };
    labelCell.alignment = { horizontal: 'center', vertical: 'middle' };
    labelCell.border = thinBorder();

    const valCell = sheet.getCell(`I${pr.r}`);
    valCell.value = { formula: pr.formula };
    if (pr.numFmt) valCell.numFmt = pr.numFmt;
    valCell.fill = cellFill(pr.bg);
    valCell.font = { name: FONT_NAME, size: 10, bold: true, color: { argb: pr.color } };
    valCell.alignment = { horizontal: 'center', vertical: 'middle' };
    valCell.border = thinBorder();
  });

  sheet.mergeCells('G27:K27');
  const legendTitle = sheet.getCell('G27');
  legendTitle.value = '✦ 喜好配色';
  legendTitle.fill = cellFill('FFEE827C');
  legendTitle.font = { name: FONT_NAME, size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
  legendTitle.alignment = { horizontal: 'center', vertical: 'middle' };

  sheet.mergeCells('G28:H28');
  const likeLegend = sheet.getCell('G28');
  likeLegend.value = '♥ 爱吃 · 草莓甜粉';
  likeLegend.fill = cellFill('FFFFB8D5');
  likeLegend.font = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FFB51F5D' } };
  likeLegend.alignment = { horizontal: 'center', vertical: 'middle' };
  likeLegend.border = thinBorder('FFE88CB3');

  sheet.mergeCells('I28:K28');
  const dislikeLegend = sheet.getCell('I28');
  dislikeLegend.value = '✕ 不吃 · 香芋丁香';
  dislikeLegend.fill = cellFill('FFDEC8FA');
  dislikeLegend.font = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF5B2C99' } };
  dislikeLegend.alignment = { horizontal: 'center', vertical: 'middle' };
  dislikeLegend.border = thinBorder('FFB896E6');

  const buf = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buf], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = '阿满的食谱.xlsx';
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
