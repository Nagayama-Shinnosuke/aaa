const fs = require('node:fs');
const path = require('node:path');
const ExcelJS = require('exceljs');

const ROOT = path.join(__dirname, '..');
const EXCEL_DIR = path.join(ROOT, 'excel');
const CATEGORIES = ['print', 'naire', 'hanko'];
const HOLIDAYS = [
  {
    key: 'obon',
    label: 'お盆',
    file: 'obon.xlsx',
    includeYear: false,
    legacyPeriodHeader: 'お盆期間',
    columns: [
      { key: 'normalDelivery', header: 'お盆期間納期' },
      { key: 'deadline', header: '締切時間' },
      { key: 'periodStart', header: '期間開始日', dateFormat: 'm/d(aaa)' },
      { key: 'periodEnd', header: '期間終了日', dateFormat: 'm/d(aaa)' },
      { key: 'beforeHolidayDeadline', header: '期間前締切', dateFormat: 'm/d(aaa)' },
      { key: 'afterHolidayDeadline', header: '期間後締切', dateFormat: 'm/d(aaa)' },
    ],
  },
  {
    key: 'goldenWeek',
    label: 'ゴールデンウィーク',
    file: 'goldenWeek.xlsx',
    includeYear: false,
    legacyPeriodHeader: 'ゴールデンウィーク期間',
    columns: [
      { key: 'normalDelivery', header: 'ゴールデンウィーク期間納期' },
      { key: 'deadline', header: '締切時間' },
      { key: 'periodStart', header: '期間開始日', dateFormat: 'm/d(aaa)' },
      { key: 'periodEnd', header: '期間終了日', dateFormat: 'm/d(aaa)' },
      { key: 'beforeHolidayDeadline', header: '期間前締切', dateFormat: 'm/d(aaa)' },
      { key: 'afterHolidayDeadline', header: '期間後締切', dateFormat: 'm/d(aaa)' },
    ],
  },
  {
    key: 'yearEndNewYear',
    label: '年末年始',
    file: 'yearEndNewYear.xlsx',
    includeYear: true,
    legacyPeriodHeader: '年末年始期間',
    columns: [
      { key: 'normalDelivery', header: '通常納期' },
      { key: 'periodStart', header: '期間開始日', dateFormat: 'yyyy/m/d(aaa)' },
      { key: 'periodEnd', header: '期間終了日', dateFormat: 'yyyy/m/d(aaa)' },
      { key: 'beforeHolidayDeadline', header: '年内に届く最終ご注文日', dateFormat: 'yyyy/m/d(aaa)' },
      { key: 'afterHolidayDeadline', header: '年初すぐに届くご注文日', dateFormat: 'yyyy/m/d(aaa)' },
    ],
  },
];

function getColumns(holiday) {
  return [
    { key: 'name', header: '商品名', width: 48 },
    ...holiday.columns.map(column => ({ ...column, width: 24 })),
    { key: 'category', header: 'category', width: 16 },
    { key: 'onlyClub', header: 'clubのみ', width: 14 },
  ];
}

function requireString(value, label) {
  if (typeof value !== 'string' || value.trim() === '') {
    throw new Error(`${label} は空欄にできません。`);
  }
  return value;
}

function getCellValue(row, columnIndex) {
  return getValue(row.getCell(columnIndex));
}

function getValue(cell) {
  const value = cell.value;
  if (value && typeof value === 'object' && 'text' in value) {
    return value.text;
  }
  if (value && typeof value === 'object' && 'result' in value) {
    return value.result;
  }
  return value;
}

function readExcelString(row, columnIndex, label) {
  const value = getCellValue(row, columnIndex);
  if (typeof value !== 'string' || value.trim() === '') {
    throw new Error(`${label} は文字列で入力してください。`);
  }
  return value;
}

function makeDate(year, month, day, label) {
  const date = new Date(year, month - 1, day);
  if (
    date.getFullYear() !== year
    || date.getMonth() !== month - 1
    || date.getDate() !== day
  ) {
    throw new Error(`${label} の日付が正しくありません。`);
  }
  return date;
}

function inferDateYear(month, day, weekday, label) {
  const currentYear = new Date().getFullYear();
  const matchingYears = [];
  for (let year = currentYear - 20; year <= currentYear + 20; year += 1) {
    let candidate;
    try {
      candidate = makeDate(year, month, day, label);
    } catch (error) {
      continue;
    }
    if (!weekday || WEEKDAYS[candidate.getDay()] === weekday) {
      matchingYears.push(year);
    }
  }
  matchingYears.sort((a, b) => Math.abs(a - currentYear) - Math.abs(b - currentYear));
  if (matchingYears.length === 0) {
    throw new Error(`${label} の日付から年を判断できません。`);
  }
  return matchingYears[0];
}

function parseDateText(value, holiday, label) {
  const normalized = value.normalize('NFKC').trim();
  const numericSerial = normalized.match(/^\d{5}(?:\.\d+)?$/);
  if (numericSerial) {
    const serialDay = Math.floor(Number(normalized));
    if (serialDay >= 36526 && serialDay <= 73415) {
      const date = new Date(1899, 11, 30 + serialDay);
      return makeDate(date.getFullYear(), date.getMonth() + 1, date.getDate(), label);
    }
  }

  const dateParts = normalized.match(
    /^(?:(\d{4})\s*(?:[./-]|年)\s*)?(\d{1,2})\s*(?:[./-]|月)\s*(\d{1,2})\s*日?\s*(?:\(\s*([日月火水木金土])\s*\))?$/,
  );
  if (!dateParts) return null;

  const month = Number(dateParts[2]);
  const day = Number(dateParts[3]);
  const weekday = dateParts[4] || null;
  const year = dateParts[1]
    ? Number(dateParts[1])
    : holiday.includeYear
      ? null
      : inferDateYear(month, day, weekday, label);
  if (year == null) {
    throw new Error(`${label} は年も含めて入力してください。`);
  }
  return makeDate(year, month, day, label);
}

function readExcelDate(cell, label, holiday) {
  const value = getValue(cell);
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return makeDate(value.getFullYear(), value.getMonth() + 1, value.getDate(), label);
  }
  if (typeof value === 'number' && Number.isFinite(value)) {
    const date = parseDateText(String(value), holiday, label);
    if (date) return date;
  }
  if (typeof value === 'string') {
    const date = parseDateText(value, holiday, label);
    if (date) return date;
  }
  const storedValue = value instanceof Date
    ? value.toISOString()
    : JSON.stringify(value);
  throw new Error(
    `${label}（セル ${cell.address}）は日付として認識できません。`
    + `保存値=${storedValue ?? '空欄'}、セル型=${cell.type}、表示形式=${cell.numFmt}。`
    + 'Excelの日付として入力し直してください。',
  );
}

const WEEKDAYS = ['日', '月', '火', '水', '木', '金', '土'];

function formatPeriodDate(date, includeYear) {
  const prefix = includeYear ? `${date.getFullYear()}/` : '';
  return `${prefix}${date.getMonth() + 1}/${date.getDate()}(${WEEKDAYS[date.getDay()]})`;
}

function formatPeriod(startCell, endCell, holiday, label) {
  const start = getValue(startCell);
  const end = getValue(endCell);
  const emptyStart = start == null || start === '' || start === '-';
  const emptyEnd = end == null || end === '' || end === '-';
  if (emptyStart && emptyEnd) return '-';
  if (emptyStart || emptyEnd) {
    throw new Error(`${label} は開始日と終了日の両方を入力してください。`);
  }

  const startDate = readExcelDate(startCell, `${label}の開始日`, holiday);
  const endDate = readExcelDate(endCell, `${label}の終了日`, holiday);
  if (endDate < startDate) {
    throw new Error(`${label} の終了日は開始日以降の日付にしてください。`);
  }
  const startText = formatPeriodDate(startDate, holiday.includeYear);
  const endText = formatPeriodDate(endDate, holiday.includeYear);
  return holiday.includeYear ? `${startText}～<br>${endText}` : `${startText}～ ${endText}`;
}

function formatDateCell(cell, holiday, label) {
  const value = getValue(cell);
  if (value == null || value === '' || value === '-') return '-';
  return formatPeriodDate(readExcelDate(cell, label, holiday), holiday.includeYear);
}

function parseLegacyPeriod(value, holiday, label) {
  if (value == null || value === '' || value === '-') {
    return { periodStart: '', periodEnd: '' };
  }
  if (typeof value !== 'string') {
    throw new Error(`${label} の既存期間を読み取れません: ${value}`);
  }
  const normalized = value
    .replace(/\uFF08/g, '(')
    .replace(/\uFF09/g, ')')
    .trim();
  const range = normalized.split(/\s*[~\u301C\uFF5E]\s*/);
  const endpointPattern = /^(?:(\d{4})\/)?(\d{1,2})\/(\d{1,2})(?:\(([^)]*)\))?$/;
  if (range.length !== 2) {
    throw new Error(`${label} の既存期間を開始日・終了日に分けられません: ${value}`);
  }
  const endpoints = range.map((part) => {
    const match = part.trim().match(endpointPattern);
    if (!match) {
      throw new Error(`${label} の既存期間の日付を読み取れません: ${value}`);
    }
    return {
      year: match[1] ? Number(match[1]) : null,
      month: Number(match[2]),
      day: Number(match[3]),
      weekday: match[4] || null,
    };
  });

  const [start, end] = endpoints;
  const inferredYears = [];
  if (start.year != null) {
    inferredYears.push(start.year);
  } else {
    const currentYear = new Date().getFullYear();
    for (let year = currentYear - 20; year <= currentYear + 20; year += 1) {
      const startDate = makeDate(year, start.month, start.day, label);
      const endYear = end.year ?? (
        end.month < start.month || (end.month === start.month && end.day < start.day)
          ? year + 1
          : year
      );
      const endDate = makeDate(endYear, end.month, end.day, label);
      const startMatches = !start.weekday || WEEKDAYS[startDate.getDay()] === start.weekday;
      const endMatches = !end.weekday || WEEKDAYS[endDate.getDay()] === end.weekday;
      if (startMatches && endMatches) inferredYears.push(year);
    }
    if (inferredYears.length === 0) {
      throw new Error(`${label} の既存期間に記載された曜日から年を判断できません: ${value}`);
    }
    inferredYears.sort((a, b) => Math.abs(a - currentYear) - Math.abs(b - currentYear));
  }

  const startYear = start.year ?? inferredYears[0];
  const endYear = end.year ?? (
    end.month < start.month || (end.month === start.month && end.day < start.day)
      ? startYear + 1
      : startYear
  );
  return {
    periodStart: makeDate(startYear, start.month, start.day, label),
    periodEnd: makeDate(endYear, end.month, end.day, label),
  };
}

function parseLegacyDate(value, label) {
  if (value == null || value === '' || value === '-') return '';
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return makeDate(value.getFullYear(), value.getMonth() + 1, value.getDate(), label);
  }
  if (typeof value !== 'string') {
    throw new Error(`${label} の日付を読み取れません: ${value}`);
  }
  const normalized = value
    .replace(/\uFF08/g, '(')
    .replace(/\uFF09/g, ')')
    .trim();
  const match = normalized.match(/^(?:(\d{4})\/)?(\d{1,2})\/(\d{1,2})(?:\(([^)]*)\))?$/);
  if (!match) {
    throw new Error(`${label} の日付を読み取れません: ${value}`);
  }
  const year = match[1] ? Number(match[1]) : new Date().getFullYear();
  return makeDate(year, Number(match[2]), Number(match[3]), label);
}

function readOnlyClub(value, label) {
  if (value == null || value === '') return false;
  if (value === '○') return true;
  throw new Error(`${label} は空欄または「○」で入力してください。`);
}

function readCategory(value, label) {
  if (typeof value !== 'string' || !CATEGORIES.includes(value)) {
    throw new Error(`${label} は ${CATEGORIES.join('、')} のいずれかを選択してください。`);
  }
  return value;
}

function loadSourceProducts() {
  const sourcePath = path.join(ROOT, 'products.json');
  const source = JSON.parse(fs.readFileSync(sourcePath, 'utf8'));
  if (!Array.isArray(source) || source.length === 0) {
    throw new Error('products.json に商品データがありません。');
  }
  return source;
}

async function loadExistingValues(holiday, source) {
  const inputPath = path.join(EXCEL_DIR, holiday.file);
  if (!fs.existsSync(inputPath)) return null;

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(inputPath);
  const sheet = workbook.getWorksheet('商品データ');
  if (!sheet) {
    throw new Error(`${holiday.file} に「商品データ」シートがありません。`);
  }
  const headerIndexes = new Map();
  sheet.getRow(1).eachCell((cell, columnNumber) => {
    headerIndexes.set(cell.value, columnNumber);
  });
  const oldHeaders = {
    name: '商品名',
    onlyClub: 'clubのみ',
    ...Object.fromEntries(holiday.columns.map(column => [column.key, column.header])),
  };
  const legacyHeaderAliases = holiday.key === 'yearEndNewYear'
    ? {
      beforeHolidayDeadline: '年内最終注文日',
      afterHolidayDeadline: '年初注文日',
      onlyClub: 'クラブページのみ',
    }
    : { onlyClub: 'クラブページのみ' };
  if (holiday.key === 'yearEndNewYear') {
    oldHeaders.deadline = '締切時間（JSON保持用）';
  }
  const nameColumn = headerIndexes.get(oldHeaders.name);
  const existingValues = [];

  for (let index = 0; index < source.length; index += 1) {
    const row = sheet.getRow(index + 2);
    if (!nameColumn || getCellValue(row, nameColumn) !== source[index].name) {
      throw new Error(
        `${holiday.file} の商品名・行順が products.json と異なるため、安全に更新できません。`,
      );
    }
    const values = {};
    for (const column of holiday.columns.filter(item => !item.dateFormat)) {
      const oldColumn = headerIndexes.get(oldHeaders[column.key])
        || headerIndexes.get(legacyHeaderAliases[column.key]);
      if (!oldColumn) {
        throw new Error(`${holiday.file} に「${oldHeaders[column.key]}」列がありません。`);
      }
      values[column.key] = getCellValue(row, oldColumn);
    }
    const periodStartColumn = headerIndexes.get(oldHeaders.periodStart);
    const periodEndColumn = headerIndexes.get(oldHeaders.periodEnd);
    if (periodStartColumn && periodEndColumn) {
      values.periodStart = getCellValue(row, periodStartColumn);
      values.periodEnd = getCellValue(row, periodEndColumn);
    } else {
      const oldPeriodColumn = headerIndexes.get(holiday.legacyPeriodHeader);
      if (!oldPeriodColumn) {
        throw new Error(`${holiday.file} に期間列「${holiday.legacyPeriodHeader}」がありません。`);
      }
      Object.assign(
        values,
        parseLegacyPeriod(
          getCellValue(row, oldPeriodColumn),
          holiday,
          `${holiday.file} ${index + 2}行目`,
        ),
      );
    }
    for (const column of holiday.columns.filter(
      item => item.dateFormat && item.key !== 'periodStart' && item.key !== 'periodEnd',
    )) {
      const oldColumn = headerIndexes.get(oldHeaders[column.key])
        || headerIndexes.get(legacyHeaderAliases[column.key]);
      if (!oldColumn) {
        throw new Error(`${holiday.file} に「${oldHeaders[column.key]}」列がありません。`);
      }
      values[column.key] = parseLegacyDate(
        getCellValue(row, oldColumn),
        `${holiday.file} ${index + 2}行目の${column.header}`,
      );
    }
    const onlyClubColumn = headerIndexes.get(oldHeaders.onlyClub)
      || headerIndexes.get(legacyHeaderAliases.onlyClub);
    values.onlyClub = onlyClubColumn
      ? getCellValue(row, onlyClubColumn)
      : (source[index].onlyClub ? '○' : '');
    const categoryColumn = headerIndexes.get(oldHeaders.category);
    values.category = categoryColumn
      ? getCellValue(row, categoryColumn)
      : source[index].category;
    existingValues.push(values);
  }
  return existingValues;
}

async function createTemplates({ refresh = false } = {}) {
  const source = loadSourceProducts();
  fs.mkdirSync(EXCEL_DIR, { recursive: true });

  for (const holiday of HOLIDAYS) {
    const outputPath = path.join(EXCEL_DIR, holiday.file);
    if (fs.existsSync(outputPath) && !refresh) {
      throw new Error(`${outputPath} はすでに存在します。上書きしないため処理を中止しました。`);
    }
    const existingValues = refresh ? await loadExistingValues(holiday, source) : null;
    const columns = getColumns(holiday);
    const workbook = new ExcelJS.Workbook();
    workbook.creator = 'Holiday delivery data converter';
    workbook.subject = `${holiday.label}の商品納期データ`;
    const sheet = workbook.addWorksheet('商品データ');
    sheet.columns = columns.map(column => ({
      header: column.header,
      key: column.key,
      width: column.width,
      style: {
        numFmt: column.dateFormat || '@',
        alignment: { vertical: 'top', wrapText: true },
      },
    }));
    sheet.views = [{ state: 'frozen', ySplit: 1 }];
    sheet.autoFilter = {
      from: { row: 1, column: 1 },
      to: { row: source.length + 1, column: columns.length },
    };
    sheet.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
    sheet.getRow(1).fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF24527A' },
    };

    source.forEach((product, index) => {
      const delivery = product[holiday.key];
      if (!delivery) {
        throw new Error(`${product.name} に ${holiday.key} のデータがありません。`);
      }
      const row = {
        name: product.name,
        category: product.category,
        onlyClub: product.onlyClub ? '○' : '',
        ...delivery,
        ...(existingValues ? existingValues[index] : {}),
      };
      if (!existingValues) {
        Object.assign(
          row,
          parseLegacyPeriod(
            delivery.period,
            holiday,
            `${holiday.file} ${index + 2}行目の期間`,
          ),
        );
        for (const column of holiday.columns.filter(
          item => item.dateFormat && item.key !== 'periodStart' && item.key !== 'periodEnd',
        )) {
          row[column.key] = parseLegacyDate(
            delivery[column.key],
            `${holiday.file} ${index + 2}行目の${column.header}`,
          );
        }
      }
      sheet.addRow(columns.map(column => row[column.key] ?? ''));
      const onlyClubColumn = columns.findIndex(column => column.key === 'onlyClub') + 1;
      sheet.getCell(index + 2, onlyClubColumn).dataValidation = {
        type: 'list',
        allowBlank: true,
        formulae: ['"○"'],
      };
      const categoryColumn = columns.findIndex(column => column.key === 'category') + 1;
      sheet.getCell(index + 2, categoryColumn).dataValidation = {
        type: 'list',
        allowBlank: false,
        formulae: [`"${CATEGORIES.join(',')}"`],
        showErrorMessage: true,
        errorStyle: 'stop',
        errorTitle: 'categoryを確認してください',
        error: `categoryは ${CATEGORIES.join('、')} から選択してください。`,
      };
      columns.forEach((column, columnIndex) => {
        if (!column.dateFormat) return;
        sheet.getCell(index + 2, columnIndex + 1).dataValidation = {
          type: 'date',
          operator: 'between',
          allowBlank: true,
          formulae: [
            new Date(Date.UTC(2000, 0, 1)),
            new Date(Date.UTC(2100, 11, 31)),
          ],
          showInputMessage: true,
          promptTitle: '日付を入力',
          prompt: 'Excelの日付として入力してください。',
          showErrorMessage: true,
          errorStyle: 'stop',
          errorTitle: '日付を確認してください',
          error: '2000/1/1から2100/12/31までの日付を入力してください。',
        };
      });
    });

    const guide = workbook.addWorksheet('入力方法');
    guide.columns = [{ width: 110 }];
    guide.addRows([
      [`${holiday.label}の納期データ入力用ファイルです。`],
      ['「商品データ」シートの2行目以降を編集してください。'],
      ['Excelには商品名と、サイトに表示する納期・期間・注文日だけを記載します。'],
      ['category列はprint、naire、hankoから選択してください。選択した値をJSONへ出力します。'],
      ['「clubのみ」は空欄ならfalse、○を入力するとtrueです。'],
      ['期間開始日・期間終了日と注文日の列はExcelの日付として入力してください。お盆・GWは年を表示せず、年末年始は年も表示します。'],
      ['JSONに出力するすべての日付の曜日は自動計算し、曜日を()で付けます。期間の両日付を空欄にするとJSONでは「-」になります。注文日も空欄にできます。'],
      ['日付セルには日付入力規則を設定しています。Excelのバージョンによってはカレンダーが表示されますが、標準機能として常にカレンダー選択が使えるわけではありません。'],
      ['納期と締切時間は文字列で入力してください（例：3営業日後、午後3時）。'],
      ['商品名は変更せず、行の並び替えや削除をしないでください。商品情報との照合に使います。'],
      ['更新後、プロジェクトのルートで npm run holiday:convert を実行すると3種類のJSONを出力します。'],
    ]);
    guide.getColumn(1).alignment = { wrapText: true, vertical: 'top' };
    guide.getColumn(1).width = 110;
    guide.eachRow(row => { row.height = 30; });

    await workbook.xlsx.writeFile(outputPath);
    console.log(`${refresh ? '更新' : '作成'}: ${path.relative(ROOT, outputPath)} (${source.length} 商品)`);
  }
}

async function readHolidayWorkbook(holiday) {
  const inputPath = path.join(EXCEL_DIR, holiday.file);
  if (!fs.existsSync(inputPath)) {
    throw new Error(`${inputPath} がありません。`);
  }
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(inputPath);
  const sheet = workbook.getWorksheet('商品データ');
  if (!sheet) {
    throw new Error(`${holiday.file} に「商品データ」シートがありません。`);
  }

  const columns = getColumns(holiday);
  const expectedHeaders = columns.map(column => column.header);
  const actualHeaders = expectedHeaders.map((_, index) => sheet.getCell(1, index + 1).value);
  if (JSON.stringify(actualHeaders) !== JSON.stringify(expectedHeaders)) {
    throw new Error(`${holiday.file} の1行目の見出しがテンプレートと異なります。`);
  }

  const source = loadSourceProducts();
  const columnIndexes = new Map(columns.map((column, index) => [column.key, index + 1]));
  const products = [];
  for (let index = 0; index < source.length; index += 1) {
    const rowNumber = index + 2;
    const row = sheet.getRow(rowNumber);
    const label = `${holiday.file} ${rowNumber}行目`;
    const name = requireString(
      getCellValue(row, columnIndexes.get('name')),
      `${label}の商品名`,
    );
    if (name !== source[index].name) {
      throw new Error(`${label}の商品名・行順が products.json と一致しません。`);
    }
    const category = readCategory(
      getCellValue(row, columnIndexes.get('category')),
      `${label}のcategory`,
    );
    const onlyClub = readOnlyClub(
      getCellValue(row, columnIndexes.get('onlyClub')),
      `${label}のclubのみ`,
    );
    const delivery = {};
    for (const column of holiday.columns.filter(item => !item.dateFormat)) {
      delivery[column.key] = readExcelString(
        row,
        columnIndexes.get(column.key),
        `${label}の${column.header}`,
      );
    }
    for (const column of holiday.columns.filter(
      item => item.dateFormat && item.key !== 'periodStart' && item.key !== 'periodEnd',
    )) {
      delivery[column.key] = formatDateCell(
        row.getCell(columnIndexes.get(column.key)),
        holiday,
        `${label}の${column.header}`,
      );
    }
    delivery.period = formatPeriod(
      row.getCell(columnIndexes.get('periodStart')),
      row.getCell(columnIndexes.get('periodEnd')),
      holiday,
      `${label}の期間`,
    );
    delivery.hasDelay = delivery.beforeHolidayDeadline !== '-'
      || delivery.afterHolidayDeadline !== '-';
    products.push({
      name,
      onlyClub,
      category,
      [holiday.key]: delivery,
    });
  }

  return products;
}

async function convertWorkbooks() {
  const results = [];
  for (const holiday of HOLIDAYS) {
    results.push({
      holiday,
      products: await readHolidayWorkbook(holiday),
    });
  }

  for (const { holiday, products } of results) {
    const outputPath = path.join(ROOT, `products-${holiday.key}.json`);
    fs.writeFileSync(outputPath, `${JSON.stringify(products, null, 2)}\n`, 'utf8');
    console.log(`出力: ${path.relative(ROOT, outputPath)} (${products.length} 商品)`);
  }
}

async function main() {
  const command = process.argv[2];
  if (command === 'templates') {
    await createTemplates({ refresh: process.argv.includes('--refresh') });
  } else if (command === 'convert') {
    await convertWorkbooks();
  } else {
    throw new Error('使用方法: node tools/holiday-data.js <templates|convert>');
  }
}

main().catch(error => {
  console.error(`エラー: ${error.message}`);
  process.exitCode = 1;
});
