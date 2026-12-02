'use strict';

const fs = require('node:fs/promises');
const os = require('node:os');
const path = require('node:path');
const { pathToFileURL } = require('node:url');

const pending = '待补';
const ink = '#273746';
const accent = '#245769';
const muted = '#566675';
const soft = '#EDF2F4';
const rule = '#B1C5CE';
const inputFill = '#EAF3FF';
const inputInk = '#174EA6';
const warningFill = '#FFF1D6';
const warningInk = '#8B4B03';
const font = 'Microsoft YaHei';
const countFormat = '#,##0';
const moneyFormat = '#,##0.00';
const rateFormat = '0.00%';
const changeFormat = '+0.00%;-0.00%;0.00%';

const fields = [
  ['撤销条数', 'revoke', countFormat],
  ['关闭条数', 'close', countFormat],
  ['去重合计', 'unique', countFormat],
  ['收款单出错笔数', 'errors', countFormat],
  ['处罚笔数', 'fines', countFormat],
  ['处罚金额（兰特）', 'amount', moneyFormat],
  ['总收款单数', 'receipts', countFormat],
  ['出错率', 'error_rate', rateFormat],
];

function col(index) {
  let value = index + 1;
  let name = '';
  while (value > 0) {
    value -= 1;
    name = String.fromCharCode(65 + value % 26) + name;
    value = Math.floor(value / 26);
  }
  return name;
}

function cellLink(sheet, ref) {
  return `'${sheet}'!${ref}`;
}

function numericLink(ref) {
  return `=IF(ISNUMBER(${ref}),${ref},"${pending}")`;
}

function ratio(numerator, denominator, coverage) {
  return `=IF(AND(${coverage}="完整",ISNUMBER(${numerator}),ISNUMBER(${denominator}),${denominator}>0),${numerator}/${denominator},"${pending}")`;
}

function thresholdStatus(ref, threshold) {
  return `=IF(ISNUMBER(${ref}),IF(${ref}<=${threshold},"达标","超标"),"${pending}")`;
}

function weekKey(start, end) {
  return `${start}/${end}`;
}

function monthLabel(start, end) {
  return `${start} 至 ${end}`;
}

class SheetPlan {
  constructor(name, widths, freeze, subtitle, lastRow) {
    this.name = name;
    this.widths = [2, ...widths];
    this.freeze = freeze;
    this.operations = [];
    const last = col(widths.length);
    this.style(`B2:${last}${lastRow}`, {
      font: { name: font, size: 10, color: ink },
      verticalAlignment: 'center',
      rowHeight: 15,
    });
    this.line(2, 1, widths.length, name, {
      font: { name: font, size: 14, bold: true, color: accent },
      rowHeight: 27,
      borders: { bottom: { style: 'thin', color: rule } },
    });
    this.line(3, 1, widths.length, subtitle, {
      font: { name: font, size: 10, color: muted }, rowHeight: 23,
    });
  }

  add(range, settings) {
    this.operations.push({ range, ...settings });
  }

  style(range, style) {
    this.add(range, { style });
  }

  line(row, first, last, value, style = {}) {
    const anchor = `${col(first)}${row}`;
    const range = `${anchor}:${col(last)}${row}`;
    this.add(range, { merge: last > first, style });
    this.add(anchor, { values: [[value]] });
  }

  band(row, first, last, title) {
    this.line(row, first, last, title, {
      fill: soft,
      font: { name: font, size: 10, bold: true, color: accent },
      rowHeight: 22,
    });
  }

  table(row, first, headers, rows) {
    const firstCol = col(first);
    const lastCol = col(first + headers.length - 1);
    const header = `${firstCol}${row}:${lastCol}${row}`;
    this.add(header, {
      values: [headers],
      style: {
        fill: soft,
        font: { name: font, size: 10, bold: true, color: ink },
        rowHeight: 23,
      },
    });
    if (rows.length) {
      const body = `${firstCol}${row + 1}:${lastCol}${row + rows.length}`;
      this.add(body, { values: rows });
    }
  }

  value(ref, value) {
    this.add(ref, { values: [[value]] });
  }

  values(ref, values) {
    this.add(ref, { values });
  }

  formula(ref, formula) {
    this.add(ref, { formulas: [[formula]] });
  }

  number(ref, numberFormat) {
    this.add(ref, { numberFormat });
  }

  highlightPending(ref) {
    this.add(ref, { pending: true });
  }

  input(ref) {
    this.style(ref, { fill: inputFill, font: { name: font, size: 10, color: inputInk } });
  }
}

function metricValue(metrics, key) {
  return metrics?.[key] ?? pending;
}

function receiptValue(metrics) {
  return metrics?.receipts ?? null;
}

function coverageLabel(metrics, source) {
  return metrics?.[`${source}_complete`] === false ? '待补覆盖' : '完整';
}

function coverageValues(metrics) {
  return [coverageLabel(metrics, 'shipping'), coverageLabel(metrics, 'fine')];
}

function reasonRows(week, prior, field) {
  const currentReasons = week?.[field] ?? {};
  const priorReasons = prior?.[field] ?? {};
  const primaryCount = field === 'fine_reasons' ? 'errors' : 'unique';
  const source = field === 'fine_reasons' ? 'fine' : 'shipping';
  const reasons = [...new Set([...Object.keys(currentReasons), ...Object.keys(priorReasons)])];
  return reasons
    .sort((a, b) =>
      (currentReasons[b] ?? 0) - (currentReasons[a] ?? 0) ||
      (priorReasons[b] ?? 0) - (priorReasons[a] ?? 0) ||
      a.localeCompare(b, 'zh-CN'))
    .map((reason) => [
      reason,
      currentReasons[reason] ?? (week?.[primaryCount] == null || coverageLabel(week, source) !== '完整' ? pending : 0),
      priorReasons[reason] ?? (prior?.[primaryCount] == null || coverageLabel(prior, source) !== '完整' ? pending : 0),
    ]);
}

function metricRows(rows) {
  return rows.map(({ metrics }) => [
    ...fields.slice(0, 6).map(([, key]) => metricValue(metrics, key)),
    receiptValue(metrics),
    null,
  ]);
}

function formatMetrics(sheet, row, length, first) {
  if (!length) return;
  const last = row + length - 1;
  fields.forEach(([, , numberFormat], offset) => {
    const column = col(first + offset);
    sheet.number(`${column}${row}:${column}${last}`, numberFormat);
  });
  const firstMetric = col(first);
  const lastMetric = col(first + fields.length - 1);
  sheet.highlightPending(`${firstMetric}${row}:${lastMetric}${last}`);
  const receipts = col(first + 6);
  sheet.input(`${receipts}${row}:${receipts}${last}`);
}

function buildSpec(data) {
  const {
    start, end, prior_start: priorStart, prior_end: priorEnd, week, prior,
    months = [], year = {}, people = [], checks = [], issues = [],
  } = data;
  const weeksByDate = new Map((data.weeks ?? []).map((item) => [weekKey(item.start, item.end), item]));
  for (const item of [{ start, end, metrics: week }, { start: priorStart, end: priorEnd, metrics: prior }]) {
    weeksByDate.set(weekKey(item.start, item.end), item);
  }
  const weeks = [...weeksByDate.values()].sort((a, b) => a.start.localeCompare(b.start));
  const historyRows = new Map(weeks.map((item, i) => [weekKey(item.start, item.end), i + 6]));
  const currentRow = historyRows.get(weekKey(start, end));
  const priorRow = historyRows.get(weekKey(priorStart, priorEnd));
  const yearText = end.slice(0, 4);
  const monthRows = new Map(months.map((item, i) => [item.period, i + 6]));
  const focusMonths = new Set(data.focus_months ?? [start.slice(0, 7), end.slice(0, 7)]);
  const focusPeriods = months.filter(({ period }) => focusMonths.has(period));
  const yearPeriods = months.filter(({ period }) => period.startsWith(`${yearText}-`));
  const coveredMonths = (data.covered_months ?? months.map((item) => item.period))
    .filter((month) => month.startsWith(`${yearText}-`) && month <= end.slice(0, 7));
  const coveredRows = coveredMonths.map((period) => monthRows.get(period));
  const shippingReasons = reasonRows(week, prior, 'shipping_reasons');
  const fineReasons = reasonRows(week, prior, 'fine_reasons');
  const noteRow = 23 + Math.max(1, shippingReasons.length, fineReasons.length);
  const noteLabels = ['老板安排事项', '需协调支持', '本周异常事件', '本周工作', '下周计划', '管理建议'];
  const focusRow = noteRow + 4 + noteLabels.length;
  const issuesRow = checks.length ? 12 + checks.length : 10;
  const weekly = new SheetPlan('周报', [35, 20, 20, 20, 29, 15, 15], 0,
    `本周 ${monthLabel(start, end)}     上周 ${monthLabel(priorStart, priorEnd)}`, focusRow + 1 + focusPeriods.length);
  const monthly = new SheetPlan('月度处罚统计', [13, 14, 13, 13, 19, 15, 19, 15, 14, 15, 17, 16], 5,
    `统计截至 ${end}  |  蓝色总收款单数可补录  |  出错率 ≤ 2% 为达标`, Math.max(6, months.length + 5));
  const personalRows = people.flatMap(({ person, week: personalWeek, months: personalMonths = [] }) => [
    { person, scope: '本周', period: monthLabel(start, end), metrics: personalWeek },
    ...personalMonths.map(({ period, metrics }) => ({ person, scope: '月度', period, metrics })),
  ]);
  const personal = new SheetPlan('个人统计', [17, 11, 25, 12, 12, 13, 19, 14, 19, 15, 14, 17, 16], 5,
    `按人员列出本周与相交月份的数据，截至 ${end}。蓝色总收款单数可补录。`, Math.max(6, personalRows.length + 5));
  const annual = new SheetPlan('年度汇总', [22, 17, 17, 19, 19, 17, 20, 17, 15, 15, 15, 17, 16], 5,
    `${yearText} 年  |  累计至 ${end}  |  出错率 ≤ 2% 为达标`, 11 + yearPeriods.length);
  const history = new SheetPlan('历史数据', [15, 15, 12, 12, 16, 19, 14, 19, 15, 14, 17, 16], 5,
    '每行对应完整周区间。蓝色总收款单数可补录，周报将随之更新。', weeks.length + 5);
  const audit = new SheetPlan('对账检查', [30, 61, 69], 5,
    '核对导入行数、汇总一致性及待核对事项。', issuesRow + Math.max(1, issues.length));

  const metricsHeaders = fields.map(([label]) => label);
  const coverageHeaders = ['发货通知覆盖', '收款差错覆盖'];
  const weeklyRows = metricRows(weeks);
  history.table(5, 1, ['周开始', '周结束', ...metricsHeaders, ...coverageHeaders], weeks.map((item, i) => [
    item.start, item.end, ...weeklyRows[i], ...coverageValues(item.metrics),
  ]));
  formatMetrics(history, 6, weeks.length, 3);
  history.add(`K6:K${weeks.length + 5}`, {
    formulas: weeks.map((_, i) => [ratio(`G${i + 6}`, `J${i + 6}`, `M${i + 6}`)]),
  });
  history.highlightPending(`L6:M${weeks.length + 5}`);

  const monthValues = metricRows(months);
  monthly.table(5, 1, ['月份', ...metricsHeaders, '出错率判定', ...coverageHeaders], months.map((item, i) => [
    item.period, ...monthValues[i], null, ...coverageValues(item.metrics),
  ]));
  formatMetrics(monthly, 6, months.length, 2);
  if (months.length) {
    monthly.add(`J6:K${months.length + 5}`, {
      formulas: months.map((_, i) => [
        ratio(`F${i + 6}`, `I${i + 6}`, `M${i + 6}`),
        thresholdStatus(`J${i + 6}`, `'年度汇总'!$K$6`),
      ]),
    });
    monthly.highlightPending(`K6:M${months.length + 5}`);
  }
  months.forEach(({ period }, i) => {
    if (focusMonths.has(period)) {
      monthly.style(`B${i + 6}`, {
        fill: soft, font: { name: font, size: 10, bold: true, color: accent },
      });
    }
  });

  const personalValues = metricRows(personalRows);
  personal.table(5, 1, ['人员', '范围', '区间', ...metricsHeaders, ...coverageHeaders], personalRows.map((item, i) => [
    item.person, item.scope, item.period, ...personalValues[i], ...coverageValues(item.metrics),
  ]));
  if (personalRows.length) {
    formatMetrics(personal, 6, personalRows.length, 4);
    personal.add(`L6:L${personalRows.length + 5}`, {
      formulas: personalRows.map((_, i) => [ratio(`H${i + 6}`, `K${i + 6}`, `N${i + 6}`)]),
    });
    personal.highlightPending(`M6:N${personalRows.length + 5}`);
  } else {
    personal.line(6, 1, 13, '待补人员明细');
  }

  const useMonthlyReceipts = coveredRows.length > 0 && coveredRows.every(Boolean);
  annual.table(5, 1, ['年度', ...metricsHeaders, '达标线', '出错率判定', ...coverageHeaders], [
    [String(yearText), ...metricRows([{ metrics: year }])[0], 0.02, null, ...coverageValues(year)],
  ]);
  formatMetrics(annual, 6, 1, 2);
  if (useMonthlyReceipts) {
    const receipts = coveredRows.map((row) => cellLink(monthly.name, `I${row}`));
    const validMonths = coveredRows.map((row, i) => {
      const count = receipts[i];
      const errors = cellLink(monthly.name, `F${row}`);
      const coverage = cellLink(monthly.name, `M${row}`);
      return `AND(ISNUMBER(${count}),OR(${count}>0,AND(${count}=0,ISNUMBER(${errors}),${errors}=0,${coverage}="完整")))`;
    });
    annual.formula('I6', `=IF(AND(N6="完整",${validMonths.join(',')}),SUM(${receipts.join(',')}),"${pending}")`);
    annual.style('I6', { fill: '#FFFFFF', font: { name: font, size: 10, color: accent } });
  }
  annual.formula('J6', ratio('F6', 'I6', 'N6'));
  annual.number('K6', rateFormat);
  annual.formula('L6', thresholdStatus('J6', '$K$6'));
  annual.highlightPending('L6:N6');
  annual.line(8, 1, 13, useMonthlyReceipts
    ? '年度总收款单数随月度更新。零单量月份须有完整的零差错记录，年度出错率须有完整差错覆盖及正数总单量。'
    : '在蓝色单元格补录年度总收款单数后，可计算年度出错率。', { rowHeight: 22 });

  function linkedMonths(sheet, row, periods) {
    const summary = [
      ['收款单出错笔数', 'F', countFormat],
      ['总收款单数', 'I', countFormat],
      ['出错率', 'J', rateFormat],
      ['处罚笔数', 'G', countFormat],
      ['处罚金额（兰特）', 'H', moneyFormat],
      ['出错率判定', 'K', null],
    ];
    sheet.table(row, 1, ['月份', ...summary.map(([label]) => label)], periods.map(({ period }) => [
      period, ...summary.map(() => null),
    ]));
    if (!periods.length) return;
    sheet.add(`C${row + 1}:H${row + periods.length}`, {
      formulas: periods.map(({ period }) => summary.map(([, source, numberFormat]) => {
        const ref = cellLink(monthly.name, `${source}${monthRows.get(period)}`);
        return numberFormat ? numericLink(ref) : `=${ref}`;
      })),
    });
    summary.forEach(([, , numberFormat], i) => {
      if (numberFormat) {
        const column = col(i + 2);
        sheet.number(`${column}${row + 1}:${column}${row + periods.length}`, numberFormat);
      }
    });
    sheet.highlightPending(`C${row + 1}:H${row + periods.length}`);
  }

  annual.band(10, 1, 7, '月度趋势');
  linkedMonths(annual, 11, yearPeriods);

  weekly.table(5, 1, ['本周收款单出错笔数', '本周出错率', '本周处罚笔数', '本周处罚金额（兰特）'], [
    [null, null, null, null],
  ]);
  [['B6', 'C13', countFormat], ['C6', 'C17', rateFormat], ['D6', 'C14', countFormat], ['E6', 'C15', moneyFormat]]
    .forEach(([to, from, numberFormat]) => {
      weekly.formula(to, `=${from}`);
      weekly.number(to, numberFormat);
    });
  weekly.style('B6:E6', {
    font: { name: font, size: 10, bold: true, color: accent }, rowHeight: 23,
    borders: { bottom: { style: 'thin', color: rule } },
  });
  weekly.highlightPending('B6:E6');
  weekly.band(8, 1, 7, '本周与上周');
  weekly.table(9, 1, ['指标', '本周', '上周', '环比变化', '差值'], fields.map(([label]) => [
    label, null, null, null, null,
  ]));
  fields.forEach(([, key, numberFormat], offset) => {
    const row = 10 + offset;
    const historyCol = col(3 + offset);
    for (const [dst, src] of [['C', currentRow], ['D', priorRow]]) {
      const ref = cellLink(history.name, `${historyCol}${src}`);
      weekly.formula(`${dst}${row}`, numericLink(ref));
    }
    weekly.number(`C${row}:D${row}`, numberFormat);
    const coverageColumn = offset < 3 ? 'L' : 'M';
    const coverage = key === 'receipts' ? '' : [currentRow, priorRow]
      .map((sourceRow) => `,${cellLink(history.name, `${coverageColumn}${sourceRow}`)}="完整"`).join('');
    const both = `AND(ISNUMBER(C${row}),ISNUMBER(D${row})${coverage})`;
    weekly.formula(`E${row}`, `=IF(${both},IF(D${row}<>0,(C${row}-D${row})/D${row},"—"),"${pending}")`);
    weekly.number(`E${row}`, changeFormat);
    weekly.formula(`F${row}`, `=IF(${both},${key === 'error_rate' ? `(C${row}-D${row})*100` : `C${row}-D${row}`},"${pending}")`);
    weekly.number(`F${row}`, key === 'error_rate' ? '0.00" 个百分点"' : numberFormat);
  });
  weekly.highlightPending('C10:F17');
  weekly.line(18, 1, 7, '在「历史数据」补录总收款单数。上周值为 0 时，环比变化显示为「—」。', {
    font: { name: font, size: 10, color: muted }, rowHeight: 21,
  });
  weekly.line(19, 1, 7,
    `覆盖情况  本周发货通知 ${coverageLabel(week, 'shipping')} ／ 收款差错 ${coverageLabel(week, 'fine')}    上周发货通知 ${coverageLabel(prior, 'shipping')} ／ 收款差错 ${coverageLabel(prior, 'fine')}`, {
      font: { name: font, size: 10, color: muted }, rowHeight: 21,
    });
  weekly.band(20, 1, 3, '发货通知异常原因');
  weekly.band(20, 5, 7, '收款单差错原因');
  weekly.table(21, 1, ['异常原因', '本周', '上周'], shippingReasons.length ? shippingReasons : [
    [week?.unique == null ? '待补原因' : '暂无原因明细', metricValue(week, 'unique'), metricValue(prior, 'unique')],
  ]);
  weekly.table(21, 5, ['差错原因', '本周', '上周'], fineReasons.length ? fineReasons : [
    [week?.errors == null ? '待补原因' : '暂无原因明细', metricValue(week, 'errors'), metricValue(prior, 'errors')],
  ]);
  weekly.style(`B22:B${noteRow - 2}`, { wrapText: true, rowHeight: 29 });
  weekly.style(`F22:F${noteRow - 2}`, { wrapText: true, rowHeight: 29 });
  weekly.highlightPending(`C22:D${noteRow - 2}`);
  weekly.highlightPending(`G22:H${noteRow - 2}`);
  weekly.band(noteRow, 1, 7, '管理记录（手填）');
  weekly.table(noteRow + 1, 1, ['汇报人', '岗位', '接收人'], [[
    data.reporter || null, data.position || null, data.recipient || null,
  ]]);
  weekly.input(`B${noteRow + 2}:D${noteRow + 2}`);
  noteLabels.forEach((label, i) => {
    const row = noteRow + 3 + i;
    weekly.value(`B${row}`, label);
    weekly.line(row, 2, 7, '', {
      fill: inputFill, font: { name: font, size: 10, color: inputInk }, wrapText: true, rowHeight: 34,
      borders: { bottom: { style: 'thin', color: '#FFFFFF' } },
    });
  });
  if (focusPeriods.length) {
    weekly.band(focusRow, 1, 7, `本周涉及月份（统计截至 ${end}）`);
    linkedMonths(weekly, focusRow + 1, focusPeriods);
  }

  audit.table(5, 1, ['检查项', '结果'], [
    ['发货通知台账行数', data.shipping_source ?? pending],
    ['处罚台账行数', data.fine_source ?? pending],
    ['待核对项', issues.length],
  ]);
  audit.highlightPending('C6:C7');
  if (checks.length) {
    audit.table(10, 1, ['校验项', '状态', '说明'], checks.map(({ label, status, detail }) => [
      label ?? '', status ?? pending, detail ?? '',
    ]));
    audit.highlightPending(`C11:C${10 + checks.length}`);
    audit.style(`D11:D${10 + checks.length}`, { wrapText: true, rowHeight: 31 });
  }
  audit.table(issuesRow, 1, ['序号', '待核对事项'], issues.length
    ? issues.map((issue, i) => [i + 1, String(issue)])
    : [[null, '本次运行未发现待核对项']]);
  audit.style(`C${issuesRow + 1}:C${issuesRow + Math.max(1, issues.length)}`, {
    wrapText: true, rowHeight: 31,
  });
  return { sheets: [weekly, monthly, personal, annual, history, audit] };
}

async function loadArtifactTool() {
  try {
    const entry = process.env.SALES_WEEKLY_ARTIFACT_TOOL_ENTRY;
    if (entry) return await import(entry.startsWith('file:') ? entry : pathToFileURL(entry).href);
    try {
      return await import('@oai/artifact-tool');
    } catch (error) {
      if (error.code !== 'ERR_MODULE_NOT_FOUND') throw error;
      return await import(pathToFileURL(require.resolve('@oai/artifact-tool')).href);
    }
  } catch (error) {
    throw new Error(`SALES_WEEKLY_ARTIFACT_UNAVAILABLE: ${error.message}`, { cause: error });
  }
}

function applyStyle(range, style) {
  for (const [key, value] of Object.entries(style)) {
    if (key === 'font') {
      for (const [prop, propValue] of Object.entries(value)) range.format.font[prop] = propValue;
    } else {
      range.format[key] = value;
    }
  }
}

async function createWorkbook(spec) {
  const { Workbook, SpreadsheetFile } = await loadArtifactTool();
  const workbook = Workbook.create();
  const sheets = spec.sheets.map((plan) => workbook.worksheets.add(plan.name));
  spec.sheets.forEach((plan, index) => {
    const sheet = sheets[index];
    sheet.showGridLines = false;
    sheet.tabColor = index === 0 ? accent : rule;
    plan.widths.forEach((width, column) => {
      sheet.getRange(`${col(column)}1`).format.columnWidth = width;
    });
    if (plan.freeze) sheet.freezePanes.freezeRows(plan.freeze);
    for (const operation of plan.operations) {
      const range = sheet.getRange(operation.range);
      if (operation.merge) range.merge();
      if (operation.values) {
        range.values = operation.values.map((row) => row.map((value) =>
          typeof value === 'string' && value.startsWith('=') ? `'${value}` : value));
      }
      if (operation.formulas) range.formulas = operation.formulas;
      if (operation.style) applyStyle(range, operation.style);
      if (operation.numberFormat) range.setNumberFormat(operation.numberFormat);
      if (operation.pending) {
        for (const text of [pending, '超标', '请核对']) {
          range.conditionalFormats.add('containsText', {
            text, format: { fill: warningFill, font: { color: warningInk } },
          });
        }
      }
    }
  });
  workbook.recalculate();
  return { workbook, SpreadsheetFile };
}

async function exportArtifact(spec, outputPath) {
  const { workbook, SpreadsheetFile } = await createWorkbook(spec);
  const output = await SpreadsheetFile.exportXlsx(workbook);
  const scratch = await fs.mkdtemp(path.join(os.tmpdir(), 'sales-weekly-xlsx-'));
  const scratchBook = path.join(scratch, 'report.xlsx');
  try {
    await output.save(scratchBook);
    await fs.copyFile(scratchBook, outputPath);
  } finally {
    await fs.rm(`${scratchBook}.inspect.ndjson`, { force: true });
    await fs.rm(scratchBook, { force: true });
    await fs.rmdir(scratch);
  }
}

async function main() {
  const [inputPath, outputPath, mode, ...rest] = process.argv.slice(2);
  if (!inputPath || !outputPath || (mode && mode !== '--spec') || rest.length) {
    throw new Error('用法：node write_report.cjs 输入.json 输出.xlsx [--spec]');
  }
  const json = (await fs.readFile(inputPath, 'utf8')).replace(/^\uFEFF/, '');
  const spec = buildSpec(JSON.parse(json));
  await fs.mkdir(path.dirname(path.resolve(outputPath)), { recursive: true });
  if (mode === '--spec') {
    await fs.writeFile(outputPath, JSON.stringify(spec), 'utf8');
    return;
  }
  await exportArtifact(spec, outputPath);
}

if (require.main === module) {
  main().catch((error) => {
    console.error(error.message);
    process.exitCode = 1;
  });
}

module.exports = { buildSpec, createWorkbook };
