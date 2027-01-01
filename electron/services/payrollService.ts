import ExcelJS from 'exceljs';
import fs from 'fs';
import path from 'path';
import type {
  EmployeeAttendance,
  PayrollRow,
  PayrollRuleConfig,
  SalaryTemplateRow,
} from '../types';

function extractVal(raw: ExcelJS.CellValue): unknown {
  if (raw === null || raw === undefined) return null;
  if (typeof raw === 'object') {
    if ('result' in raw && raw.result !== undefined) return raw.result;
    if ('richText' in raw && Array.isArray(raw.richText)) {
      return raw.richText.map((t) => t.text).join('');
    }
    if ('text' in raw && raw.text !== undefined) return raw.text;
    if (raw instanceof Date) return raw.toISOString().slice(0, 10);
  }
  return raw;
}

function toNum(raw: unknown): number {
  if (raw === null || raw === undefined || raw === '' || raw === '-') return 0;
  const n = Number(raw);
  return Number.isFinite(n) ? n : 0;
}

function toStr(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  return String(raw).trim();
}

/**
 * 读取工资结算模板（如 7月份工资结算-游戏.xlsx），按姓名提取基础薪资档案。
 */
export async function loadSalaryTemplateExcel(filePath: string): Promise<SalaryTemplateRow[]> {
  if (!fs.existsSync(filePath)) {
    throw new Error(`找不到工资模板文件：${filePath}`);
  }

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(filePath);

  // 优先选择包含“分配”或第二个表，否则取第一个表
  const ws =
    wb.worksheets.find((s) => s.name.includes('分配')) ??
    wb.worksheets.find((s) => s.name.includes('工资单')) ??
    wb.worksheets[0];
  if (!ws) {
    throw new Error('工资模板中没有可用的工作表');
  }

  // 自动定位表头行（含“姓名”与“基本工资”）
  let headerRowIdx = 5;
  for (let r = 1; r <= Math.min(12, ws.rowCount); r++) {
    let hasName = false;
    let hasBase = false;
    for (let c = 1; c <= Math.min(35, ws.columnCount); c++) {
      const text = toStr(extractVal(ws.getCell(r, c).value));
      if (text === '姓名') hasName = true;
      if (text.includes('基本工资')) hasBase = true;
    }
    if (hasName && hasBase) {
      headerRowIdx = r;
      break;
    }
  }

  // 根据表头文字映射列号（兼容略有调整的模板）
  const colOf = new Map<string, number>();
  for (let c = 1; c <= ws.columnCount; c++) {
    const label = toStr(extractVal(ws.getCell(headerRowIdx, c).value));
    if (label && !colOf.has(label)) {
      colOf.set(label, c);
    }
  }

  const getCell = (row: number, key: string, fallbackCol: number): unknown => {
    const col = colOf.get(key) ?? fallbackCol;
    return extractVal(ws.getCell(row, col).value);
  };

  const rows: SalaryTemplateRow[] = [];
  const seen = new Set<string>();

  for (let r = headerRowIdx + 1; r <= ws.rowCount; r++) {
    const name = toStr(getCell(r, '姓名', 2));
    if (!name || name === '合计' || name === '总计' || name === '姓名' || name.includes('工资结算表')) {
      continue;
    }
    if (seen.has(name)) continue;
    seen.add(name);

    rows.push({
      name,
      position: toStr(getCell(r, '岗位', 3)),
      phone: toStr(getCell(r, '手机号', 4)),
      baseSalary: toNum(getCell(r, '基本工资', 7)),
      socialAllowance: toNum(getCell(r, '社保补贴', 9)),
      housingAllowance: toNum(getCell(r, '住宿补贴', 10)),
      mealAllowance: toNum(getCell(r, '餐费补贴', 11)),
      nightAllowance: toNum(getCell(r, '夜班补贴', 12)),
      probationPerformance: toNum(getCell(r, '试用期绩效', 13)),
      positionAllowance: toNum(getCell(r, '岗位补贴', 14)),
      performanceSalary: toNum(getCell(r, '绩效工资', 15)),
      commission: toNum(getCell(r, '业绩提成', 16)),
      mealDeduction: toNum(getCell(r, '餐费扣款', 24)),
      otherDeduction: toNum(getCell(r, '其他扣款', 25)),
      bankCard: toStr(getCell(r, '银行卡号', 28)),
    });
  }

  return rows;
}

/**
 * 读取人工在 Excel 上编辑过的完整工资结算表（保留所有手工修改的应发、应扣、请假、满勤等数值，不被考勤规则覆盖）。
 */
export async function loadEditedPayrollExcel(filePath: string): Promise<{
  monthLabel: string;
  rows: PayrollRow[];
}> {
  if (!fs.existsSync(filePath)) {
    throw new Error(`找不到工资表文件：${filePath}`);
  }

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(filePath);

  const ws =
    wb.worksheets.find((s) => s.name.includes('工资结算') || s.name.includes('分配')) ??
    wb.worksheets.find((s) => s.name.includes('工资单')) ??
    wb.worksheets[0];
  if (!ws) {
    throw new Error('工资表 Excel 中没有任何工作表');
  }

  // 从标题行或文件名推断月份标签
  const fileBase = path.parse(filePath).name;
  let monthLabel = fileBase;
  const titleText = toStr(extractVal(ws.getCell(1, 1).value));
  const ymMatch = /(\d{4})[-年](\d{1,2})/.exec(titleText) || /(\d{4})[-年](\d{1,2})/.exec(fileBase);
  if (ymMatch) {
    monthLabel = `${ymMatch[1]}-${ymMatch[2].padStart(2, '0')}`;
  }

  // 自动定位表头行：优先找同时含“姓名”与“基本工资”的行；若为合并单元格跨行，则兼容向上2行查找“姓名”
  let headerRowIdx = 5;
  for (let r = 1; r <= Math.min(12, ws.rowCount); r++) {
    let hasName = false;
    let hasBase = false;
    for (let c = 1; c <= Math.min(35, ws.columnCount); c++) {
      const text = toStr(extractVal(ws.getCell(r, c).value));
      if (text === '姓名') hasName = true;
      if (text.includes('基本工资')) hasBase = true;
    }
    if (hasBase) {
      if (!hasName) {
        for (let up = Math.max(1, r - 2); up < r; up++) {
          for (let c = 1; c <= Math.min(10, ws.columnCount); c++) {
            if (toStr(extractVal(ws.getCell(up, c).value)) === '姓名') hasName = true;
          }
        }
      }
      if (hasName) {
        headerRowIdx = r;
        break;
      }
    }
  }

  const colOf = new Map<string, number>();
  for (let rr = Math.max(1, headerRowIdx - 2); rr <= headerRowIdx; rr++) {
    for (let c = 1; c <= ws.columnCount; c++) {
      const label = toStr(extractVal(ws.getCell(rr, c).value));
      if (label && !colOf.has(label)) colOf.set(label, c);
    }
  }

  const getCell = (row: number, key: string, fallbackCol: number): unknown => {
    const col = colOf.get(key) ?? fallbackCol;
    return extractVal(ws.getCell(row, col).value);
  };

  const rows: PayrollRow[] = [];
  for (let r = headerRowIdx + 1; r <= ws.rowCount; r++) {
    const name = toStr(getCell(r, '姓名', 2));
    if (!name || name === '合计' || name === '总计' || name === '姓名' || name.includes('工资结算表')) {
      continue;
    }

    const nightAllowance = toNum(getCell(r, '夜班补贴', 12));
    const fullAttendance = toNum(getCell(r, '满勤', 8));
    const shift = nightAllowance > 0 ? '夜班' : '白班';

    rows.push({
      rowIndex: 100000 + r,
      indexNo: rows.length + 1,
      name,
      attendanceGroup: 'Excel导入',
      shift,
      position: toStr(getCell(r, '岗位', 3)),
      phone: toStr(getCell(r, '手机号', 4)),
      requiredDays: toNum(getCell(r, '应出勤天数', 5)),
      actualDays: toNum(getCell(r, '实出勤天数', 6)),
      baseSalary: toNum(getCell(r, '基本工资', 7)),
      fullAttendance,
      socialAllowance: toNum(getCell(r, '社保补贴', 9)),
      housingAllowance: toNum(getCell(r, '住宿补贴', 10)),
      mealAllowance: toNum(getCell(r, '餐费补贴', 11)),
      nightAllowance,
      probationPerformance: toNum(getCell(r, '试用期绩效', 13)),
      positionAllowance: toNum(getCell(r, '岗位补贴', 14)),
      performanceSalary: toNum(getCell(r, '绩效工资', 15)),
      commission: toNum(getCell(r, '业绩提成', 16)),
      leaveDays: toNum(getCell(r, '请假天数', 18)),
      leaveDeduction: toNum(getCell(r, '请假扣款', 19)),
      lateCount: toNum(getCell(r, '迟到次数', 20)),
      lateDeduction: toNum(getCell(r, '迟到扣款', 21)),
      missingDeduction: toNum(getCell(r, '缺卡扣款', 22)),
      earlyLeaveDeduction: toNum(getCell(r, '早退扣款', 23)),
      mealDeduction: toNum(getCell(r, '餐费扣款', 24)),
      otherDeduction: toNum(getCell(r, '其他扣款', 25)),
      missingCount: 0,
      lateTotalMinutes: 0,
      absentDays: 0,
      fullAttendanceNote: fullAttendance > 0 ? 'Excel导入(有满勤)' : 'Excel导入',
      bankCard: toStr(getCell(r, '银行卡号', 28)),
      matchedTemplate: true,
    });
  }

  return { monthLabel, rows };
}

/**
 * 依据《考勤制度》图片规则计算单名员工的薪资结算行。
 */
export function buildPayrollRowFromAttendance(
  emp: EmployeeAttendance,
  indexNo: number,
  monthLabel: string,
  rules: PayrollRuleConfig,
  tpl?: SalaryTemplateRow,
): PayrollRow {
  // 迟到阶梯扣款：1-10分钟 20元/次，11-30分钟 30元/次，>30分钟 50元/次
  let lateDeduction = 0;
  for (const rec of emp.dailyRecords) {
    if (rec.lateMinutes > 0) {
      if (rec.lateMinutes <= 10) lateDeduction += rules.latePenalty1To10;
      else if (rec.lateMinutes <= 30) lateDeduction += rules.latePenalty11To30;
      else lateDeduction += rules.latePenaltyOver30;
    }
  }

  // 缺卡/漏打卡扣款：先扣除 Sheet2 请假天数（全天未打卡，每日2次缺卡）对应的缺卡，避免与请假混淆；
  // 剩余实际漏打卡每人每月前 N 次（默认 3 次）免费，超出部分按 10 元/次扣款
  const leaveMissingPunches = Math.round((emp.leaveDays || 0) * 2);
  const missingCount = Math.max(0, emp.totalMissingPunches - leaveMissingPunches);
  const chargeableMissing = Math.max(0, missingCount - rules.missingPunchFreeQuota);
  const missingDeduction = chargeableMissing * rules.missingPunchPenalty;

  // 满勤奖判定
  const reasons: string[] = [];
  if (emp.lateCount >= rules.fullAttendanceMaxLateCount) {
    reasons.push(`迟到${emp.lateCount}次`);
  }
  if (emp.lateTotalMinutes > rules.fullAttendanceMaxLateMinutes) {
    reasons.push(`迟到${emp.lateTotalMinutes}分`);
  }
  if (emp.absentDays > 0) {
    reasons.push(`旷工${emp.absentDays}天`);
  }
  if ((emp.leaveDays || 0) >= 0.5) {
    reasons.push(`请假${emp.leaveDays}天`);
  }
  if (rules.excludeNewOrLeftFullAttendance && monthLabel) {
    if (emp.hireDate && emp.hireDate.startsWith(monthLabel)) reasons.push('本月新入职');
    if (emp.leaveDate && emp.leaveDate.startsWith(monthLabel)) reasons.push('本月离职');
  }

  const fullAttendance = reasons.length === 0 ? rules.fullAttendanceBonus : 0;
  const fullAttendanceNote = reasons.length === 0 ? '满足全勤' : reasons.join('、');

  const baseSalary = tpl?.baseSalary ?? 0;
  let otherDeduction = tpl?.otherDeduction ?? 0;

  // 可选：自动计算旷工扣款（当天工资 + N倍基础工资罚款）
  if (rules.autoAbsentPenalty && emp.absentDays > 0 && baseSalary > 0 && emp.requiredDays > 0) {
    const dailyBase = baseSalary / emp.requiredDays;
    otherDeduction += Number((dailyBase * emp.absentDays * (1 + rules.absentPenaltyMultiplier)).toFixed(2));
  }

  const nightAllowance = tpl
    ? tpl.nightAllowance
    : emp.shift === '夜班'
      ? rules.nightShiftAllowance
      : 0;

  return {
    rowIndex: emp.rowIndex,
    indexNo,
    name: emp.name,
    attendanceGroup: emp.attendanceGroup,
    shift: emp.shift,
    position: tpl?.position || emp.position || '',
    phone: tpl?.phone || '',
    requiredDays: emp.requiredDays,
    actualDays: emp.workdayPresentDays,
    baseSalary,
    fullAttendance,
    socialAllowance: tpl?.socialAllowance ?? 0,
    housingAllowance: tpl?.housingAllowance ?? 0,
    mealAllowance: tpl?.mealAllowance ?? 0,
    nightAllowance,
    probationPerformance: tpl?.probationPerformance ?? 0,
    positionAllowance: tpl?.positionAllowance ?? 0,
    performanceSalary: tpl?.performanceSalary ?? 0,
    commission: tpl?.commission ?? 0,
    leaveDays: emp.leaveDays || 0,
    leaveDeduction: 0,
    lateCount: emp.lateCount,
    lateDeduction,
    missingDeduction,
    earlyLeaveDeduction: 0,
    mealDeduction: tpl?.mealDeduction ?? 0,
    otherDeduction,
    missingCount,
    lateTotalMinutes: emp.lateTotalMinutes,
    absentDays: emp.absentDays,
    fullAttendanceNote,
    bankCard: tpl?.bankCard ?? '',
    matchedTemplate: Boolean(tpl),
  };
}

/**
 * 导出严格对齐《7月份工资结算-游戏.xlsx》结构的工资结算表（带 Excel 公式）。
 */
export async function exportPayrollWorkbook(
  monthLabel: string,
  rows: PayrollRow[],
  outputPath: string,
): Promise<string> {
  const wb = new ExcelJS.Workbook();
  wb.creator = '飞书考勤与薪资结算工具';

  const sheetTitle = `${monthLabel.replace('-', '年')}月工资结算`;
  const ws = wb.addWorksheet(sheetTitle.slice(0, 31));

  const FONT = '微软雅黑';
  const BORDER: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
  };
  const fill = (hex: string): ExcelJS.Fill => ({
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: `FF${hex}` },
  });

  // 标题行（合并 R1:R2, A:AE）
  ws.mergeCells('A1:AE2');
  const titleCell = ws.getCell('A1');
  titleCell.value = `游森 ${monthLabel} 工资结算表`;
  titleCell.font = { name: FONT, size: 16, bold: true, color: { argb: 'FF1F4E79' } };
  titleCell.alignment = { horizontal: 'center', vertical: 'middle' };
  ws.getRow(1).height = 22;
  ws.getRow(2).height = 22;

  // 多级表头（对齐原模板第 3~5 行）
  const fixedCols = ['编号', '姓名', '岗位', '手机号', '应出勤天数', '实出勤天数'];
  fixedCols.forEach((label, idx) => {
    const col = idx + 1;
    ws.mergeCells(3, col, 5, col);
    const cell = ws.getCell(3, col);
    cell.value = label;
    cell.font = { name: FONT, size: 9, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = fill('1F4E79');
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    cell.border = BORDER;
  });

  ws.mergeCells('G3:AE3');
  const detailHdr = ws.getCell('G3');
  detailHdr.value = '工资明细';
  detailHdr.font = { name: FONT, size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
  detailHdr.fill = fill('1F4E79');
  detailHdr.alignment = { horizontal: 'center', vertical: 'middle' };
  detailHdr.border = BORDER;

  ws.mergeCells('G4:Q4');
  const grossHdr = ws.getCell('G4');
  grossHdr.value = '应发工资';
  grossHdr.font = { name: FONT, size: 9, bold: true, color: { argb: 'FF0C4A6E' } };
  grossHdr.fill = fill('DBEAFE');
  grossHdr.alignment = { horizontal: 'center', vertical: 'middle' };
  grossHdr.border = BORDER;

  ws.mergeCells('R4:Z4');
  const dedHdr = ws.getCell('R4');
  dedHdr.value = '应扣工资';
  dedHdr.font = { name: FONT, size: 9, bold: true, color: { argb: 'FF991B1B' } };
  dedHdr.fill = fill('FEE2E2');
  dedHdr.alignment = { horizontal: 'center', vertical: 'middle' };
  dedHdr.border = BORDER;

  ws.mergeCells('AA4:AA5');
  const netHdr = ws.getCell('AA4');
  netHdr.value = '实发工资';
  netHdr.font = { name: FONT, size: 9, bold: true, color: { argb: 'FF065F46' } };
  netHdr.fill = fill('D1FAE5');
  netHdr.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  netHdr.border = BORDER;

  ws.mergeCells('AB4:AE5');
  const bankHdr = ws.getCell('AB4');
  bankHdr.value = '银行卡号';
  bankHdr.font = { name: FONT, size: 9, bold: true, color: { argb: 'FFFFFFFF' } };
  bankHdr.fill = fill('334155');
  bankHdr.alignment = { horizontal: 'center', vertical: 'middle' };
  bankHdr.border = BORDER;

  const row5Labels: Record<number, string> = {
    7: '基本工资',
    8: '满勤',
    9: '社保补贴',
    10: '住宿补贴',
    11: '餐费补贴',
    12: '夜班补贴',
    13: '试用期绩效',
    14: '岗位补贴',
    15: '绩效工资',
    16: '业绩提成',
    17: '共计',
    18: '请假天数',
    19: '请假扣款',
    20: '迟到次数',
    21: '迟到扣款',
    22: '缺卡扣款',
    23: '早退扣款',
    24: '餐费扣款',
    25: '其他扣款',
    26: '共计',
  };

  Object.entries(row5Labels).forEach(([colStr, label]) => {
    const col = Number(colStr);
    const c = ws.getCell(5, col);
    c.value = label;
    c.font = { name: FONT, size: 9, bold: true, color: { argb: 'FF1E293B' } };
    c.fill = col <= 17 ? fill('EFF6FF') : fill('FEF2F2');
    c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    c.border = BORDER;
  });

  ws.getRow(3).height = 22;
  ws.getRow(4).height = 22;
  ws.getRow(5).height = 24;

  // 数据行（第 6 行开始）
  rows.forEach((item, idx) => {
    const r = 6 + idx;
    const grossVal =
      item.baseSalary +
      item.fullAttendance +
      item.socialAllowance +
      item.housingAllowance +
      item.mealAllowance +
      item.nightAllowance +
      item.probationPerformance +
      item.positionAllowance +
      item.performanceSalary +
      item.commission;
    const dedVal =
      item.leaveDeduction +
      item.lateDeduction +
      item.missingDeduction +
      item.earlyLeaveDeduction +
      item.mealDeduction +
      item.otherDeduction;
    const netVal = grossVal - dedVal;

    ws.getCell(r, 1).value = item.indexNo;
    ws.getCell(r, 2).value = item.name;
    ws.getCell(r, 3).value = item.position;
    ws.getCell(r, 4).value = item.phone;
    ws.getCell(r, 5).value = item.requiredDays;
    ws.getCell(r, 6).value = item.actualDays;

    ws.getCell(r, 7).value = item.baseSalary;
    ws.getCell(r, 8).value = item.fullAttendance;
    ws.getCell(r, 9).value = item.socialAllowance;
    ws.getCell(r, 10).value = item.housingAllowance;
    ws.getCell(r, 11).value = item.mealAllowance;
    ws.getCell(r, 12).value = item.nightAllowance;
    ws.getCell(r, 13).value = item.probationPerformance;
    ws.getCell(r, 14).value = item.positionAllowance;
    ws.getCell(r, 15).value = item.performanceSalary;
    ws.getCell(r, 16).value = item.commission;
    ws.getCell(r, 17).value = { formula: `SUM(G${r}:P${r})`, result: Number(grossVal.toFixed(2)) };

    ws.getCell(r, 18).value = item.leaveDays;
    ws.getCell(r, 19).value = item.leaveDeduction;
    ws.getCell(r, 20).value = item.lateCount;
    ws.getCell(r, 21).value = item.lateDeduction;
    ws.getCell(r, 22).value = item.missingDeduction;
    ws.getCell(r, 23).value = item.earlyLeaveDeduction;
    ws.getCell(r, 24).value = item.mealDeduction;
    ws.getCell(r, 25).value = item.otherDeduction;
    ws.getCell(r, 26).value = {
      formula: `SUM(S${r},U${r}:Y${r})`,
      result: Number(dedVal.toFixed(2)),
    };

    ws.getCell(r, 27).value = { formula: `Q${r}-Z${r}`, result: Number(netVal.toFixed(2)) };

    ws.mergeCells(r, 28, r, 31);
    ws.getCell(r, 28).value = item.bankCard;

    for (let c = 1; c <= 31; c++) {
      const cell = ws.getCell(r, c);
      cell.font = { name: FONT, size: 9, color: { argb: 'FF1E293B' } };
      cell.border = BORDER;
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
      if (idx % 2 === 1) cell.fill = fill('F8FAFC');
      if (c === 17) {
        cell.font = { name: FONT, size: 9, bold: true, color: { argb: 'FF0C4A6E' } };
        cell.fill = fill('EFF6FF');
      } else if (c === 26) {
        cell.font = { name: FONT, size: 9, bold: true, color: { argb: 'FF991B1B' } };
        cell.fill = fill('FEF2F2');
      } else if (c === 27) {
        cell.font = { name: FONT, size: 9, bold: true, color: { argb: 'FF065F46' } };
        cell.fill = fill('ECFDF5');
      } else if (c === 12 && item.nightAllowance > 0) {
        cell.fill = fill('EDE9FE');
      }
      if (c >= 7 && c <= 27 && c !== 18 && c !== 20) {
        cell.numFmt = '#,##0.00';
      }
    }
    ws.getRow(r).height = 20;
  });

  // 合计行
  const totalRow = 6 + rows.length;
  const lastDataRow = 5 + rows.length;
  ws.mergeCells(totalRow, 1, totalRow, 4);
  ws.getCell(totalRow, 1).value = `合计（共 ${rows.length} 人）`;
  for (let c = 1; c <= 31; c++) {
    const cell = ws.getCell(totalRow, c);
    cell.font = { name: FONT, size: 9, bold: true, color: { argb: 'FF0F172A' } };
    cell.fill = fill('E2E8F0');
    cell.border = BORDER;
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    if (rows.length > 0 && c >= 7 && c <= 27) {
      const colLetter = ws.getColumn(c).letter;
      cell.value = { formula: `SUM(${colLetter}6:${colLetter}${lastDataRow})` };
      if (c !== 18 && c !== 20) cell.numFmt = '#,##0.00';
    }
  }
  ws.getRow(totalRow).height = 24;

  // 列宽
  const widths: Record<number, number> = {
    1: 6,
    2: 10,
    3: 9,
    4: 14,
    5: 10,
    6: 10,
    7: 11,
    8: 8,
    9: 10,
    10: 10,
    11: 10,
    12: 10,
    13: 11,
    14: 10,
    15: 10,
    16: 10,
    17: 12,
    18: 9,
    19: 10,
    20: 9,
    21: 10,
    22: 10,
    23: 10,
    24: 10,
    25: 10,
    26: 12,
    27: 13,
    28: 8,
    29: 8,
    30: 8,
    31: 10,
  };
  Object.entries(widths).forEach(([c, w]) => {
    ws.getColumn(Number(c)).width = w;
  });

  ws.views = [{ state: 'frozen', xSplit: 2, ySplit: 5 }];
  fs.mkdirSync(path.dirname(path.resolve(outputPath)), { recursive: true });
  await wb.xlsx.writeFile(outputPath);
  return outputPath;
}
