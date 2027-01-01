import ExcelJS from 'exceljs';
import fs from 'fs';
import path from 'path';
import type { AttendanceWorkbookData, EmployeeAttendance } from '../types';

const FONT_NAME = '微软雅黑';

const THIN_BORDER: Partial<ExcelJS.Borders> = {
  top: { style: 'thin', color: { argb: 'FFD0D7DE' } },
  left: { style: 'thin', color: { argb: 'FFD0D7DE' } },
  bottom: { style: 'thin', color: { argb: 'FFD0D7DE' } },
  right: { style: 'thin', color: { argb: 'FFD0D7DE' } },
};

const fillSolid = (hex: string): ExcelJS.Fill => ({
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: `FF${hex}` },
});

const HEADER_FILL = fillSolid('1F4E79');
const DAY_FILL = fillSolid('E8F4FD');
const NIGHT_FILL = fillSolid('EDE7F6');
const LATE_FILL = fillSolid('FFF3CD');
const MISSING_FILL = fillSolid('FDE8E8');
const REST_FILL = fillSolid('F2F4F7');
const REST_PUNCH_FILL = fillSolid('E3F2FD');
const OK_FILL = fillSolid('E6F4EA');
const ZEBRA_FILL = fillSolid('F8FAFC');
const TOTAL_FILL = fillSolid('EAEEF2');

function sanitizeFilename(name: string): string {
  return name.replace(/[\\/:*?"<>|\r\n]+/g, '_').trim() || '未命名';
}

function autoFitColumns(ws: ExcelJS.Worksheet, minW = 8, maxW = 36): void {
  ws.columns.forEach((col) => {
    let maxLen = 0;
    col.eachCell?.({ includeEmpty: false }, (cell) => {
      const val = cell.value;
      if (val === null || val === undefined) return;
      const firstLine = String(val).split('\n')[0] || '';
      let len = 0;
      for (const ch of firstLine) {
        len += ch.charCodeAt(0) > 127 ? 2.0 : 1.05;
      }
      if (len > maxLen) maxLen = len;
    });
    col.width = Math.max(minW, Math.min(maxW, maxLen + 3));
  });
}

const SUMMARY_HEADERS = [
  '姓名',
  '部门',
  '职务',
  '考勤组',
  '班次',
  '班次识别方式',
  '应出勤天数',
  '工作日出勤天数',
  '休息日出勤天数',
  '休息/未排班天数',
  '实际出勤(小时)',
  '班内工作(小时)',
  '迟到次数',
  '迟到时长(分钟)',
  '严重迟到次数',
  '早退次数',
  '上班缺卡',
  '下班缺卡',
  '总缺卡次数',
  '旷工天数',
  '请假天数',
  '请假日期',
  '缺勤时长(小时)',
  '补卡次数',
  '加班总时长(小时)',
];

function writeSummarySheet(
  ws: ExcelJS.Worksheet,
  title: string,
  monthLabel: string,
  employees: EmployeeAttendance[],
): void {
  const totalCols = SUMMARY_HEADERS.length;
  ws.mergeCells(1, 1, 1, totalCols);
  const titleCell = ws.getCell(1, 1);
  titleCell.value = `${title}（${monthLabel}）`;
  titleCell.font = { name: FONT_NAME, size: 14, bold: true, color: { argb: 'FF1F4E79' } };
  titleCell.alignment = { horizontal: 'left', vertical: 'middle' };
  ws.getRow(1).height = 28;

  const dayCnt = employees.filter((e) => e.shift === '白班').length;
  const nightCnt = employees.filter((e) => e.shift === '夜班').length;
  const totalLate = employees.reduce((s, e) => s + e.lateCount, 0);
  const totalMissing = employees.reduce((s, e) => s + e.totalMissingPunches, 0);

  ws.mergeCells(2, 1, 2, totalCols);
  const subCell = ws.getCell(2, 1);
  subCell.value = `共 ${employees.length} 人（白班 ${dayCnt} 人 / 夜班 ${nightCnt} 人）  |  迟到总人次：${totalLate}  |  缺卡总次数：${totalMissing}`;
  subCell.font = { name: FONT_NAME, size: 9, color: { argb: 'FF57606A' } };
  subCell.alignment = { horizontal: 'left', vertical: 'middle' };
  ws.getRow(2).height = 18;

  const headerRow = ws.getRow(3);
  SUMMARY_HEADERS.forEach((h, i) => {
    const c = headerRow.getCell(i + 1);
    c.value = h;
    c.font = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = HEADER_FILL;
    c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    c.border = THIN_BORDER;
  });
  headerRow.height = 28;

  employees.forEach((e, idx) => {
    const r = ws.getRow(4 + idx);
    const values = [
      e.name,
      e.department,
      e.position,
      e.attendanceGroup,
      e.shift,
      e.shiftSource,
      e.requiredDays,
      e.workdayPresentDays,
      e.restdayPresentDays,
      e.restOrUnscheduledDays,
      e.actualHours,
      e.inShiftHours,
      e.lateCount,
      e.lateTotalMinutes,
      e.severeLateCount,
      e.earlyLeaveCount,
      e.missingInCount,
      e.missingOutCount,
      e.totalMissingPunches,
      e.absentDays,
      e.leaveDays || 0,
      e.leaveDateText || '',
      e.absenceHours,
      e.cardRepairCount,
      e.overtimeTotalHours,
    ];
    values.forEach((v, cIdx) => {
      const cell = r.getCell(cIdx + 1);
      cell.value = v;
      cell.font = { name: FONT_NAME, size: 9, color: { argb: 'FF24292F' } };
      cell.border = THIN_BORDER;
      cell.alignment = { horizontal: cIdx === 1 || cIdx === 3 ? 'left' : 'center', vertical: 'middle', wrapText: true };
      if (idx % 2 === 1) cell.fill = ZEBRA_FILL;

      if (cIdx === 4) {
        cell.fill = e.shift === '夜班' ? NIGHT_FILL : DAY_FILL;
        cell.font = {
          name: FONT_NAME,
          size: 9,
          bold: true,
          color: { argb: e.shift === '夜班' ? 'FF5B21B6' : 'FF0C4A6E' },
        };
      } else if ((cIdx === 12 || cIdx === 13) && e.lateCount > 0) {
        cell.fill = LATE_FILL;
      } else if ((cIdx === 16 || cIdx === 17 || cIdx === 18) && e.totalMissingPunches > 0) {
        cell.fill = MISSING_FILL;
      } else if (cIdx === 19 && e.absentDays > 0) {
        cell.fill = MISSING_FILL;
      }
    });
    r.height = 20;
  });

  if (employees.length > 0) {
    const tr = ws.getRow(4 + employees.length);
    const sumMap = new Map<number, number>([
      [7, employees.reduce((s, e) => s + e.requiredDays, 0)],
      [8, employees.reduce((s, e) => s + e.workdayPresentDays, 0)],
      [9, employees.reduce((s, e) => s + e.restdayPresentDays, 0)],
      [10, employees.reduce((s, e) => s + e.restOrUnscheduledDays, 0)],
      [11, Number(employees.reduce((s, e) => s + e.actualHours, 0).toFixed(1))],
      [12, Number(employees.reduce((s, e) => s + e.inShiftHours, 0).toFixed(1))],
      [13, employees.reduce((s, e) => s + e.lateCount, 0)],
      [14, employees.reduce((s, e) => s + e.lateTotalMinutes, 0)],
      [15, employees.reduce((s, e) => s + e.severeLateCount, 0)],
      [16, employees.reduce((s, e) => s + e.earlyLeaveCount, 0)],
      [17, employees.reduce((s, e) => s + e.missingInCount, 0)],
      [18, employees.reduce((s, e) => s + e.missingOutCount, 0)],
      [19, employees.reduce((s, e) => s + e.totalMissingPunches, 0)],
      [20, Number(employees.reduce((s, e) => s + e.absentDays, 0).toFixed(1))],
      [21, Number(employees.reduce((s, e) => s + (e.leaveDays || 0), 0).toFixed(1))],
      [23, Number(employees.reduce((s, e) => s + e.absenceHours, 0).toFixed(1))],
      [24, employees.reduce((s, e) => s + e.cardRepairCount, 0)],
      [25, Number(employees.reduce((s, e) => s + e.overtimeTotalHours, 0).toFixed(1))],
    ]);
    for (let c = 1; c <= totalCols; c++) {
      const cell = tr.getCell(c);
      if (c === 1) cell.value = '合计';
      else if (c === 2) cell.value = `${employees.length} 人`;
      else if (sumMap.has(c)) cell.value = sumMap.get(c);
      cell.font = { name: FONT_NAME, size: 9, bold: true, color: { argb: 'FF24292F' } };
      cell.fill = TOTAL_FILL;
      cell.border = THIN_BORDER;
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
    }
    tr.height = 22;
  }

  ws.views = [{ state: 'frozen', xSplit: 1, ySplit: 3 }];
  ws.autoFilter = {
    from: { row: 3, column: 1 },
    to: { row: 3 + employees.length, column: totalCols },
  };
  autoFitColumns(ws);
}

function writeAbnormalSheet(
  ws: ExcelJS.Worksheet,
  monthLabel: string,
  employees: EmployeeAttendance[],
): void {
  const headers = ['姓名', '考勤组', '班次', '日期', '星期', '异常说明', '上班打卡', '下班打卡', '迟到(分钟)', '原始记录'];
  ws.mergeCells(1, 1, 1, headers.length);
  const tc = ws.getCell(1, 1);
  tc.value = `考勤异常明细（${monthLabel}）`;
  tc.font = { name: FONT_NAME, size: 14, bold: true, color: { argb: 'FF1F4E79' } };
  tc.alignment = { horizontal: 'left', vertical: 'middle' };
  ws.getRow(1).height = 28;

  const hRow = ws.getRow(2);
  headers.forEach((h, i) => {
    const c = hRow.getCell(i + 1);
    c.value = h;
    c.font = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = HEADER_FILL;
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.border = THIN_BORDER;
  });
  hRow.height = 24;

  let rIdx = 3;
  for (const e of employees) {
    for (const rec of e.dailyRecords) {
      if (!rec.isAbnormal) continue;
      const r = ws.getRow(rIdx);
      const vals = [
        e.name,
        e.attendanceGroup,
        e.shift,
        rec.date,
        rec.weekday,
        rec.summaryStatus,
        rec.inTime || '-',
        rec.outTime || '-',
        rec.lateMinutes > 0 ? rec.lateMinutes : '',
        rec.raw,
      ];
      vals.forEach((v, cIdx) => {
        const cell = r.getCell(cIdx + 1);
        cell.value = v;
        cell.font = { name: FONT_NAME, size: 9, color: { argb: 'FF24292F' } };
        cell.border = THIN_BORDER;
        cell.alignment = { horizontal: cIdx === 5 || cIdx === 9 ? 'left' : 'center', vertical: 'middle' };
        if (cIdx === 2) cell.fill = e.shift === '夜班' ? NIGHT_FILL : DAY_FILL;
        else if (cIdx === 5) cell.fill = rec.summaryStatus.includes('缺卡') ? MISSING_FILL : LATE_FILL;
      });
      r.height = 19;
      rIdx++;
    }
  }

  ws.views = [{ state: 'frozen', xSplit: 1, ySplit: 2 }];
  if (rIdx > 3) {
    ws.autoFilter = {
      from: { row: 2, column: 1 },
      to: { row: rIdx - 1, column: headers.length },
    };
  }
  autoFitColumns(ws);
}

function writeDailyMatrixSheet(
  ws: ExcelJS.Worksheet,
  data: AttendanceWorkbookData,
  employees: EmployeeAttendance[],
): void {
  const baseHeaders = ['姓名', '考勤组', '班次'];
  const totalCols = baseHeaders.length + data.dates.length;

  ws.mergeCells(1, 1, 1, totalCols);
  const tc = ws.getCell(1, 1);
  tc.value = `每日打卡明细总表（${data.monthLabel}）`;
  tc.font = { name: FONT_NAME, size: 14, bold: true, color: { argb: 'FF1F4E79' } };
  tc.alignment = { horizontal: 'left', vertical: 'middle' };
  ws.getRow(1).height = 28;

  const hRow = ws.getRow(2);
  baseHeaders.forEach((h, i) => {
    const c = hRow.getCell(i + 1);
    c.value = h;
    c.font = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = HEADER_FILL;
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.border = THIN_BORDER;
  });

  data.dates.forEach((d, i) => {
    const shortW = d.weekday.replace('星期', '周');
    const c = hRow.getCell(baseHeaders.length + 1 + i);
    c.value = shortW ? `${d.date.slice(5)}\n${shortW}` : d.date.slice(5);
    c.font = { name: FONT_NAME, size: 9, bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = HEADER_FILL;
    c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    c.border = THIN_BORDER;
  });
  hRow.height = 30;

  employees.forEach((e, idx) => {
    const r = ws.getRow(3 + idx);
    r.getCell(1).value = e.name;
    r.getCell(2).value = e.attendanceGroup;
    r.getCell(3).value = e.shift;
    for (let c = 1; c <= 3; c++) {
      const cell = r.getCell(c);
      cell.font = { name: FONT_NAME, size: 9, color: { argb: 'FF24292F' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
      cell.border = THIN_BORDER;
    }
    r.getCell(3).fill = e.shift === '夜班' ? NIGHT_FILL : DAY_FILL;

    e.dailyRecords.forEach((rec, dIdx) => {
      const cell = r.getCell(baseHeaders.length + 1 + dIdx);
      let text = '-';
      let fill = REST_FILL;

      if (rec.dayType === '休息') {
        text = '休';
        fill = REST_FILL;
      } else if (rec.dayType === '休息打卡') {
        text = `休打\n${rec.inTime || '-'}/${rec.outTime || '-'}`;
        fill = REST_PUNCH_FILL;
      } else if (rec.dayType === '未打卡') {
        text = '未打';
        fill = REST_FILL;
      } else if (rec.summaryStatus === '正常') {
        text = `${rec.inTime || '-'}\n${rec.outTime || '-'}`;
        fill = OK_FILL;
      } else if (rec.summaryStatus.includes('缺卡')) {
        text = `${rec.summaryStatus}\n${rec.inTime || '-'}/${rec.outTime || '-'}`;
        fill = MISSING_FILL;
      } else {
        text = `${rec.summaryStatus}\n${rec.inTime || '-'}/${rec.outTime || '-'}`;
        fill = LATE_FILL;
      }

      cell.value = text;
      cell.font = { name: FONT_NAME, size: 8, color: { argb: 'FF24292F' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      cell.fill = fill;
      cell.border = THIN_BORDER;
    });
    r.height = 28;
  });

  ws.views = [{ state: 'frozen', xSplit: 3, ySplit: 2 }];
  ws.getColumn(1).width = 10;
  ws.getColumn(2).width = 18;
  ws.getColumn(3).width = 8;
  for (let i = 0; i < data.dates.length; i++) {
    ws.getColumn(baseHeaders.length + 1 + i).width = 11.5;
  }
}

export async function exportSummaryWorkbook(
  data: AttendanceWorkbookData,
  employees: EmployeeAttendance[],
  outputPath: string,
): Promise<string> {
  const wb = new ExcelJS.Workbook();
  wb.creator = '飞书考勤与薪资结算工具';

  const wsAll = wb.addWorksheet('全部汇总');
  writeSummarySheet(wsAll, '全员月度考勤汇总', data.monthLabel, employees);

  const wsDay = wb.addWorksheet('白班汇总');
  writeSummarySheet(
    wsDay,
    '白班人员月度考勤汇总',
    data.monthLabel,
    employees.filter((e) => e.shift === '白班'),
  );

  const wsNight = wb.addWorksheet('夜班汇总');
  writeSummarySheet(
    wsNight,
    '夜班人员月度考勤汇总',
    data.monthLabel,
    employees.filter((e) => e.shift === '夜班'),
  );

  const wsAbn = wb.addWorksheet('异常明细');
  writeAbnormalSheet(wsAbn, data.monthLabel, employees);

  const wsDaily = wb.addWorksheet('每日打卡明细');
  writeDailyMatrixSheet(wsDaily, data, employees);

  if (data.leaveEntries && data.leaveEntries.length > 0) {
    const wsLeave = wb.addWorksheet('请假名单统计');
    writeLeaveSummarySheet(wsLeave, data);
  }

  fs.mkdirSync(path.dirname(path.resolve(outputPath)), { recursive: true });
  await wb.xlsx.writeFile(outputPath);
  return outputPath;
}

/** 导出与参考图二一致的分组请假名单统计表 */
function writeLeaveSummarySheet(
  ws: ExcelJS.Worksheet,
  data: AttendanceWorkbookData,
): void {
  const sections: string[] = [];
  for (const entry of data.leaveEntries) {
    if (!sections.includes(entry.section)) sections.push(entry.section);
  }

  const colCount = 8;
  let r = 1;
  for (const sec of sections) {
    ws.mergeCells(r, 1, r, colCount);
    const secCell = ws.getCell(r, 1);
    secCell.value = sec;
    secCell.font = { name: FONT_NAME, size: 13, bold: true, color: { argb: 'FF1F4E79' } };
    secCell.fill = fillSolid('E2E8F0');
    secCell.alignment = { horizontal: 'center', vertical: 'middle' };
    secCell.border = THIN_BORDER;
    ws.getRow(r).height = 28;
    r++;

    const headers = ['姓名', '日期', '请假天数', '请假原因', '其他', '全天缺卡(天)', '半天缺卡(次)', '匹配状态'];
    headers.forEach((h, i) => {
      const c = ws.getCell(r, i + 1);
      c.value = h;
      c.font = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
      c.fill = HEADER_FILL;
      c.alignment = { horizontal: 'center', vertical: 'middle' };
      c.border = THIN_BORDER;
    });
    ws.getRow(r).height = 24;
    r++;

    const groupEntries = data.leaveEntries.filter((e) => e.section === sec);
    for (const e of groupEntries) {
      const vals = [
        e.name,
        e.dateText || '-',
        e.leaveDaysText,
        e.reason || '-',
        e.other || '',
        e.fullMissingDays,
        e.halfMissingCount,
        e.matched ? '已匹配考勤' : '考勤表未找到',
      ];
      vals.forEach((v, cIdx) => {
        const cell = ws.getCell(r, cIdx + 1);
        cell.value = v;
        cell.font = { name: FONT_NAME, size: 9, color: { argb: 'FF24292F' } };
        cell.alignment = { horizontal: cIdx === 1 ? 'left' : 'center', vertical: 'middle', wrapText: true };
        cell.border = THIN_BORDER;
        if (!e.matched) {
          cell.fill = LATE_FILL;
        } else if (cIdx === 2 && e.leaveDays > 0) {
          cell.fill = MISSING_FILL;
          cell.font = { name: FONT_NAME, size: 9, bold: true, color: { argb: 'FF991B1B' } };
        }
      });
      ws.getRow(r).height = 22;
      r++;
    }
    r++; // 分组之间空一行
  }

  ws.getColumn(1).width = 12;
  ws.getColumn(2).width = 30;
  ws.getColumn(3).width = 12;
  ws.getColumn(4).width = 12;
  ws.getColumn(5).width = 16;
  ws.getColumn(6).width = 13;
  ws.getColumn(7).width = 13;
  ws.getColumn(8).width = 14;
}

export async function exportIndividualWorkbook(
  data: AttendanceWorkbookData,
  emp: EmployeeAttendance,
  outputPath: string,
): Promise<string> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet(`${sanitizeFilename(emp.name)}考勤`.slice(0, 31));
  const headers = ['日期', '星期', '类型', '状态', '上班打卡', '下班打卡', '迟到(分钟)', '原始飞书记录'];

  ws.mergeCells(1, 1, 1, headers.length);
  const tc = ws.getCell(1, 1);
  tc.value = `${emp.name} — ${data.monthLabel} 个人考勤明细（${emp.shift}）`;
  tc.font = { name: FONT_NAME, size: 14, bold: true, color: { argb: 'FF1F4E79' } };
  tc.alignment = { horizontal: 'left', vertical: 'middle' };
  ws.getRow(1).height = 28;

  const infoRows: Array<Array<string | number>> = [
    ['姓名', emp.name, '考勤组', emp.attendanceGroup, '班次', `${emp.shift}（${emp.shiftSource}）`, '部门', emp.department || '-'],
    ['应出勤天数', emp.requiredDays, '工作日出勤', emp.workdayPresentDays, '休息日出勤', emp.restdayPresentDays, '实际工时(h)', emp.actualHours],
    ['迟到次数', emp.lateCount, '迟到时长(分)', emp.lateTotalMinutes, '缺卡次数', emp.totalMissingPunches, '旷工天数', emp.absentDays],
    ['补卡次数', emp.cardRepairCount, '缺勤时长(h)', emp.absenceHours, '加班时长(h)', emp.overtimeTotalHours, '职务', emp.position || '-'],
  ];

  infoRows.forEach((vals, rOffset) => {
    const r = ws.getRow(2 + rOffset);
    vals.forEach((v, cIdx) => {
      const cell = r.getCell(cIdx + 1);
      cell.value = v;
      cell.border = THIN_BORDER;
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      if (cIdx % 2 === 0) {
        cell.font = { name: FONT_NAME, size: 9, bold: true, color: { argb: 'FF24292F' } };
        cell.fill = TOTAL_FILL;
      } else {
        cell.font = { name: FONT_NAME, size: 9, color: { argb: 'FF24292F' } };
        if (rOffset === 0 && cIdx === 5) cell.fill = emp.shift === '夜班' ? NIGHT_FILL : DAY_FILL;
        else if (rOffset === 2 && (cIdx === 1 || cIdx === 3) && emp.lateCount > 0) cell.fill = LATE_FILL;
        else if (rOffset === 2 && (cIdx === 5 || cIdx === 7) && (emp.totalMissingPunches > 0 || emp.absentDays > 0)) cell.fill = MISSING_FILL;
      }
    });
    r.height = 21;
  });

  const hRow = ws.getRow(7);
  headers.forEach((h, i) => {
    const c = hRow.getCell(i + 1);
    c.value = h;
    c.font = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = HEADER_FILL;
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.border = THIN_BORDER;
  });
  hRow.height = 24;

  emp.dailyRecords.forEach((rec, idx) => {
    const r = ws.getRow(8 + idx);
    const vals: Array<string | number> = [
      rec.date,
      rec.weekday,
      rec.dayType,
      rec.summaryStatus,
      rec.inTime || '-',
      rec.outTime || '-',
      rec.lateMinutes > 0 ? rec.lateMinutes : '',
      rec.raw,
    ];
    let fill: ExcelJS.Fill | null = null;
    if (rec.dayType === '休息') fill = REST_FILL;
    else if (rec.dayType === '休息打卡') fill = REST_PUNCH_FILL;
    else if (rec.summaryStatus.includes('缺卡')) fill = MISSING_FILL;
    else if (rec.summaryStatus.includes('迟到') || rec.summaryStatus.includes('早退')) fill = LATE_FILL;
    else if (rec.summaryStatus === '正常') fill = OK_FILL;

    vals.forEach((v, cIdx) => {
      const cell = r.getCell(cIdx + 1);
      cell.value = v;
      cell.font = { name: FONT_NAME, size: 9, color: { argb: 'FF24292F' } };
      cell.border = THIN_BORDER;
      cell.alignment = { horizontal: cIdx === 7 ? 'left' : 'center', vertical: 'middle' };
      if (fill && (cIdx === 2 || cIdx === 3)) cell.fill = fill;
    });
    r.height = 20;
  });

  ws.views = [{ state: 'frozen', xSplit: 0, ySplit: 7 }];
  autoFitColumns(ws);
  fs.mkdirSync(path.dirname(path.resolve(outputPath)), { recursive: true });
  await wb.xlsx.writeFile(outputPath);
  return outputPath;
}

export async function exportAllIndividuals(
  data: AttendanceWorkbookData,
  employees: EmployeeAttendance[],
  outputDir: string,
  groupByShift: boolean,
): Promise<string[]> {
  fs.mkdirSync(outputDir, { recursive: true });
  const exported: string[] = [];
  const usedNames = new Map<string, number>();

  for (const emp of employees) {
    const subDir = groupByShift ? path.join(outputDir, emp.shift) : outputDir;
    fs.mkdirSync(subDir, { recursive: true });

    const baseName = sanitizeFilename(emp.name);
    const key = path.join(subDir, baseName).toLowerCase();
    const cnt = (usedNames.get(key) ?? 0) + 1;
    usedNames.set(key, cnt);
    const suffix = cnt > 1 ? `_${cnt}` : '';
    const outPath = path.join(subDir, `${baseName}${suffix}_${data.monthLabel}_考勤.xlsx`);

    await exportIndividualWorkbook(data, emp, outPath);
    exported.push(outPath);
  }

  return exported;
}
