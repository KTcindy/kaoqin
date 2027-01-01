import ExcelJS from 'exceljs';
import path from 'path';
import fs from 'fs';
import type {
  AttendanceWorkbookData,
  DailyRecord,
  DateColumn,
  DayType,
  EmployeeAttendance,
  LeaveEntry,
  ShiftType,
} from '../types';

const DATE_HEADER_RE = /(\d{4}-\d{2}-\d{2})(?:\s+(\S+))?/;
const PUNCH_RE = /^([^\(]+)\(([^)]*)\)$/;
const LATE_MIN_RE = /迟到\s*(\d+)\s*分钟/;
const TIME_HM_RE = /^(\d{1,2}):(\d{2})$/;

function extractCellValue(raw: ExcelJS.CellValue): unknown {
  if (raw === null || raw === undefined) return null;
  if (typeof raw === 'object') {
    if ('result' in raw && raw.result !== undefined) return raw.result;
    if ('richText' in raw && Array.isArray(raw.richText)) {
      return raw.richText.map((item) => item.text).join('');
    }
    if ('text' in raw && raw.text !== undefined) return raw.text;
    if (raw instanceof Date) return raw.toISOString().slice(0, 10);
  }
  return raw;
}

function toFloat(val: unknown): number {
  if (val === null || val === undefined || val === '' || val === '-') return 0;
  const n = Number(val);
  return Number.isFinite(n) ? n : 0;
}

function toInt(val: unknown): number {
  return Math.round(toFloat(val));
}

function toStr(val: unknown): string {
  if (val === null || val === undefined) return '';
  const s = String(val).trim();
  return s === '-' ? '' : s;
}

function classifyHourAsShift(timeStr: string): ShiftType | '' {
  const m = TIME_HM_RE.exec(timeStr.trim());
  if (!m) return '';
  const hour = parseInt(m[1], 10);
  // 夜班常见上班打卡为 20:00 ~ 04:59（如本表中 22:xx、23:xx、00:xx）
  if (hour >= 20 || hour < 5) return '夜班';
  return '白班';
}

function parseSinglePart(part: string): [string, string] {
  const trimmed = part.trim();
  if (!trimmed) return ['', ''];
  const m = PUNCH_RE.exec(trimmed);
  if (m) return [m[1].trim(), m[2].trim()];
  return [trimmed, ''];
}

function parseDailyCell(date: string, weekday: string, rawVal: unknown): DailyRecord {
  const raw = rawVal === null || rawVal === undefined ? '' : String(rawVal).trim();
  if (!raw || raw === '-') {
    return {
      date,
      weekday,
      raw,
      dayType: '未知',
      inStatus: '',
      inTime: '',
      outStatus: '',
      outTime: '',
      lateMinutes: 0,
      isMissingIn: false,
      isMissingOut: false,
      isAbnormal: false,
      summaryStatus: '-',
      punchShift: '',
    };
  }

  // 休息打卡(07:56,19:09)
  if (raw.startsWith('休息打卡(') && raw.endsWith(')')) {
    const inner = raw.slice('休息打卡('.length, -1);
    const parts = inner.split(',', 2);
    const inT = parts[0] && parts[0].trim() !== '-' ? parts[0].trim() : '';
    const outT = parts[1] && parts[1].trim() !== '-' ? parts[1].trim() : '';
    return {
      date,
      weekday,
      raw,
      dayType: '休息打卡',
      inStatus: inT ? '休息打卡' : '',
      inTime: inT,
      outStatus: outT ? '休息打卡' : '',
      outTime: outT,
      lateMinutes: 0,
      isMissingIn: false,
      isMissingOut: false,
      isAbnormal: false,
      summaryStatus: '休息打卡',
      punchShift: '',
    };
  }

  // 休息(-,-)
  if (raw.startsWith('休息(')) {
    return {
      date,
      weekday,
      raw,
      dayType: '休息',
      inStatus: '休息',
      inTime: '',
      outStatus: '休息',
      outTime: '',
      lateMinutes: 0,
      isMissingIn: false,
      isMissingOut: false,
      isAbnormal: false,
      summaryStatus: '休息',
      punchShift: '',
    };
  }

  // 工作日：状态(HH:MM),状态(HH:MM)
  const commaIdx = raw.indexOf(',');
  const inRaw = commaIdx >= 0 ? raw.slice(0, commaIdx) : raw;
  const outRaw = commaIdx >= 0 ? raw.slice(commaIdx + 1) : '';

  const [inStatus, inTimeRaw] = parseSinglePart(inRaw);
  const [outStatus, outTimeRaw] = parseSinglePart(outRaw);
  const inTime = inTimeRaw === '-' ? '' : inTimeRaw;
  const outTime = outTimeRaw === '-' ? '' : outTimeRaw;

  let lateMinutes = 0;
  for (const st of [inStatus, outStatus]) {
    const lm = LATE_MIN_RE.exec(st);
    if (lm) lateMinutes += parseInt(lm[1], 10);
  }

  const isMissingIn = inStatus.includes('缺卡');
  const isMissingOut = outStatus.includes('缺卡');
  const isUnpunched = inStatus === '尚未打卡' && outStatus === '尚未打卡';

  let dayType: DayType = '工作日';
  let summaryStatus = '正常';
  let isAbnormal = false;

  if (isUnpunched) {
    dayType = '未打卡';
    summaryStatus = '尚未打卡';
  } else {
    const statuses: string[] = [];
    if (isMissingIn && isMissingOut) {
      statuses.push('全天缺卡');
    } else {
      if (inStatus.includes('迟到')) statuses.push(inStatus);
      else if (isMissingIn) statuses.push('上班缺卡');

      if (outStatus.includes('早退')) statuses.push(outStatus);
      else if (isMissingOut) statuses.push('下班缺卡');
      else if (outStatus.includes('迟到')) statuses.push(outStatus);
    }
    if (statuses.length > 0) {
      summaryStatus = statuses.join('、');
      isAbnormal = true;
    }
  }

  let punchShift: ShiftType | '' = '';
  if (dayType === '工作日' && inTime && (inStatus.includes('正常') || inStatus.includes('迟到'))) {
    punchShift = classifyHourAsShift(inTime);
  }

  return {
    date,
    weekday,
    raw,
    dayType,
    inStatus,
    inTime,
    outStatus,
    outTime,
    lateMinutes,
    isMissingIn,
    isMissingOut,
    isAbnormal,
    summaryStatus,
    punchShift,
  };
}

export async function loadAttendanceExcel(filePath: string): Promise<AttendanceWorkbookData> {
  if (!fs.existsSync(filePath)) {
    throw new Error(`找不到文件：${filePath}`);
  }

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(filePath);
  const ws = workbook.worksheets[0];
  if (!ws) {
    throw new Error('Excel 文件中没有任何工作表');
  }

  const colMap = new Map<string, number>();
  const dateCols: Array<{ col: number; date: string; weekday: string }> = [];

  const maxCol = ws.columnCount;
  for (let c = 1; c <= maxCol; c++) {
    const h1 = toStr(extractCellValue(ws.getCell(1, c).value));
    const h2 = toStr(extractCellValue(ws.getCell(2, c).value));

    const mDate = DATE_HEADER_RE.exec(h2);
    if (mDate) {
      dateCols.push({ col: c, date: mDate[1], weekday: mDate[2] || '' });
      continue;
    }

    if (h2 && !colMap.has(h2)) colMap.set(h2, c);
    else if (h1 && !colMap.has(h1)) colMap.set(h1, c);
  }

  if (!colMap.has('姓名')) {
    throw new Error('表头中未找到「姓名」列，请确认这是飞书导出的月度考勤汇总表。');
  }

  const getVal = (row: number, ...keys: string[]): unknown => {
    for (const k of keys) {
      const idx = colMap.get(k);
      if (idx !== undefined) return extractCellValue(ws.getCell(row, idx).value);
    }
    return null;
  };

  const dates: DateColumn[] = dateCols.map((d) => ({ date: d.date, weekday: d.weekday }));
  const fileName = path.basename(filePath);
  const monthLabel = dates.length > 0 ? dates[0].date.slice(0, 7) : path.parse(fileName).name;

  const employees: EmployeeAttendance[] = [];
  const shiftPending = new Set<number>();
  const groupSet = new Set<string>();

  for (let r = 3; r <= ws.rowCount; r++) {
    const name = toStr(getVal(r, '姓名'));
    if (!name) continue;

    const attendanceGroup = toStr(getVal(r, '考勤组')) || '未分组';
    groupSet.add(attendanceGroup);

    const dailyRecords: DailyRecord[] = [];
    let nightPunchDays = 0;
    let dayPunchDays = 0;
    let lateTotalMinutes = 0;
    let dailyNormalDays = 0;
    let dailyRestDays = 0;
    let dailyRestPunchDays = 0;
    let dailyMissingDays = 0;

    for (const dc of dateCols) {
      const rec = parseDailyCell(dc.date, dc.weekday, extractCellValue(ws.getCell(r, dc.col).value));
      dailyRecords.push(rec);
      lateTotalMinutes += rec.lateMinutes;

      if (rec.punchShift === '夜班') nightPunchDays++;
      else if (rec.punchShift === '白班') dayPunchDays++;

      if (rec.dayType === '休息') dailyRestDays++;
      else if (rec.dayType === '休息打卡') dailyRestPunchDays++;
      else if (rec.dayType === '工作日') {
        if (rec.summaryStatus === '正常') dailyNormalDays++;
        if (rec.isMissingIn || rec.isMissingOut) dailyMissingDays++;
      }
    }

    const hasNightRestPunch = dailyRecords.some(
      (rec) =>
        rec.dayType === '休息打卡' &&
        ((rec.inTime && classifyHourAsShift(rec.inTime) === '夜班') ||
          (rec.outTime && classifyHourAsShift(rec.outTime) === '夜班')),
    );

    let shift: ShiftType = '白班';
    let shiftSource = '待推断';
    let needsInfer = false;

    if (nightPunchDays > dayPunchDays && nightPunchDays > 0) {
      shift = '夜班';
      shiftSource = '打卡时间识别';
    } else if (dayPunchDays > nightPunchDays && dayPunchDays > 0) {
      shift = '白班';
      shiftSource = '打卡时间识别';
    } else if (attendanceGroup.includes('夜')) {
      shift = '夜班';
      shiftSource = '考勤组识别';
    } else if (attendanceGroup.includes('白')) {
      shift = '白班';
      shiftSource = '考勤组识别';
    } else if (hasNightRestPunch) {
      shift = '夜班';
      shiftSource = '休息打卡识别';
    } else {
      needsInfer = true;
    }

    const missingInCount = toInt(getVal(r, '上班缺卡次数'));
    const missingOutCount = toInt(getVal(r, '下班缺卡次数'));

    const emp: EmployeeAttendance = {
      rowIndex: r,
      name,
      employeeId: toStr(getVal(r, '工号')),
      department: toStr(getVal(r, '部门')),
      position: toStr(getVal(r, '职务')),
      employeeType: toStr(getVal(r, '人员类型')),
      employeeStatus: toStr(getVal(r, '员工状态')),
      hireDate: toStr(getVal(r, '入职日期')),
      leaveDate: toStr(getVal(r, '离职日期')),
      attendanceGroup,
      shift,
      shiftSource,
      requiredDays: toFloat(getVal(r, '应出勤天数')),
      requiredHours: toFloat(getVal(r, '应出勤时长(小时)')),
      workdayPresentDays: toFloat(getVal(r, '工作日出勤天数')),
      restdayPresentDays: toFloat(getVal(r, '休息日出勤天数')),
      restOrUnscheduledDays: toFloat(getVal(r, '休息或未排班天数')),
      actualHours: toFloat(getVal(r, '实际出勤时长(小时)')),
      inShiftHours: toFloat(getVal(r, '班内工作时长(小时)')),
      businessTripHours: toFloat(getVal(r, '出差时长')),
      outHours: toFloat(getVal(r, '外出时长')),
      fieldWorkCount: toInt(getVal(r, '外勤次数')),
      cardRepairCount: toInt(getVal(r, '补卡次数')),
      lateCount: toInt(getVal(r, '迟到次数')),
      lateHours: toFloat(getVal(r, '迟到时长(小时)')),
      severeLateCount: toInt(getVal(r, '严重迟到次数')),
      severeLateHours: toFloat(getVal(r, '严重迟到时长(小时)')),
      earlyLeaveCount: toInt(getVal(r, '早退次数')),
      earlyLeaveHours: toFloat(getVal(r, '早退时长(小时)')),
      absenceHours: toFloat(getVal(r, '缺勤时长(小时)')),
      missingInCount,
      missingOutCount,
      totalMissingPunches: missingInCount + missingOutCount,
      absentDays: toFloat(getVal(r, '旷工天数')),
      overtimeTotalHours: toFloat(getVal(r, '加班总时长(小时)')),
      overtimeWorkdayHours: toFloat(getVal(r, '工作日加班(小时)')),
      overtimeRestdayHours: toFloat(getVal(r, '休息日加班(小时)')),
      overtimeHolidayHours: toFloat(getVal(r, '节假日加班(小时)')),
      lateTotalMinutes,
      dailyNormalDays,
      dailyRestDays,
      dailyRestPunchDays,
      dailyMissingDays,
      nightPunchDays,
      dayPunchDays,
      leaveDays: 0,
      leaveDateText: '',
      leaveReason: '',
      dailyRecords,
    };

    if (needsInfer) {
      shiftPending.add(employees.length);
    }
    employees.push(emp);
  }

  // 对无打卡记录且考勤组未标注白/夜的员工，按同组多数班次推断
  const groupCounts = new Map<string, { day: number; night: number }>();
  employees.forEach((emp, idx) => {
    if (shiftPending.has(idx)) return;
    const entry = groupCounts.get(emp.attendanceGroup) ?? { day: 0, night: 0 };
    if (emp.shift === '夜班') entry.night++;
    else entry.day++;
    groupCounts.set(emp.attendanceGroup, entry);
  });

  for (const idx of shiftPending) {
    const emp = employees[idx];
    const counts = groupCounts.get(emp.attendanceGroup);
    if (counts && counts.night > counts.day) {
      emp.shift = '夜班';
      emp.shiftSource = '同组推断';
    } else if (counts && counts.day > 0) {
      emp.shift = '白班';
      emp.shiftSource = '同组推断';
    } else {
      emp.shift = '白班';
      emp.shiftSource = '默认白班';
    }
  }

  // 解析 Sheet2 请假名单，并结合缺卡记录自动统计请假日期与天数（参照图二格式）
  const leaveSheet =
    workbook.worksheets.slice(1).find((s) => s.name.includes('请假')) ??
    (workbook.worksheets.length >= 2 ? workbook.worksheets[1] : undefined);

  const leaveEntries = leaveSheet
    ? parseLeaveSheet(leaveSheet, employees)
    : [];

  return {
    sourcePath: filePath,
    fileName,
    sheetName: ws.name,
    leaveSheetName: leaveSheet?.name,
    monthLabel,
    dates,
    employees,
    leaveEntries,
    groups: Array.from(groupSet).sort(),
  };
}

/** 将 YYYY-MM-DD 日期列表格式化为图二风格：如 "12.1、12.14-12.15、12.25号" */
function formatLeaveDates(isoDates: string[]): string {
  if (isoDates.length === 0) return '';
  const parsed = isoDates
    .map((d) => {
      const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(d);
      if (!m) return null;
      return { month: parseInt(m[2], 10), day: parseInt(m[3], 10) };
    })
    .filter((x): x is { month: number; day: number } => x !== null);

  if (parsed.length === 0) return '';

  const parts: string[] = [];
  let start = parsed[0];
  let prev = parsed[0];

  for (let i = 1; i < parsed.length; i++) {
    const cur = parsed[i];
    if (cur.month === prev.month && cur.day === prev.day + 1) {
      prev = cur;
    } else {
      parts.push(
        start.day === prev.day
          ? `${start.month}.${start.day}`
          : `${start.month}.${start.day}-${prev.month}.${prev.day}`,
      );
      start = cur;
      prev = cur;
    }
  }
  parts.push(
    start.day === prev.day
      ? `${start.month}.${start.day}`
      : `${start.month}.${start.day}-${prev.month}.${prev.day}`,
  );

  return `${parts.join('、')}号`;
}

function formatDaysNum(days: number): string {
  if (days === 0) return '0天';
  return `${Number.isInteger(days) ? days : Number(days.toFixed(1))}天`;
}

/** 从 Sheet2（请假名单）解析分组与姓名，并与 Sheet1 缺卡日期匹配统计 */
function parseLeaveSheet(
  ws: ExcelJS.Worksheet,
  employees: EmployeeAttendance[],
): LeaveEntry[] {
  const empByName = new Map<string, EmployeeAttendance>();
  for (const emp of employees) {
    empByName.set(emp.name.trim(), emp);
  }

  const entries: LeaveEntry[] = [];
  let currentSection = ws.name || '请假登记';
  let nameCol = 1;
  let reasonCol = 7;
  let otherCol = 9;
  const seenInSection = new Set<string>();

  for (let r = 1; r <= ws.rowCount; r++) {
    const row = ws.getRow(r);
    const aText = toStr(extractCellValue(row.getCell(1).value));
    if (!aText) continue;

    // 跳过合并单元格的重复行：如果 A 列单元格不是合并区域的主单元格，跳过
    const cellA = row.getCell(1);
    if (cellA.isMerged && cellA.master && Number(cellA.master.row) !== r) {
      continue;
    }

    // 分组标题行（如：12月夜班请假登记 / 12月白班请假登记 / 12月团长请假登记）
    if (aText.includes('请假登记') || aText.includes('请假名单')) {
      currentSection = aText;
      seenInSection.clear();
      continue;
    }

    // 表头行：动态定位「姓名 / 请假原因 / 其他」列号
    if (aText === '姓名') {
      for (let c = 1; c <= ws.columnCount; c++) {
        const hdr = toStr(extractCellValue(row.getCell(c).value));
        if (hdr === '姓名') nameCol = c;
        else if (hdr.includes('原因')) reasonCol = c;
        else if (hdr === '其他' || hdr === '备注') otherCol = c;
      }
      continue;
    }

    const name = toStr(extractCellValue(row.getCell(nameCol).value));
    if (!name || name === '姓名' || name === '合计') continue;

    const dedupeKey = `${currentSection}::${name}`;
    if (seenInSection.has(dedupeKey)) continue;
    seenInSection.add(dedupeKey);

    const reason = toStr(extractCellValue(row.getCell(reasonCol).value));
    const other = toStr(extractCellValue(row.getCell(otherCol).value));
    const emp = empByName.get(name);

    let fullMissingDays = 0;
    let halfMissingCount = 0;
    const missingDates: string[] = [];

    if (emp) {
      for (const rec of emp.dailyRecords) {
        if (rec.isMissingIn && rec.isMissingOut) {
          fullMissingDays += 1;
          missingDates.push(rec.date);
        } else if (rec.isMissingIn || rec.isMissingOut) {
          halfMissingCount += 1;
          missingDates.push(rec.date);
        }
      }
    }

    const leaveDays = Number((fullMissingDays + halfMissingCount * 0.5).toFixed(1));
    const dateText = formatLeaveDates(missingDates);
    const leaveDaysText = formatDaysNum(leaveDays);

    if (emp) {
      emp.leaveDays = leaveDays;
      emp.leaveDateText = dateText;
      emp.leaveReason = reason;
    }

    entries.push({
      section: currentSection,
      name,
      matchedName: emp ? emp.name : '',
      reason,
      other,
      dateText,
      leaveDays,
      leaveDaysText,
      fullMissingDays,
      halfMissingCount,
      shift: emp ? emp.shift : '',
      matched: Boolean(emp),
    });
  }

  return entries;
}
