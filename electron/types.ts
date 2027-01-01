export type ShiftType = '白班' | '夜班';

export type DayType = '工作日' | '休息' | '休息打卡' | '未打卡' | '未知';

export interface DailyRecord {
  date: string;
  weekday: string;
  raw: string;
  dayType: DayType;
  inStatus: string;
  inTime: string;
  outStatus: string;
  outTime: string;
  lateMinutes: number;
  isMissingIn: boolean;
  isMissingOut: boolean;
  isAbnormal: boolean;
  summaryStatus: string;
  punchShift: ShiftType | '';
}

export interface EmployeeAttendance {
  rowIndex: number;
  name: string;
  employeeId: string;
  department: string;
  position: string;
  employeeType: string;
  employeeStatus: string;
  hireDate: string;
  leaveDate: string;
  attendanceGroup: string;
  shift: ShiftType;
  shiftSource: string;

  requiredDays: number;
  requiredHours: number;
  workdayPresentDays: number;
  restdayPresentDays: number;
  restOrUnscheduledDays: number;
  actualHours: number;
  inShiftHours: number;
  businessTripHours: number;
  outHours: number;
  fieldWorkCount: number;
  cardRepairCount: number;

  lateCount: number;
  lateHours: number;
  severeLateCount: number;
  severeLateHours: number;
  earlyLeaveCount: number;
  earlyLeaveHours: number;
  absenceHours: number;
  missingInCount: number;
  missingOutCount: number;
  totalMissingPunches: number;
  absentDays: number;

  overtimeTotalHours: number;
  overtimeWorkdayHours: number;
  overtimeRestdayHours: number;
  overtimeHolidayHours: number;

  lateTotalMinutes: number;
  dailyNormalDays: number;
  dailyRestDays: number;
  dailyRestPunchDays: number;
  dailyMissingDays: number;
  nightPunchDays: number;
  dayPunchDays: number;

  // 从 Sheet2 请假名单 + 缺卡自动统计
  leaveDays: number;
  leaveDateText: string;
  leaveReason: string;

  dailyRecords: DailyRecord[];
}

export interface LeaveEntry {
  section: string;
  name: string;
  matchedName: string;
  reason: string;
  other: string;
  dateText: string;
  leaveDays: number;
  leaveDaysText: string;
  fullMissingDays: number;
  halfMissingCount: number;
  shift: ShiftType | '';
  matched: boolean;
}

export interface DateColumn {
  date: string;
  weekday: string;
}

export interface AttendanceWorkbookData {
  sourcePath: string;
  fileName: string;
  sheetName: string;
  leaveSheetName?: string;
  monthLabel: string;
  dates: DateColumn[];
  employees: EmployeeAttendance[];
  leaveEntries: LeaveEntry[];
  groups: string[];
}

/** 薪资结算规则配置（默认值依据《考勤制度》图片与工资模板） */
export interface PayrollRuleConfig {
  fullAttendanceBonus: number;       // 满勤奖默认金额（模板 300）
  nightShiftAllowance: number;       // 夜班补贴默认金额（模板 500）
  latePenalty1To10: number;          // 迟到 1-10 分钟罚款（20 元/次）
  latePenalty11To30: number;         // 迟到 11-30 分钟罚款（30 元/次）
  latePenaltyOver30: number;         // 迟到 30 分钟以上罚款（50 元/次）
  missingPunchPenalty: number;       // 漏打卡/缺卡罚款（10 元/次）
  missingPunchFreeQuota: number;     // 每月免费漏打卡次数（默认 3 次，超出部分才扣钱）
  fullAttendanceMaxLateCount: number;// 累计迟到达到此次数取消全勤（3 次）
  fullAttendanceMaxLateMinutes: number; // 累计迟到超过此分钟数取消全勤（60 分钟）
  autoAbsentPenalty: boolean;        // 是否自动计算旷工扣款与罚款（默认关闭避免飞书未补卡误扣）
  absentPenaltyMultiplier: number;   // 旷工罚款倍数（当天工资 + 2倍基础工资）
  excludeNewOrLeftFullAttendance: boolean; // 新入职或当月离职取消全勤
}

export const DEFAULT_PAYROLL_RULES: PayrollRuleConfig = {
  fullAttendanceBonus: 300,
  nightShiftAllowance: 500,
  latePenalty1To10: 20,
  latePenalty11To30: 30,
  latePenaltyOver30: 50,
  missingPunchPenalty: 10,
  missingPunchFreeQuota: 3,
  fullAttendanceMaxLateCount: 3,
  fullAttendanceMaxLateMinutes: 60,
  autoAbsentPenalty: true,
  absentPenaltyMultiplier: 2,
  excludeNewOrLeftFullAttendance: true,
};

/** 工资模板导入的员工基础档案（按姓名匹配） */
export interface SalaryTemplateRow {
  name: string;
  position: string;
  phone: string;
  baseSalary: number;
  socialAllowance: number;
  housingAllowance: number;
  mealAllowance: number;
  nightAllowance: number;
  probationPerformance: number;
  positionAllowance: number;
  performanceSalary: number;
  commission: number;
  mealDeduction: number;
  otherDeduction: number;
  bankCard: string;
}

/** 单名员工的薪资结算行（与 7月份工资结算-游戏.xlsx 一一对应） */
export interface PayrollRow {
  rowIndex: number;
  indexNo: number;
  name: string;
  attendanceGroup: string;
  shift: ShiftType;
  position: string;
  phone: string;
  requiredDays: number;
  actualDays: number;

  // 应发工资 (G-P)
  baseSalary: number;
  fullAttendance: number;
  socialAllowance: number;
  housingAllowance: number;
  mealAllowance: number;
  nightAllowance: number;
  probationPerformance: number;
  positionAllowance: number;
  performanceSalary: number;
  commission: number;

  // 应扣工资 (R-Y)
  leaveDays: number;
  leaveDeduction: number;
  lateCount: number;
  lateDeduction: number;
  missingDeduction: number;
  earlyLeaveDeduction: number;
  mealDeduction: number;
  otherDeduction: number;

  // 汇总与参考字段
  missingCount: number;
  lateTotalMinutes: number;
  absentDays: number;
  fullAttendanceNote: string;
  bankCard: string;
  matchedTemplate: boolean;
}
