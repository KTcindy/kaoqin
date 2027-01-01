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

export interface PayrollRuleConfig {
  fullAttendanceBonus: number;
  nightShiftAllowance: number;
  latePenalty1To10: number;
  latePenalty11To30: number;
  latePenaltyOver30: number;
  missingPunchPenalty: number;
  missingPunchFreeQuota: number;
  fullAttendanceMaxLateCount: number;
  fullAttendanceMaxLateMinutes: number;
  autoAbsentPenalty: boolean;
  absentPenaltyMultiplier: number;
  excludeNewOrLeftFullAttendance: boolean;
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

  leaveDays: number;
  leaveDeduction: number;
  lateCount: number;
  lateDeduction: number;
  missingDeduction: number;
  earlyLeaveDeduction: number;
  mealDeduction: number;
  otherDeduction: number;

  missingCount: number;
  lateTotalMinutes: number;
  absentDays: number;
  fullAttendanceNote: string;
  bankCard: string;
  matchedTemplate: boolean;
}

export function calcGrossPay(r: PayrollRow): number {
  return Number(
    (
      r.baseSalary +
      r.fullAttendance +
      r.socialAllowance +
      r.housingAllowance +
      r.mealAllowance +
      r.nightAllowance +
      r.probationPerformance +
      r.positionAllowance +
      r.performanceSalary +
      r.commission
    ).toFixed(2),
  );
}

export function calcTotalDeduction(r: PayrollRow): number {
  return Number(
    (
      r.leaveDeduction +
      r.lateDeduction +
      r.missingDeduction +
      r.earlyLeaveDeduction +
      r.mealDeduction +
      r.otherDeduction
    ).toFixed(2),
  );
}

export function calcNetPay(r: PayrollRow): number {
  return Number((calcGrossPay(r) - calcTotalDeduction(r)).toFixed(2));
}
