import React, { useMemo, useState } from 'react';
import { ArrowUpDown, Sun, Moon, Eye } from 'lucide-react';
import type { EmployeeAttendance } from '../types/attendance';

type SortKey =
  | 'name'
  | 'attendanceGroup'
  | 'shift'
  | 'requiredDays'
  | 'workdayPresentDays'
  | 'restdayPresentDays'
  | 'actualHours'
  | 'lateCount'
  | 'lateTotalMinutes'
  | 'totalMissingPunches'
  | 'absentDays'
  | 'cardRepairCount';

interface AttendanceTableProps {
  employees: EmployeeAttendance[];
  onSelectEmployee: (emp: EmployeeAttendance) => void;
}

const COLUMNS: Array<{ key: SortKey; label: string; align?: 'left' | 'center' }> = [
  { key: 'name', label: '姓名', align: 'left' },
  { key: 'attendanceGroup', label: '考勤组', align: 'left' },
  { key: 'shift', label: '班次' },
  { key: 'requiredDays', label: '应出勤' },
  { key: 'workdayPresentDays', label: '工作日出勤' },
  { key: 'restdayPresentDays', label: '休息日出勤' },
  { key: 'actualHours', label: '实际工时(h)' },
  { key: 'lateCount', label: '迟到次数' },
  { key: 'lateTotalMinutes', label: '迟到(分)' },
  { key: 'totalMissingPunches', label: '总缺卡' },
  { key: 'absentDays', label: '旷工天数' },
  { key: 'cardRepairCount', label: '补卡次数' },
];

export const AttendanceTable: React.FC<AttendanceTableProps> = ({
  employees,
  onSelectEmployee,
}) => {
  const [sortKey, setSortKey] = useState<SortKey | null>(null);
  const [sortDesc, setSortDesc] = useState(false);

  const sorted = useMemo(() => {
    if (!sortKey) return employees;
    return [...employees].sort((a, b) => {
      const av = a[sortKey];
      const bv = b[sortKey];
      let cmp = 0;
      if (typeof av === 'number' && typeof bv === 'number') cmp = av - bv;
      else cmp = String(av).localeCompare(String(bv), 'zh-CN');
      return sortDesc ? -cmp : cmp;
    });
  }, [employees, sortKey, sortDesc]);

  const handleSort = (key: SortKey) => {
    if (sortKey === key) setSortDesc((prev) => !prev);
    else {
      setSortKey(key);
      setSortDesc(false);
    }
  };

  if (employees.length === 0) {
    return (
      <div className="bg-white border border-slate-200 rounded-xl p-12 text-center text-slate-400">
        没有符合当前筛选条件的考勤记录
      </div>
    );
  }

  return (
    <div className="bg-white border border-slate-200 rounded-xl overflow-hidden shadow-sm flex flex-col flex-1 min-h-0">
      <div className="overflow-auto flex-1">
        <table className="w-full text-sm border-collapse">
          <thead className="bg-slate-100/90 sticky top-0 z-10 border-b border-slate-200">
            <tr>
              {COLUMNS.map((col) => (
                <th
                  key={col.key}
                  onClick={() => handleSort(col.key)}
                  className={`px-3 py-2.5 text-xs font-semibold text-slate-600 cursor-pointer hover:bg-slate-200/70 whitespace-nowrap select-none ${
                    col.align === 'left' ? 'text-left' : 'text-center'
                  }`}
                >
                  <span className="inline-flex items-center gap-1">
                    {col.label}
                    <ArrowUpDown
                      className={`w-3 h-3 ${
                        sortKey === col.key ? 'text-blue-600' : 'text-slate-400'
                      }`}
                    />
                  </span>
                </th>
              ))}
              <th className="px-3 py-2.5 text-xs font-semibold text-slate-600 text-center whitespace-nowrap">
                操作
              </th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100">
            {sorted.map((emp) => (
              <tr
                key={emp.rowIndex}
                onDoubleClick={() => onSelectEmployee(emp)}
                className={`transition-colors cursor-pointer ${
                  emp.shift === '夜班'
                    ? 'hover:bg-violet-50/70 bg-violet-50/20'
                    : 'hover:bg-sky-50/70 bg-white'
                }`}
              >
                <td className="px-3 py-2 font-medium text-slate-800 whitespace-nowrap">
                  <div>{emp.name}</div>
                  {emp.position && (
                    <div className="text-[11px] text-slate-400 font-normal">{emp.position}</div>
                  )}
                </td>
                <td className="px-3 py-2 text-slate-600 whitespace-nowrap">
                  <div className="text-xs">{emp.attendanceGroup}</div>
                  <div className="text-[11px] text-slate-400">{emp.shiftSource}</div>
                </td>
                <td className="px-3 py-2 text-center whitespace-nowrap">
                  {emp.shift === '夜班' ? (
                    <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-xs font-medium bg-violet-100 text-violet-700">
                      <Moon className="w-3 h-3" />
                      夜班
                    </span>
                  ) : (
                    <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-xs font-medium bg-sky-100 text-sky-700">
                      <Sun className="w-3 h-3" />
                      白班
                    </span>
                  )}
                </td>
                <td className="px-3 py-2 text-center tabular-nums text-slate-600">{emp.requiredDays}</td>
                <td className="px-3 py-2 text-center tabular-nums text-slate-700 font-medium">
                  {emp.workdayPresentDays}
                </td>
                <td className="px-3 py-2 text-center tabular-nums text-slate-600">
                  {emp.restdayPresentDays}
                </td>
                <td className="px-3 py-2 text-center tabular-nums text-slate-700">
                  {emp.actualHours}
                </td>
                <td className="px-3 py-2 text-center tabular-nums">
                  {emp.lateCount > 0 ? (
                    <span className="px-2 py-0.5 rounded bg-amber-100 text-amber-800 text-xs font-semibold">
                      {emp.lateCount}
                    </span>
                  ) : (
                    <span className="text-slate-300">0</span>
                  )}
                </td>
                <td className="px-3 py-2 text-center tabular-nums text-slate-600">
                  {emp.lateTotalMinutes > 0 ? (
                    <span className="text-amber-700 font-medium">{emp.lateTotalMinutes}</span>
                  ) : (
                    <span className="text-slate-300">0</span>
                  )}
                </td>
                <td className="px-3 py-2 text-center tabular-nums">
                  {emp.totalMissingPunches > 0 ? (
                    <span className="px-2 py-0.5 rounded bg-rose-100 text-rose-700 text-xs font-semibold">
                      {emp.totalMissingPunches}
                    </span>
                  ) : (
                    <span className="text-slate-300">0</span>
                  )}
                </td>
                <td className="px-3 py-2 text-center tabular-nums">
                  {emp.absentDays > 0 ? (
                    <span className="text-red-600 font-semibold">{emp.absentDays}</span>
                  ) : (
                    <span className="text-slate-300">0</span>
                  )}
                </td>
                <td className="px-3 py-2 text-center tabular-nums text-slate-600">
                  {emp.cardRepairCount}
                </td>
                <td className="px-3 py-2 text-center whitespace-nowrap">
                  <button
                    onClick={() => onSelectEmployee(emp)}
                    className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-xs font-medium text-blue-700 bg-blue-50 hover:bg-blue-100 transition-colors"
                  >
                    <Eye className="w-3.5 h-3.5" />
                    明细
                  </button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
};
