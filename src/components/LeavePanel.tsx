import React, { useMemo } from 'react';
import { CalendarOff, AlertCircle, CheckCircle2, Eye } from 'lucide-react';
import type { EmployeeAttendance, LeaveEntry } from '../types/attendance';

interface LeavePanelProps {
  leaveSheetName?: string;
  leaveEntries: LeaveEntry[];
  employees: EmployeeAttendance[];
  onSelectEmployee: (emp: EmployeeAttendance) => void;
}

export const LeavePanel: React.FC<LeavePanelProps> = ({
  leaveSheetName,
  leaveEntries,
  employees,
  onSelectEmployee,
}) => {
  const sections = useMemo(() => {
    const map = new Map<string, LeaveEntry[]>();
    for (const entry of leaveEntries) {
      const list = map.get(entry.section) ?? [];
      list.push(entry);
      map.set(entry.section, list);
    }
    return Array.from(map.entries());
  }, [leaveEntries]);

  const empByName = useMemo(() => {
    const m = new Map<string, EmployeeAttendance>();
    employees.forEach((e) => m.set(e.name, e));
    return m;
  }, [employees]);

  const totalLeaveDays = useMemo(
    () => Number(leaveEntries.reduce((s, e) => s + e.leaveDays, 0).toFixed(1)),
    [leaveEntries],
  );
  const unmatchedCount = leaveEntries.filter((e) => !e.matched).length;

  if (leaveEntries.length === 0) {
    return (
      <div className="bg-white border border-slate-200 rounded-xl p-12 text-center text-slate-400 flex flex-col items-center justify-center flex-1">
        <CalendarOff className="w-10 h-10 mb-3 text-slate-300" />
        <div className="text-sm font-medium text-slate-600">当前考勤表未检测到请假名单（Sheet 2）</div>
        <div className="text-xs text-slate-400 mt-1">
          请确保飞书考勤 Excel 的第 2 个工作表包含请假名单（如「12月请假名单」），系统会自动匹配缺卡并统计请假天数。
        </div>
      </div>
    );
  }

  return (
    <div className="flex flex-col gap-3 flex-1 min-h-0">
      <div className="bg-white border border-slate-200 rounded-xl px-4 py-2.5 flex flex-wrap items-center justify-between gap-3 shadow-sm shrink-0">
        <div className="flex flex-wrap items-center gap-4 text-xs">
          <span className="font-semibold text-slate-800">
            来源工作表：{leaveSheetName || 'Sheet 2'}
          </span>
          <span className="text-slate-600">
            名单人数：<strong className="text-slate-900">{leaveEntries.length}</strong> 人
          </span>
          <span className="text-slate-600">
            合计请假：<strong className="text-rose-700">{totalLeaveDays}</strong> 天
          </span>
          <span className="text-slate-400">
            统计规则：Sheet2 在册人员，仅全天都未打卡（全天缺卡）计 1 天请假
          </span>
        </div>
        {unmatchedCount > 0 && (
          <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-full bg-amber-100 text-amber-800 text-xs font-medium">
            <AlertCircle className="w-3.5 h-3.5" />
            {unmatchedCount} 人在考勤表中未找到（请核对姓名写法）
          </span>
        )}
      </div>

      <div className="overflow-auto flex-1 space-y-4">
        {sections.map(([sectionTitle, list]) => (
          <div
            key={sectionTitle}
            className="bg-white border border-slate-200 rounded-xl overflow-hidden shadow-sm"
          >
            <div className="bg-slate-100 border-b border-slate-200 px-4 py-2.5 text-center font-bold text-slate-800 text-sm">
              {sectionTitle}
            </div>
            <table className="w-full text-sm border-collapse">
              <thead className="bg-slate-50 border-b border-slate-200 text-xs text-slate-600">
                <tr>
                  <th className="px-3 py-2 text-center font-semibold w-28">姓名</th>
                  <th className="px-3 py-2 text-left font-semibold">日期</th>
                  <th className="px-3 py-2 text-center font-semibold w-24">请假天数</th>
                  <th className="px-3 py-2 text-center font-semibold w-24">请假原因</th>
                  <th className="px-3 py-2 text-center font-semibold w-32">其他</th>
                  <th className="px-3 py-2 text-center font-semibold w-32">全天缺卡 / 单边缺卡</th>
                  <th className="px-3 py-2 text-center font-semibold w-28">匹配状态</th>
                  <th className="px-3 py-2 text-center font-semibold w-20">操作</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {list.map((entry) => {
                  const emp = entry.matchedName ? empByName.get(entry.matchedName) : undefined;
                  return (
                    <tr
                      key={`${sectionTitle}-${entry.name}`}
                      className={!entry.matched ? 'bg-amber-50/60' : 'hover:bg-slate-50'}
                    >
                      <td className="px-3 py-2 text-center font-medium text-slate-800 whitespace-nowrap">
                        {entry.name}
                      </td>
                      <td className="px-3 py-2 text-left text-xs text-slate-700">
                        {entry.dateText || '-'}
                      </td>
                      <td className="px-3 py-2 text-center tabular-nums">
                        <span
                          className={`px-2 py-0.5 rounded font-semibold text-xs ${
                            entry.leaveDays > 0
                              ? 'bg-rose-100 text-rose-700'
                              : 'bg-slate-100 text-slate-500'
                          }`}
                        >
                          {entry.leaveDaysText}
                        </span>
                      </td>
                      <td className="px-3 py-2 text-center text-xs text-slate-700">
                        {entry.reason || '-'}
                      </td>
                      <td className="px-3 py-2 text-center text-xs text-slate-500">
                        {entry.other || ''}
                      </td>
                      <td className="px-3 py-2 text-center text-xs tabular-nums text-slate-600">
                        {entry.matched
                          ? `${entry.fullMissingDays}天 / ${entry.halfMissingCount}次`
                          : '-'}
                      </td>
                      <td className="px-3 py-2 text-center text-xs whitespace-nowrap">
                        {entry.matched ? (
                          <span className="inline-flex items-center gap-1 text-emerald-700">
                            <CheckCircle2 className="w-3.5 h-3.5" />
                            已匹配
                          </span>
                        ) : (
                          <span className="inline-flex items-center gap-1 text-amber-700 font-medium">
                            <AlertCircle className="w-3.5 h-3.5" />
                            未找到
                          </span>
                        )}
                      </td>
                      <td className="px-3 py-2 text-center">
                        {emp && (
                          <button
                            onClick={() => onSelectEmployee(emp)}
                            className="inline-flex items-center gap-1 px-2 py-1 rounded text-xs font-medium text-blue-700 bg-blue-50 hover:bg-blue-100"
                          >
                            <Eye className="w-3 h-3" />
                            明细
                          </button>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        ))}
      </div>
    </div>
  );
};
