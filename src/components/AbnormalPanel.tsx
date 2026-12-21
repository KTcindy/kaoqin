import React, { useMemo, useState } from 'react';
import { Sun, Moon } from 'lucide-react';
import type { EmployeeAttendance } from '../types/attendance';

interface AbnormalPanelProps {
  employees: EmployeeAttendance[];
  onSelectEmployee: (emp: EmployeeAttendance) => void;
}

export const AbnormalPanel: React.FC<AbnormalPanelProps> = ({ employees, onSelectEmployee }) => {
  const [kindFilter, setKindFilter] = useState<'all' | 'late' | 'missing'>('all');

  const items = useMemo(() => {
    const list: Array<{
      emp: EmployeeAttendance;
      date: string;
      weekday: string;
      summaryStatus: string;
      inTime: string;
      outTime: string;
      lateMinutes: number;
      raw: string;
    }> = [];

    for (const emp of employees) {
      for (const rec of emp.dailyRecords) {
        if (!rec.isAbnormal) continue;
        const isLate = rec.summaryStatus.includes('迟到') || rec.summaryStatus.includes('早退');
        const isMissing = rec.summaryStatus.includes('缺卡');
        if (kindFilter === 'late' && !isLate) continue;
        if (kindFilter === 'missing' && !isMissing) continue;
        list.push({
          emp,
          date: rec.date,
          weekday: rec.weekday,
          summaryStatus: rec.summaryStatus,
          inTime: rec.inTime || '-',
          outTime: rec.outTime || '-',
          lateMinutes: rec.lateMinutes,
          raw: rec.raw,
        });
      }
    }
    return list;
  }, [employees, kindFilter]);

  return (
    <div className="flex flex-col gap-3 flex-1 min-h-0">
      <div className="flex items-center justify-between">
        <div className="inline-flex bg-slate-200/70 p-1 rounded-lg gap-1">
          {[
            { id: 'all' as const, label: '全部异常' },
            { id: 'late' as const, label: '仅迟到 / 早退' },
            { id: 'missing' as const, label: '仅缺卡' },
          ].map((tab) => (
            <button
              key={tab.id}
              onClick={() => setKindFilter(tab.id)}
              className={`px-3 py-1 rounded-md text-xs font-medium transition-colors ${
                kindFilter === tab.id
                  ? 'bg-white text-slate-900 shadow-sm'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              {tab.label}
            </button>
          ))}
        </div>
        <div className="text-xs text-slate-500">共 {items.length} 条异常记录</div>
      </div>

      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden shadow-sm flex-1 min-h-0 flex flex-col">
        <div className="overflow-auto flex-1">
          <table className="w-full text-sm border-collapse">
            <thead className="bg-slate-100 sticky top-0 z-10 border-b border-slate-200">
              <tr>
                <th className="px-3 py-2.5 text-left text-xs font-semibold text-slate-600">姓名</th>
                <th className="px-3 py-2.5 text-left text-xs font-semibold text-slate-600">考勤组</th>
                <th className="px-3 py-2.5 text-center text-xs font-semibold text-slate-600">班次</th>
                <th className="px-3 py-2.5 text-center text-xs font-semibold text-slate-600">日期</th>
                <th className="px-3 py-2.5 text-center text-xs font-semibold text-slate-600">星期</th>
                <th className="px-3 py-2.5 text-left text-xs font-semibold text-slate-600">异常说明</th>
                <th className="px-3 py-2.5 text-center text-xs font-semibold text-slate-600">上班打卡</th>
                <th className="px-3 py-2.5 text-center text-xs font-semibold text-slate-600">下班打卡</th>
                <th className="px-3 py-2.5 text-center text-xs font-semibold text-slate-600">迟到(分)</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {items.map((item, i) => (
                <tr
                  key={`${item.emp.rowIndex}-${item.date}-${i}`}
                  onClick={() => onSelectEmployee(item.emp)}
                  className="hover:bg-slate-50 cursor-pointer"
                >
                  <td className="px-3 py-2 font-medium text-slate-800 whitespace-nowrap">{item.emp.name}</td>
                  <td className="px-3 py-2 text-xs text-slate-500 whitespace-nowrap">{item.emp.attendanceGroup}</td>
                  <td className="px-3 py-2 text-center whitespace-nowrap">
                    {item.emp.shift === '夜班' ? (
                      <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-xs bg-violet-100 text-violet-700">
                        <Moon className="w-3 h-3" />夜班
                      </span>
                    ) : (
                      <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-xs bg-sky-100 text-sky-700">
                        <Sun className="w-3 h-3" />白班
                      </span>
                    )}
                  </td>
                  <td className="px-3 py-2 text-center text-xs tabular-nums text-slate-600">{item.date}</td>
                  <td className="px-3 py-2 text-center text-xs text-slate-500">{item.weekday}</td>
                  <td className="px-3 py-2 text-xs">
                    <span
                      className={`px-2 py-0.5 rounded font-medium ${
                        item.summaryStatus.includes('缺卡')
                          ? 'bg-rose-100 text-rose-700'
                          : 'bg-amber-100 text-amber-800'
                      }`}
                    >
                      {item.summaryStatus}
                    </span>
                  </td>
                  <td className="px-3 py-2 text-center text-xs tabular-nums text-slate-600">{item.inTime}</td>
                  <td className="px-3 py-2 text-center text-xs tabular-nums text-slate-600">{item.outTime}</td>
                  <td className="px-3 py-2 text-center text-xs tabular-nums text-amber-700 font-medium">
                    {item.lateMinutes > 0 ? item.lateMinutes : ''}
                  </td>
                </tr>
              ))}
              {items.length === 0 && (
                <tr>
                  <td colSpan={9} className="py-12 text-center text-slate-400">
                    当前筛选下暂无异常记录
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
};
