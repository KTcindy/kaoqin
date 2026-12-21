import React from 'react';
import { X, Download, Sun, Moon } from 'lucide-react';
import type { EmployeeAttendance } from '../types/attendance';

interface EmployeeDetailModalProps {
  employee: EmployeeAttendance;
  monthLabel: string;
  onClose: () => void;
  onExportIndividual: (emp: EmployeeAttendance) => void;
}

export const EmployeeDetailModal: React.FC<EmployeeDetailModalProps> = ({
  employee,
  monthLabel,
  onClose,
  onExportIndividual,
}) => {
  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 backdrop-blur-[1px] p-6">
      <div className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-full max-w-4xl max-h-[88vh] flex flex-col overflow-hidden">
        <div className="bg-slate-900 text-white px-6 py-4 flex items-center justify-between">
          <div>
            <div className="flex items-center gap-2.5">
              <h2 className="text-lg font-bold">{employee.name}</h2>
              <span
                className={`inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-xs font-medium ${
                  employee.shift === '夜班'
                    ? 'bg-violet-500/30 text-violet-200 border border-violet-400/40'
                    : 'bg-sky-500/30 text-sky-200 border border-sky-400/40'
                }`}
              >
                {employee.shift === '夜班' ? <Moon className="w-3 h-3" /> : <Sun className="w-3 h-3" />}
                {employee.shift}
              </span>
              <span className="text-xs text-slate-300">
                {monthLabel} · {employee.attendanceGroup} · {employee.shiftSource}
              </span>
            </div>
            <div className="text-xs text-slate-300 mt-1.5 flex flex-wrap gap-x-4 gap-y-1">
              <span>应出勤 {employee.requiredDays} 天</span>
              <span>工作日出勤 {employee.workdayPresentDays} 天</span>
              <span>休息日出勤 {employee.restdayPresentDays} 天</span>
              <span>实际工时 {employee.actualHours}h</span>
              <span>迟到 {employee.lateCount} 次（{employee.lateTotalMinutes} 分）</span>
              <span>缺卡 {employee.totalMissingPunches} 次</span>
              <span>旷工 {employee.absentDays} 天</span>
            </div>
          </div>
          <button
            onClick={onClose}
            className="p-1.5 rounded-lg text-slate-300 hover:text-white hover:bg-white/10 transition-colors"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <div className="overflow-auto flex-1 p-4 bg-slate-50">
          <div className="bg-white rounded-xl border border-slate-200 overflow-hidden">
            <table className="w-full text-xs border-collapse">
              <thead className="bg-slate-100 sticky top-0 border-b border-slate-200">
                <tr>
                  <th className="px-3 py-2 text-center font-semibold text-slate-600">日期</th>
                  <th className="px-3 py-2 text-center font-semibold text-slate-600">星期</th>
                  <th className="px-3 py-2 text-center font-semibold text-slate-600">类型</th>
                  <th className="px-3 py-2 text-center font-semibold text-slate-600">状态</th>
                  <th className="px-3 py-2 text-center font-semibold text-slate-600">上班打卡</th>
                  <th className="px-3 py-2 text-center font-semibold text-slate-600">下班打卡</th>
                  <th className="px-3 py-2 text-center font-semibold text-slate-600">迟到(分)</th>
                  <th className="px-3 py-2 text-left font-semibold text-slate-600">原始飞书记录</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {employee.dailyRecords.map((rec) => {
                  const rowCls =
                    rec.dayType === '休息'
                      ? 'bg-slate-50 text-slate-400'
                      : rec.dayType === '休息打卡'
                        ? 'bg-sky-50/50 text-sky-900'
                        : rec.summaryStatus.includes('缺卡')
                          ? 'bg-rose-50/70 text-rose-900'
                          : rec.summaryStatus.includes('迟到') || rec.summaryStatus.includes('早退')
                            ? 'bg-amber-50/70 text-amber-900'
                            : 'bg-white text-slate-700';

                  return (
                    <tr key={rec.date} className={rowCls}>
                      <td className="px-3 py-1.5 text-center tabular-nums whitespace-nowrap">{rec.date}</td>
                      <td className="px-3 py-1.5 text-center whitespace-nowrap">{rec.weekday}</td>
                      <td className="px-3 py-1.5 text-center whitespace-nowrap">{rec.dayType}</td>
                      <td className="px-3 py-1.5 text-center font-medium whitespace-nowrap">{rec.summaryStatus}</td>
                      <td className="px-3 py-1.5 text-center tabular-nums">{rec.inTime || '-'}</td>
                      <td className="px-3 py-1.5 text-center tabular-nums">{rec.outTime || '-'}</td>
                      <td className="px-3 py-1.5 text-center tabular-nums">
                        {rec.lateMinutes > 0 ? rec.lateMinutes : ''}
                      </td>
                      <td className="px-3 py-1.5 text-left text-slate-500 break-all">{rec.raw || '-'}</td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>

        <div className="px-6 py-3.5 bg-white border-t border-slate-200 flex items-center justify-between">
          <button
            onClick={() => onExportIndividual(employee)}
            className="inline-flex items-center gap-2 px-4 py-2 rounded-lg bg-slate-900 text-white text-xs font-medium hover:bg-slate-800 transition-colors"
          >
            <Download className="w-3.5 h-3.5" />
            导出该员工个人考勤表 (.xlsx)
          </button>
          <button
            onClick={onClose}
            className="px-4 py-2 rounded-lg border border-slate-300 text-slate-700 text-xs font-medium hover:bg-slate-50 transition-colors"
          >
            关闭
          </button>
        </div>
      </div>
    </div>
  );
};
