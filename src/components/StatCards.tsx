import React from 'react';
import { Users, Sun, Moon, Clock, AlertCircle, CalendarX2 } from 'lucide-react';
import type { EmployeeAttendance } from '../types/attendance';

interface StatCardsProps {
  employees: EmployeeAttendance[];
}

export const StatCards: React.FC<StatCardsProps> = ({ employees }) => {
  const total = employees.length;
  const dayCount = employees.filter((e) => e.shift === '白班').length;
  const nightCount = employees.filter((e) => e.shift === '夜班').length;
  const lateTotal = employees.reduce((s, e) => s + e.lateCount, 0);
  const missingTotal = employees.reduce((s, e) => s + e.totalMissingPunches, 0);
  const absentTotal = Number(employees.reduce((s, e) => s + e.absentDays, 0).toFixed(1));

  const cards = [
    { label: '当前人数', value: total, icon: Users, color: 'text-slate-800', bg: 'bg-white', iconBg: 'bg-slate-100 text-slate-600' },
    { label: '白班人数', value: dayCount, icon: Sun, color: 'text-sky-700', bg: 'bg-sky-50/60', iconBg: 'bg-sky-100 text-sky-600' },
    { label: '夜班人数', value: nightCount, icon: Moon, color: 'text-violet-700', bg: 'bg-violet-50/60', iconBg: 'bg-violet-100 text-violet-600' },
    { label: '迟到总人次', value: lateTotal, icon: Clock, color: 'text-amber-700', bg: 'bg-amber-50/60', iconBg: 'bg-amber-100 text-amber-600' },
    { label: '缺卡总次数', value: missingTotal, icon: AlertCircle, color: 'text-rose-700', bg: 'bg-rose-50/60', iconBg: 'bg-rose-100 text-rose-600' },
    { label: '旷工总天数', value: absentTotal, icon: CalendarX2, color: 'text-red-700', bg: 'bg-red-50/60', iconBg: 'bg-red-100 text-red-600' },
  ];

  return (
    <div className="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-6 gap-3">
      {cards.map((c) => {
        const Icon = c.icon;
        return (
          <div
            key={c.label}
            className={`${c.bg} border border-slate-200/80 rounded-xl px-4 py-3 flex items-center justify-between shadow-sm`}
          >
            <div>
              <div className="text-xs text-slate-500 font-medium">{c.label}</div>
              <div className={`text-2xl font-bold mt-1 tabular-nums ${c.color}`}>{c.value}</div>
            </div>
            <div className={`w-9 h-9 rounded-lg flex items-center justify-center ${c.iconBg}`}>
              <Icon className="w-4 h-4" />
            </div>
          </div>
        );
      })}
    </div>
  );
};
