import React from 'react';
import { Wallet, Layers, Calculator, FileSpreadsheet, ShieldCheck } from 'lucide-react';
import type { EmployeeAttendance } from '../types/attendance';

interface PayrollPlaceholderProps {
  employees: EmployeeAttendance[];
  monthLabel: string;
}

export const PayrollPlaceholder: React.FC<PayrollPlaceholderProps> = ({ employees, monthLabel }) => {
  const dayCount = employees.filter((e) => e.shift === '白班').length;
  const nightCount = employees.filter((e) => e.shift === '夜班').length;
  const totalLate = employees.reduce((s, e) => s + e.lateCount, 0);
  const totalMissing = employees.reduce((s, e) => s + e.totalMissingPunches, 0);

  return (
    <div className="space-y-4 overflow-auto flex-1">
      <div className="bg-gradient-to-r from-slate-900 to-slate-800 text-white rounded-2xl p-6 flex items-center justify-between">
        <div>
          <div className="inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-full bg-amber-400/20 text-amber-200 text-xs font-medium border border-amber-300/30 mb-2">
            <Layers className="w-3 h-3" />
            已预留扩展架构
          </div>
          <h2 className="text-xl font-bold">薪资结算中心（{monthLabel || '待导入数据'}）</h2>
          <p className="text-sm text-slate-300 mt-1">
            当前考勤数据模型已包含白/夜班标识、应出勤/实际出勤、迟到分钟、缺卡次数与旷工天数，后续可直接接入薪资公式引擎生成工资条。
          </p>
        </div>
        <div className="hidden md:flex w-14 h-14 rounded-2xl bg-white/10 items-center justify-center">
          <Wallet className="w-7 h-7 text-amber-300" />
        </div>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
        <div className="bg-white border border-slate-200 rounded-xl p-5 shadow-sm">
          <div className="w-9 h-9 rounded-lg bg-sky-100 text-sky-700 flex items-center justify-center mb-3">
            <Calculator className="w-4 h-4" />
          </div>
          <h3 className="font-semibold text-slate-800">1. 已就绪的考勤输入</h3>
          <ul className="mt-2 space-y-1.5 text-xs text-slate-600">
            <li>• 白班员工：{dayCount} 人 / 夜班员工：{nightCount} 人</li>
            <li>• 累计迟到：{totalLate} 次</li>
            <li>• 累计缺卡：{totalMissing} 次</li>
            <li>• 每日打卡原始记录与班次来源完整保留</li>
          </ul>
        </div>

        <div className="bg-white border border-slate-200 rounded-xl p-5 shadow-sm">
          <div className="w-9 h-9 rounded-lg bg-violet-100 text-violet-700 flex items-center justify-center mb-3">
            <ShieldCheck className="w-4 h-4" />
          </div>
          <h3 className="font-semibold text-slate-800">2. 待接入的计薪规则</h3>
          <ul className="mt-2 space-y-1.5 text-xs text-slate-600">
            <li>• 白班 / 夜班底薪与岗位薪资档案</li>
            <li>• 夜班津贴（按天或按班次阶梯计算）</li>
            <li>• 迟到 / 严重迟到 / 缺卡扣款标准</li>
            <li>• 休息日出勤 / 加班折算规则与全勤奖</li>
          </ul>
        </div>

        <div className="bg-white border border-slate-200 rounded-xl p-5 shadow-sm">
          <div className="w-9 h-9 rounded-lg bg-emerald-100 text-emerald-700 flex items-center justify-center mb-3">
            <FileSpreadsheet className="w-4 h-4" />
          </div>
          <h3 className="font-semibold text-slate-800">3. 规划中的输出能力</h3>
          <ul className="mt-2 space-y-1.5 text-xs text-slate-600">
            <li>• 月度薪资结算总表（财务核对版）</li>
            <li>• 员工个人电子工资条批量导出</li>
            <li>• 薪资历史版本存档与差异对比</li>
            <li>• 本地 SQLite 数据库持久化</li>
          </ul>
        </div>
      </div>
    </div>
  );
};
