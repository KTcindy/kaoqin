import React, { useCallback, useEffect, useMemo, useState } from 'react';
import {
  FileSpreadsheet,
  FolderOpen,
  Download,
  Users,
  AlertTriangle,
  CalendarOff,
  Wallet,
  Search,
  RefreshCw,
  FolderOutput,
  CheckCircle2,
  XCircle,
} from 'lucide-react';
import { StatCards } from './components/StatCards';
import { AttendanceTable } from './components/AttendanceTable';
import { AbnormalPanel } from './components/AbnormalPanel';
import { LeavePanel } from './components/LeavePanel';
import { EmployeeDetailModal } from './components/EmployeeDetailModal';
import { PayrollPanel } from './components/PayrollPanel';
import type { AttendanceWorkbookData, EmployeeAttendance, PayrollRow } from './types/attendance';

type ActiveTab = 'overview' | 'abnormal' | 'leave' | 'payroll';

const EMPTY_EMPLOYEES: EmployeeAttendance[] = [];

interface ToastState {
  type: 'success' | 'error';
  message: string;
  openTarget?: string;
}

export default function App() {
  const [activeTab, setActiveTab] = useState<ActiveTab>('overview');
  const [data, setData] = useState<AttendanceWorkbookData | null>(null);
  const [loading, setLoading] = useState(false);
  const [exporting, setExporting] = useState(false);

  const [shiftFilter, setShiftFilter] = useState<'全部' | '白班' | '夜班'>('全部');
  const [groupFilter, setGroupFilter] = useState<string>('全部');
  const [keyword, setKeyword] = useState('');
  const [groupByShift, setGroupByShift] = useState(true);

  const [selectedEmp, setSelectedEmp] = useState<EmployeeAttendance | null>(null);
  const [toast, setToast] = useState<ToastState | null>(null);
  const [externalPayroll, setExternalPayroll] = useState<{
    fileName: string;
    monthLabel: string;
    rows: PayrollRow[];
    seq: number;
  } | null>(null);

  const showToast = useCallback((next: ToastState) => {
    setToast(next);
  }, []);

  useEffect(() => {
    if (!toast) return;
    const timer = window.setTimeout(() => setToast(null), 6000);
    return () => window.clearTimeout(timer);
  }, [toast]);

  const loadFile = useCallback(
    async (filePath: string) => {
      setLoading(true);
      try {
        const result = await window.api.loadFile(filePath);
        setData(result);
        setGroupFilter('全部');
        setShiftFilter('全部');
      } catch (err) {
        const msg = err instanceof Error ? err.message : '读取考勤表失败';
        // 如果用户在顶部「导入飞书考勤表」误选了工资结算表，自动切到「薪资结算」并按工资表导入
        try {
          const payrollRes = await window.api.loadEditedPayroll(filePath);
          if (payrollRes && payrollRes.rows.length > 0) {
            setExternalPayroll({
              fileName: payrollRes.fileName,
              monthLabel: payrollRes.monthLabel,
              rows: payrollRes.rows,
              seq: Date.now(),
            });
            setActiveTab('payroll');
            showToast({
              type: 'success',
              message: `识别为工资结算表「${payrollRes.fileName}」，已自动切换并导入 ${payrollRes.rows.length} 人`,
            });
            return;
          }
        } catch {
          // 不是工资表，继续显示原错误
        }
        showToast({
          type: 'error',
          message: msg,
        });
      } finally {
        setLoading(false);
      }
    },
    [showToast],
  );

  useEffect(() => {
    (async () => {
      try {
        const defaultFile = await window.api.getDefaultFile();
        if (defaultFile) await loadFile(defaultFile);
      } catch {
        // 忽略启动自动加载错误
      }
    })();
  }, [loadFile]);

  const filteredEmployees = useMemo(() => {
    if (!data) return [];
    const q = keyword.trim().toLowerCase();
    return data.employees.filter((e) => {
      if (shiftFilter !== '全部' && e.shift !== shiftFilter) return false;
      if (groupFilter !== '全部' && e.attendanceGroup !== groupFilter) return false;
      if (
        q &&
        !e.name.toLowerCase().includes(q) &&
        !e.department.toLowerCase().includes(q) &&
        !e.attendanceGroup.toLowerCase().includes(q)
      ) {
        return false;
      }
      return true;
    });
  }, [data, shiftFilter, groupFilter, keyword]);

  const handleOpenFile = async () => {
    const filePath = await window.api.openFileDialog();
    if (filePath) await loadFile(filePath);
  };

  const handleExportSummary = async () => {
    if (!data || filteredEmployees.length === 0) return;
    setExporting(true);
    try {
      const res = await window.api.exportSummary({
        employeeRowIndexes: filteredEmployees.map((e) => e.rowIndex),
        shiftTag: shiftFilter,
      });
      if (res) {
        showToast({
          type: 'success',
          message: `已导出 ${res.count} 人汇总表（含白/夜班分表、异常与每日明细）`,
          openTarget: res.path,
        });
      }
    } catch (err) {
      showToast({
        type: 'error',
        message: err instanceof Error ? err.message : '导出汇总表失败',
      });
    } finally {
      setExporting(false);
    }
  };

  const handleExportAllIndividuals = async () => {
    if (!data || filteredEmployees.length === 0) return;
    setExporting(true);
    try {
      const res = await window.api.exportAllIndividuals({
        employeeRowIndexes: filteredEmployees.map((e) => e.rowIndex),
        groupByShift,
      });
      if (res) {
        showToast({
          type: 'success',
          message: `已批量导出 ${res.count} 份个人考勤表`,
          openTarget: res.dir,
        });
      }
    } catch (err) {
      showToast({
        type: 'error',
        message: err instanceof Error ? err.message : '批量导出失败',
      });
    } finally {
      setExporting(false);
    }
  };

  const handleExportSingle = async (emp: EmployeeAttendance) => {
    try {
      const res = await window.api.exportIndividual({ rowIndex: emp.rowIndex });
      if (res) {
        showToast({
          type: 'success',
          message: `已导出 ${emp.name} 个人考勤表`,
          openTarget: res.path,
        });
      }
    } catch (err) {
      showToast({
        type: 'error',
        message: err instanceof Error ? err.message : '导出个人考勤表失败',
      });
    }
  };

  const abnormalCount = useMemo(() => {
    let cnt = 0;
    for (const e of filteredEmployees) {
      for (const rec of e.dailyRecords) {
        if (rec.isAbnormal) cnt++;
      }
    }
    return cnt;
  }, [filteredEmployees]);

  const navItems: Array<{ id: ActiveTab; label: string; icon: React.ElementType; badge?: string | number }> = [
    { id: 'overview', label: '考勤汇总', icon: Users, badge: filteredEmployees.length || undefined },
    { id: 'abnormal', label: '异常明细', icon: AlertTriangle, badge: abnormalCount || undefined },
    { id: 'leave', label: '请假名单', icon: CalendarOff, badge: data?.leaveEntries?.length || undefined },
    { id: 'payroll', label: '薪资结算', icon: Wallet, badge: data ? data.employees.length : undefined },
  ];

  return (
    <div className="h-screen w-screen flex bg-slate-100 overflow-hidden">
      {/* 左侧导航栏 */}
      <aside className="w-56 bg-slate-900 text-slate-200 flex flex-col shrink-0">
        <div className="px-5 py-5 border-b border-slate-800">
          <div className="flex items-center gap-2.5">
            <div className="w-8 h-8 rounded-lg bg-blue-600 flex items-center justify-center">
              <FileSpreadsheet className="w-4 h-4 text-white" />
            </div>
            <div>
              <div className="text-sm font-bold text-white leading-tight">飞书考勤工作台</div>
              <div className="text-[11px] text-slate-400">考勤 · 算薪桌面端</div>
            </div>
          </div>
        </div>

        <nav className="p-3 space-y-1 flex-1">
          {navItems.map((item) => {
            const Icon = item.icon;
            const active = activeTab === item.id;
            return (
              <button
                key={item.id}
                onClick={() => setActiveTab(item.id)}
                className={`w-full flex items-center justify-between px-3 py-2.5 rounded-lg text-sm font-medium transition-colors ${
                  active
                    ? 'bg-blue-600 text-white shadow-sm'
                    : 'text-slate-300 hover:bg-slate-800 hover:text-white'
                }`}
              >
                <span className="flex items-center gap-2.5">
                  <Icon className="w-4 h-4" />
                  {item.label}
                </span>
                {item.badge !== undefined && (
                  <span
                    className={`text-[11px] px-1.5 py-0.5 rounded-full ${
                      active
                        ? 'bg-white/20 text-white'
                        : item.id === 'payroll'
                          ? 'bg-amber-500/20 text-amber-300'
                          : 'bg-slate-800 text-slate-300'
                    }`}
                  >
                    {item.badge}
                  </span>
                )}
              </button>
            );
          })}
        </nav>

        <div className="p-4 border-t border-slate-800 text-[11px] text-slate-400 space-y-1">
          <div className="font-medium text-slate-300">Electron + React + TS</div>
          <div>白班 / 夜班自动识别引擎 v1.0</div>
        </div>
      </aside>

      {/* 主内容区 */}
      <main className="flex-1 flex flex-col min-w-0 overflow-hidden">
        {/* 顶部工具栏 */}
        <header className="bg-white border-b border-slate-200 px-5 py-3 flex items-center justify-between gap-4 shrink-0">
          <div className="flex items-center gap-3 min-w-0">
            <button
              onClick={handleOpenFile}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-slate-900 text-white text-xs font-medium hover:bg-slate-800 transition-colors shrink-0"
            >
              <FolderOpen className="w-3.5 h-3.5" />
              导入飞书考勤表
            </button>
            {data && (
              <button
                onClick={() => loadFile(data.sourcePath)}
                title="重新加载当前文件"
                className="p-1.5 rounded-lg border border-slate-200 text-slate-600 hover:bg-slate-50 transition-colors shrink-0"
              >
                <RefreshCw className={`w-3.5 h-3.5 ${loading ? 'animate-spin' : ''}`} />
              </button>
            )}
            <div className="min-w-0">
              <div className="text-xs font-semibold text-slate-700 truncate">
                {data ? `${data.fileName}（${data.monthLabel} · 共 ${data.dates.length} 天）` : '未导入考勤文件'}
              </div>
              <div className="text-[11px] text-slate-400 truncate">
                {data ? data.sourcePath : '请点击左侧按钮选择飞书月度考勤汇总 .xlsx 文件'}
              </div>
            </div>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            <label className="inline-flex items-center gap-1.5 text-xs text-slate-600 mr-1 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={groupByShift}
                onChange={(e) => setGroupByShift(e.target.checked)}
                className="rounded border-slate-300 text-blue-600 focus:ring-blue-500"
              />
              按白/夜班分目录
            </label>
            <button
              onClick={handleExportAllIndividuals}
              disabled={!data || filteredEmployees.length === 0 || exporting}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-300 bg-white text-slate-700 text-xs font-medium hover:bg-slate-50 disabled:opacity-40 disabled:cursor-not-allowed transition-colors"
            >
              <FolderOutput className="w-3.5 h-3.5" />
              导出每人独立表
            </button>
            <button
              onClick={handleExportSummary}
              disabled={!data || filteredEmployees.length === 0 || exporting}
              className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-lg bg-blue-600 text-white text-xs font-medium hover:bg-blue-700 disabled:opacity-40 disabled:cursor-not-allowed transition-colors shadow-sm"
            >
              <Download className="w-3.5 h-3.5" />
              导出汇总 Excel
            </button>
          </div>
        </header>

        {/* 内容体 */}
        <div className="flex-1 p-4 flex flex-col gap-3.5 overflow-hidden">
          {activeTab === 'payroll' ? (
            <PayrollPanel
              employees={data?.employees ?? EMPTY_EMPLOYEES}
              monthLabel={data?.monthLabel ?? ''}
              externalPayroll={externalPayroll}
              onNotify={(type, message, openTarget) =>
                showToast({ type, message, openTarget })
              }
            />
          ) : data ? (
            <>
              <StatCards employees={filteredEmployees} />

              {/* 筛选栏 */}
              <div className="bg-white border border-slate-200 rounded-xl px-4 py-2.5 flex flex-wrap items-center gap-3 shadow-sm shrink-0">
                <div className="flex items-center gap-1.5">
                  <span className="text-xs text-slate-500">班次</span>
                  <div className="inline-flex bg-slate-100 p-0.5 rounded-lg">
                    {(['全部', '白班', '夜班'] as const).map((opt) => (
                      <button
                        key={opt}
                        onClick={() => setShiftFilter(opt)}
                        className={`px-3 py-1 rounded-md text-xs font-medium transition-colors ${
                          shiftFilter === opt
                            ? 'bg-white text-slate-900 shadow-sm'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        {opt}
                      </button>
                    ))}
                  </div>
                </div>

                <div className="flex items-center gap-1.5">
                  <span className="text-xs text-slate-500">考勤组</span>
                  <select
                    value={groupFilter}
                    onChange={(e) => setGroupFilter(e.target.value)}
                    className="text-xs border border-slate-200 rounded-lg px-2.5 py-1.5 bg-white text-slate-700 focus:outline-none focus:ring-2 focus:ring-blue-500/30"
                  >
                    <option value="全部">全部考勤组</option>
                    {data.groups.map((g) => (
                      <option key={g} value={g}>
                        {g}
                      </option>
                    ))}
                  </select>
                </div>

                <div className="relative flex-1 min-w-[200px] max-w-xs">
                  <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                  <input
                    type="text"
                    value={keyword}
                    onChange={(e) => setKeyword(e.target.value)}
                    placeholder="搜索姓名、部门或考勤组..."
                    className="w-full text-xs pl-8 pr-3 py-1.5 border border-slate-200 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-500/30"
                  />
                </div>

                <div className="ml-auto text-xs text-slate-400">
                  双击任意员工可查看 1~{data.dates.length} 日打卡详情
                </div>
              </div>

              {activeTab === 'overview' && (
                <AttendanceTable
                  employees={filteredEmployees}
                  onSelectEmployee={setSelectedEmp}
                />
              )}

              {activeTab === 'abnormal' && (
                <AbnormalPanel
                  employees={filteredEmployees}
                  onSelectEmployee={setSelectedEmp}
                />
              )}

              {activeTab === 'leave' && (
                <LeavePanel
                  leaveSheetName={data.leaveSheetName}
                  leaveEntries={data.leaveEntries ?? []}
                  employees={data.employees}
                  onSelectEmployee={setSelectedEmp}
                />
              )}
            </>
          ) : (
            <div className="flex-1 flex flex-col items-center justify-center bg-white border border-dashed border-slate-300 rounded-2xl text-center p-10">
              <div className="w-16 h-16 rounded-2xl bg-blue-50 text-blue-600 flex items-center justify-center mb-4">
                <FileSpreadsheet className="w-8 h-8" />
              </div>
              <h2 className="text-lg font-bold text-slate-800">
                {loading ? '正在解析飞书考勤表...' : '导入飞书月度考勤汇总 Excel'}
              </h2>
              <p className="text-sm text-slate-500 mt-1 max-w-md">
                系统将自动解析所有员工的每日打卡记录，智能识别白班与夜班（含跨零点打卡），并支持一键导出汇总表与每人独立考勤表。
              </p>
              <button
                onClick={handleOpenFile}
                className="mt-5 inline-flex items-center gap-2 px-5 py-2.5 rounded-xl bg-blue-600 text-white text-sm font-medium hover:bg-blue-700 transition-colors shadow-sm"
              >
                <FolderOpen className="w-4 h-4" />
                选择 Excel 文件
              </button>
            </div>
          )}
        </div>
      </main>

      {/* 员工每日详情弹窗 */}
      {selectedEmp && data && (
        <EmployeeDetailModal
          employee={selectedEmp}
          monthLabel={data.monthLabel}
          onClose={() => setSelectedEmp(null)}
          onExportIndividual={handleExportSingle}
        />
      )}

      {/* Toast 提示 */}
      {toast && (
        <div
          className={`fixed bottom-5 right-5 z-50 flex items-center gap-3 px-4 py-3 rounded-xl shadow-lg border text-xs font-medium max-w-md ${
            toast.type === 'success'
              ? 'bg-emerald-50 border-emerald-200 text-emerald-800'
              : 'bg-rose-50 border-rose-200 text-rose-800'
          }`}
        >
          {toast.type === 'success' ? (
            <CheckCircle2 className="w-4 h-4 shrink-0 text-emerald-600" />
          ) : (
            <XCircle className="w-4 h-4 shrink-0 text-rose-600" />
          )}
          <span className="flex-1">{toast.message}</span>
          {toast.openTarget && (
            <button
              onClick={() => window.api.openPath(toast.openTarget!)}
              className="px-2 py-1 rounded bg-emerald-600 text-white hover:bg-emerald-700 shrink-0"
            >
              打开
            </button>
          )}
        </div>
      )}
    </div>
  );
}
