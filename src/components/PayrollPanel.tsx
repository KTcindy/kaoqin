import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  Calculator,
  Download,
  FileSpreadsheet,
  SlidersHorizontal,
  CheckSquare,
  Square,
  Sun,
  Moon,
  Search,
  RefreshCw,
  Edit3,
  X,
  Trash2,
} from 'lucide-react';
import {
  DEFAULT_PAYROLL_RULES,
  calcGrossPay,
  calcNetPay,
  calcTotalDeduction,
  type EmployeeAttendance,
  type PayrollRow,
  type PayrollRuleConfig,
  type SalaryTemplateRow,
} from '../types/attendance';

interface PayrollPanelProps {
  employees: EmployeeAttendance[];
  monthLabel: string;
  externalPayroll?: { fileName: string; monthLabel: string; rows: PayrollRow[]; seq: number } | null;
  onNotify: (type: 'success' | 'error', message: string, openTarget?: string) => void;
}

type EditableNumericField =
  | 'baseSalary'
  | 'fullAttendance'
  | 'socialAllowance'
  | 'housingAllowance'
  | 'mealAllowance'
  | 'nightAllowance'
  | 'probationPerformance'
  | 'positionAllowance'
  | 'performanceSalary'
  | 'commission'
  | 'leaveDays'
  | 'leaveDeduction'
  | 'lateCount'
  | 'lateDeduction'
  | 'missingDeduction'
  | 'earlyLeaveDeduction'
  | 'mealDeduction'
  | 'otherDeduction';

type BatchField = EditableNumericField | 'position' | 'bankCard';

interface CellCoord {
  r: number; // filteredRows index
  c: number; // NUMERIC_COLUMNS index (0..17)
}

interface CellRange {
  start: CellCoord;
  end: CellCoord;
}

const FIELD_OPTIONS: Array<{ key: BatchField; label: string; isText?: boolean }> = [
  { key: 'baseSalary', label: '基本工资' },
  { key: 'fullAttendance', label: '满勤' },
  { key: 'socialAllowance', label: '社保补贴' },
  { key: 'housingAllowance', label: '住宿补贴' },
  { key: 'mealAllowance', label: '餐费补贴' },
  { key: 'nightAllowance', label: '夜班补贴' },
  { key: 'probationPerformance', label: '试用期绩效' },
  { key: 'positionAllowance', label: '岗位补贴' },
  { key: 'performanceSalary', label: '绩效工资' },
  { key: 'commission', label: '业绩提成' },
  { key: 'leaveDays', label: '请假天数' },
  { key: 'leaveDeduction', label: '请假扣款' },
  { key: 'lateCount', label: '迟到次数' },
  { key: 'lateDeduction', label: '迟到扣款' },
  { key: 'missingDeduction', label: '缺卡扣款' },
  { key: 'earlyLeaveDeduction', label: '早退扣款' },
  { key: 'mealDeduction', label: '餐费扣款' },
  { key: 'otherDeduction', label: '其他扣款' },
  { key: 'position', label: '岗位', isText: true },
  { key: 'bankCard', label: '银行卡号', isText: true },
];

const NUMERIC_COLUMNS: Array<{
  key: EditableNumericField;
  label: string;
  group: 'gross' | 'ded';
  widthClass: string;
}> = [
  { key: 'baseSalary', label: '基本工资', group: 'gross', widthClass: 'min-w-[78px] w-[78px]' },
  { key: 'fullAttendance', label: '满勤', group: 'gross', widthClass: 'min-w-[66px] w-[66px]' },
  { key: 'socialAllowance', label: '社保补贴', group: 'gross', widthClass: 'min-w-[76px] w-[76px]' },
  { key: 'housingAllowance', label: '住宿补贴', group: 'gross', widthClass: 'min-w-[76px] w-[76px]' },
  { key: 'mealAllowance', label: '餐费补贴', group: 'gross', widthClass: 'min-w-[76px] w-[76px]' },
  { key: 'nightAllowance', label: '夜班补贴', group: 'gross', widthClass: 'min-w-[76px] w-[76px]' },
  { key: 'probationPerformance', label: '试用期绩效', group: 'gross', widthClass: 'min-w-[84px] w-[84px]' },
  { key: 'positionAllowance', label: '岗位补贴', group: 'gross', widthClass: 'min-w-[76px] w-[76px]' },
  { key: 'performanceSalary', label: '绩效工资', group: 'gross', widthClass: 'min-w-[76px] w-[76px]' },
  { key: 'commission', label: '业绩提成', group: 'gross', widthClass: 'min-w-[78px] w-[78px]' },
  { key: 'leaveDays', label: '请假天', group: 'ded', widthClass: 'min-w-[64px] w-[64px]' },
  { key: 'leaveDeduction', label: '请假扣款', group: 'ded', widthClass: 'min-w-[76px] w-[76px]' },
  { key: 'lateCount', label: '迟到次', group: 'ded', widthClass: 'min-w-[64px] w-[64px]' },
  { key: 'lateDeduction', label: '迟到扣款', group: 'ded', widthClass: 'min-w-[76px] w-[76px]' },
  { key: 'missingDeduction', label: '缺卡扣款', group: 'ded', widthClass: 'min-w-[76px] w-[76px]' },
  { key: 'earlyLeaveDeduction', label: '早退扣款', group: 'ded', widthClass: 'min-w-[76px] w-[76px]' },
  { key: 'mealDeduction', label: '餐费扣款', group: 'ded', widthClass: 'min-w-[76px] w-[76px]' },
  { key: 'otherDeduction', label: '其他扣款', group: 'ded', widthClass: 'min-w-[78px] w-[78px]' },
];

function normalizeRange(range: CellRange): { r1: number; r2: number; c1: number; c2: number } {
  return {
    r1: Math.min(range.start.r, range.end.r),
    r2: Math.max(range.start.r, range.end.r),
    c1: Math.min(range.start.c, range.end.c),
    c2: Math.max(range.start.c, range.end.c),
  };
}

function computeRow(
  emp: EmployeeAttendance,
  indexNo: number,
  monthLabel: string,
  rules: PayrollRuleConfig,
  tpl?: SalaryTemplateRow,
): PayrollRow {
  let lateDeduction = 0;
  for (const rec of emp.dailyRecords) {
    if (rec.lateMinutes > 0) {
      if (rec.lateMinutes <= 10) lateDeduction += rules.latePenalty1To10;
      else if (rec.lateMinutes <= 30) lateDeduction += rules.latePenalty11To30;
      else lateDeduction += rules.latePenaltyOver30;
    }
  }

  // 扣除 Sheet2 请假天数（每日 2 次缺卡），避免把请假当成漏打卡重复扣款
  const leaveMissingPunches = Math.round((emp.leaveDays || 0) * 2);
  const missingCount = Math.max(0, emp.totalMissingPunches - leaveMissingPunches);
  const chargeableMissing = Math.max(0, missingCount - rules.missingPunchFreeQuota);
  const missingDeduction = chargeableMissing * rules.missingPunchPenalty;

  const reasons: string[] = [];
  if (emp.lateCount >= rules.fullAttendanceMaxLateCount) reasons.push(`迟到${emp.lateCount}次`);
  if (emp.lateTotalMinutes > rules.fullAttendanceMaxLateMinutes) reasons.push(`迟到${emp.lateTotalMinutes}分`);
  if (emp.absentDays > 0) reasons.push(`旷工${emp.absentDays}天`);
  if ((emp.leaveDays || 0) >= 0.5) reasons.push(`请假${emp.leaveDays}天`);
  if (rules.excludeNewOrLeftFullAttendance && monthLabel) {
    if (emp.hireDate && emp.hireDate.startsWith(monthLabel)) reasons.push('本月新入职');
    if (emp.leaveDate && emp.leaveDate.startsWith(monthLabel)) reasons.push('本月离职');
  }

  const fullAttendance = reasons.length === 0 ? rules.fullAttendanceBonus : 0;
  const fullAttendanceNote = reasons.length === 0 ? '满足全勤' : reasons.join('、');

  const baseSalary = tpl?.baseSalary ?? 0;
  let otherDeduction = tpl?.otherDeduction ?? 0;
  if (rules.autoAbsentPenalty && emp.absentDays > 0 && baseSalary > 0 && emp.requiredDays > 0) {
    const dailyBase = baseSalary / emp.requiredDays;
    otherDeduction += Number((dailyBase * emp.absentDays * (1 + rules.absentPenaltyMultiplier)).toFixed(2));
  }

  const nightAllowance = tpl
    ? tpl.nightAllowance
    : emp.shift === '夜班'
      ? rules.nightShiftAllowance
      : 0;

  return {
    rowIndex: emp.rowIndex,
    indexNo,
    name: emp.name,
    attendanceGroup: emp.attendanceGroup,
    shift: emp.shift,
    position: tpl?.position || emp.position || '',
    phone: tpl?.phone || '',
    requiredDays: emp.requiredDays,
    actualDays: emp.workdayPresentDays,
    baseSalary,
    fullAttendance,
    socialAllowance: tpl?.socialAllowance ?? 0,
    housingAllowance: tpl?.housingAllowance ?? 0,
    mealAllowance: tpl?.mealAllowance ?? 0,
    nightAllowance,
    probationPerformance: tpl?.probationPerformance ?? 0,
    positionAllowance: tpl?.positionAllowance ?? 0,
    performanceSalary: tpl?.performanceSalary ?? 0,
    commission: tpl?.commission ?? 0,
    leaveDays: emp.leaveDays || 0,
    leaveDeduction: 0,  lateCount: emp.lateCount,
    lateDeduction,
    missingDeduction,
    earlyLeaveDeduction: 0,
    mealDeduction: tpl?.mealDeduction ?? 0,
    otherDeduction,
    missingCount,
    lateTotalMinutes: emp.lateTotalMinutes,
    absentDays: emp.absentDays,
    fullAttendanceNote,
    bankCard: tpl?.bankCard ?? '',
    matchedTemplate: Boolean(tpl),
  };
}

export const PayrollPanel: React.FC<PayrollPanelProps> = ({
  employees,
  monthLabel,
  externalPayroll,
  onNotify,
}) => {
  const [rules, setRules] = useState<PayrollRuleConfig>(DEFAULT_PAYROLL_RULES);
  const [showRules, setShowRules] = useState(false);
  const [templateName, setTemplateName] = useState<string>('');
  const [templateMap, setTemplateMap] = useState<Map<string, SalaryTemplateRow>>(new Map());
  const [editedSourceName, setEditedSourceName] = useState<string>('');
  const [activeMonthLabel, setActiveMonthLabel] = useState<string>(monthLabel);
  const [rows, setRows] = useState<PayrollRow[]>([]);

  const [shiftFilter, setShiftFilter] = useState<'全部' | '白班' | '夜班'>('全部');
  const [keyword, setKeyword] = useState('');
  const [selectedIds, setSelectedIds] = useState<Set<number>>(new Set());

  // 批量编辑栏状态
  const [batchField, setBatchField] = useState<BatchField>('fullAttendance');
  const [batchMode, setBatchMode] = useState<'set' | 'add' | 'sub'>('set');
  const [batchValue, setBatchValue] = useState<string>('');

  // Excel 式区域选中与编辑状态
  const [selection, setSelection] = useState<CellRange | null>(null);
  const [editingCell, setEditingCell] = useState<CellCoord | null>(null);
  const [editDraft, setEditDraft] = useState<string>('');
  const isDraggingRef = useRef(false);
  const hasImportedEditedRef = useRef(false);
  const gridContainerRef = useRef<HTMLDivElement>(null);
  const editInputRef = useRef<HTMLInputElement>(null);

  const [exporting, setExporting] = useState(false);

  const rebuildRows = useCallback(
    (tplMap: Map<string, SalaryTemplateRow>, activeRules: PayrollRuleConfig) => {
      const next = employees.map((emp, idx) =>
        computeRow(emp, idx + 1, monthLabel, activeRules, tplMap.get(emp.name)),
      );
      setRows(next);
    },
    [employees, monthLabel],
  );

  // 初始化与自动加载目录中的工资结算模板
  useEffect(() => {
    let cancelled = false;
    (async () => {
      let nextMap = templateMap;
      if (nextMap.size === 0) {
        try {
          const defaultPath = await window.api.getDefaultSalaryTemplate();
          if (defaultPath && !cancelled) {
            const loaded = await window.api.loadSalaryTemplate(defaultPath);
            if (!cancelled) {
              const m = new Map<string, SalaryTemplateRow>();
              loaded.rows.forEach((r) => m.set(r.name, r));
              nextMap = m;
              setTemplateMap(m);
              setTemplateName(loaded.fileName);
            }
          }
        } catch {
          // 忽略自动加载失败
        }
      }
      if (!cancelled && !hasImportedEditedRef.current) {
        rebuildRows(nextMap, rules);
      }
    })();
    return () => {
      cancelled = true;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [employees, monthLabel]);

  // 全局 mouseup 结束拖拽选择
  useEffect(() => {
    const onMouseUp = () => {
      isDraggingRef.current = false;
    };
    window.addEventListener('mouseup', onMouseUp);
    return () => window.removeEventListener('mouseup', onMouseUp);
  }, []);

  // 响应从顶部「导入 Excel」自动识别跳转过来的工资表
  useEffect(() => {
    if (!externalPayroll) return;
    hasImportedEditedRef.current = true;
    setRows(externalPayroll.rows);
    setEditedSourceName(externalPayroll.fileName);
    if (externalPayroll.monthLabel) setActiveMonthLabel(externalPayroll.monthLabel);
    setSelectedIds(new Set());
    setSelection(null);
  }, [externalPayroll]);

  // 自动聚焦单元格编辑器
  useEffect(() => {
    if (editingCell && editInputRef.current) {
      editInputRef.current.focus();
      editInputRef.current.select();
    }
  }, [editingCell]);

  // 选中单元格/列时，自动同步顶部「批量编辑」字段下拉框
  useEffect(() => {
    if (!selection) return;
    const col = NUMERIC_COLUMNS[selection.start.c];
    if (col) {
      setBatchField(col.key);
    }
  }, [selection]);

  const handleImportTemplate = async () => {
    try {
      const filePath = await window.api.openSalaryTemplateDialog();
      if (!filePath) return;
      const loaded = await window.api.loadSalaryTemplate(filePath);
      const m = new Map<string, SalaryTemplateRow>();
      loaded.rows.forEach((r) => m.set(r.name, r));
      setTemplateMap(m);
      setTemplateName(loaded.fileName);
      setEditedSourceName('');
      hasImportedEditedRef.current = false;
      setActiveMonthLabel(monthLabel);
      rebuildRows(m, rules);
      const matchedCount = employees.filter((e) => m.has(e.name)).length;
      onNotify('success', `已导入模板「${loaded.fileName}」，匹配 ${matchedCount} / ${employees.length} 人`);
    } catch (err) {
      onNotify('error', err instanceof Error ? err.message : '导入工资模板失败');
    }
  };

  const handleImportEditedPayroll = async () => {
    try {
      const filePath = await window.api.openEditedPayrollDialog();
      if (!filePath) return;
      const loaded = await window.api.loadEditedPayroll(filePath);
      if (loaded.rows.length === 0) {
        onNotify('error', '未在 Excel 中读取到有效的工资记录');
        return;
      }
      hasImportedEditedRef.current = true;
      setRows(loaded.rows);
      setEditedSourceName(loaded.fileName);
      if (loaded.monthLabel) setActiveMonthLabel(loaded.monthLabel);
      setSelectedIds(new Set());
      setSelection(null);
      onNotify(
        'success',
        `已导入工资表「${loaded.fileName}」共 ${loaded.rows.length} 人（完整保留 Excel 中的所有手工编辑值）`,
      );
    } catch (err) {
      onNotify('error', err instanceof Error ? err.message : '导入已编辑工资表失败');
    }
  };

  const handleRecalculate = () => {
    if (employees.length === 0) {
      onNotify('error', '尚未导入飞书考勤表，无法按考勤规则重算');
      return;
    }
    setEditedSourceName('');
    hasImportedEditedRef.current = false;
    setActiveMonthLabel(monthLabel);
    rebuildRows(templateMap, rules);
    onNotify('success', '已按当前《考勤制度》规则重新计算全部员工考勤扣款与满勤');
  };

  const filteredRows = useMemo(() => {
    const q = keyword.trim().toLowerCase();
    return rows.filter((r) => {
      if (shiftFilter !== '全部' && r.shift !== shiftFilter) return false;
      if (q && !r.name.toLowerCase().includes(q) && !r.position.toLowerCase().includes(q)) {
        return false;
      }
      return true;
    });
  }, [rows, shiftFilter, keyword]);

  const summary = useMemo(() => {
    const gross = filteredRows.reduce((s, r) => s + calcGrossPay(r), 0);
    const ded = filteredRows.reduce((s, r) => s + calcTotalDeduction(r), 0);
    const net = filteredRows.reduce((s, r) => s + calcNetPay(r), 0);
    const matched = filteredRows.filter((r) => r.matchedTemplate).length;
    return { gross, ded, net, matched };
  }, [filteredRows]);

  const selectedCellStats = useMemo(() => {
    if (!selection || filteredRows.length === 0) return null;
    const { r1, r2, c1, c2 } = normalizeRange(selection);
    const rowCount = Math.min(r2, filteredRows.length - 1) - Math.max(0, r1) + 1;
    const colCount = c2 - c1 + 1;
    if (rowCount <= 0 || colCount <= 0) return null;
    let sum = 0;
    for (let r = Math.max(0, r1); r <= Math.min(r2, filteredRows.length - 1); r++) {
      for (let c = c1; c <= c2; c++) {
        sum += Number(filteredRows[r][NUMERIC_COLUMNS[c].key]) || 0;
      }
    }
    return { rows: rowCount, cols: colCount, count: rowCount * colCount, sum: Number(sum.toFixed(2)) };
  }, [selection, filteredRows]);

  const updateCell = (rowIndex: number, field: BatchField, raw: string) => {
    setRows((prev) =>
      prev.map((r) => {
        if (r.rowIndex !== rowIndex) return r;
        if (field === 'position' || field === 'bankCard') {
          return { ...r, [field]: raw };
        }
        const n = raw === '' ? 0 : Number(raw);
        if (!Number.isFinite(n)) return r;
        return { ...r, [field]: n };
      }),
    );
  };

  /** 提交编辑值：当选中多个单元格时，按 Enter / Ctrl+Enter 直接批量填充整个选区 */
  const commitEdit = useCallback(
    (fillEntireRange: boolean) => {
      if (!editingCell) return;
      const trimmed = editDraft.trim();
      const numVal = trimmed === '' ? 0 : Number(trimmed);
      if (!Number.isFinite(numVal)) {
        setEditingCell(null);
        return;
      }

      if (fillEntireRange && selection) {
        const { r1, r2, c1, c2 } = normalizeRange(selection);
        const targetMap = new Map<number, EditableNumericField[]>();
        for (let r = Math.max(0, r1); r <= Math.min(r2, filteredRows.length - 1); r++) {
          const rowIdx = filteredRows[r].rowIndex;
          const cols: EditableNumericField[] = [];
          for (let c = c1; c <= c2; c++) {
            cols.push(NUMERIC_COLUMNS[c].key);
          }
          targetMap.set(rowIdx, cols);
        }
        setRows((prev) =>
          prev.map((row) => {
            const cols = targetMap.get(row.rowIndex);
            if (!cols) return row;
            const copy = { ...row };
            for (const key of cols) copy[key] = numVal;
            return copy;
          }),
        );
        const totalFilled = Array.from(targetMap.values()).reduce((s, a) => s + a.length, 0);
        if (totalFilled > 1) {
          onNotify('success', `已将选中的 ${totalFilled} 个单元格批量设为 ${numVal}`);
        }
      } else {
        const row = filteredRows[editingCell.r];
        if (row) {
          const key = NUMERIC_COLUMNS[editingCell.c].key;
          setRows((prev) =>
            prev.map((item) => (item.rowIndex === row.rowIndex ? { ...item, [key]: numVal } : item)),
          );
        }
      }

      setEditingCell(null);
      gridContainerRef.current?.focus();
    },
    [editingCell, editDraft, selection, filteredRows, onNotify],
  );

  const clearSelectedCells = useCallback(() => {
    if (!selection || filteredRows.length === 0) return;
    const { r1, r2, c1, c2 } = normalizeRange(selection);
    const targetMap = new Map<number, EditableNumericField[]>();
    for (let r = Math.max(0, r1); r <= Math.min(r2, filteredRows.length - 1); r++) {
      const rowIdx = filteredRows[r].rowIndex;
      const cols: EditableNumericField[] = [];
      for (let c = c1; c <= c2; c++) {
        cols.push(NUMERIC_COLUMNS[c].key);
      }
      targetMap.set(rowIdx, cols);
    }
    setRows((prev) =>
      prev.map((row) => {
        const cols = targetMap.get(row.rowIndex);
        if (!cols) return row;
        const copy = { ...row };
        for (const key of cols) copy[key] = 0;
        return copy;
      }),
    );
  }, [selection, filteredRows]);

  // 键盘导航、直接输入、复制(Ctrl+C)、粘贴(Ctrl+V)（与 Excel 完全互通）
  const handleGridKeyDown = (e: React.KeyboardEvent<HTMLDivElement>) => {
    if (editingCell) return;
    if (!selection || filteredRows.length === 0) return;

    const { r1, r2, c1, c2 } = normalizeRange(selection);
    const maxR = filteredRows.length - 1;
    const maxC = NUMERIC_COLUMNS.length - 1;

    // 方向键移动
    if (['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight', 'Tab'].includes(e.key)) {
      e.preventDefault();
      let dr = 0;
      let dc = 0;
      if (e.key === 'ArrowUp') dr = -1;
      if (e.key === 'ArrowDown') dr = 1;
      if (e.key === 'ArrowLeft') dc = -1;
      if (e.key === 'ArrowRight') dc = 1;
      if (e.key === 'Tab') dc = e.shiftKey ? -1 : 1;

      if (e.shiftKey && e.key !== 'Tab') {
        const nr = Math.max(0, Math.min(maxR, selection.end.r + dr));
        const nc = Math.max(0, Math.min(maxC, selection.end.c + dc));
        setSelection({ start: selection.start, end: { r: nr, c: nc } });
      } else {
        const nr = Math.max(0, Math.min(maxR, selection.start.r + dr));
        const nc = Math.max(0, Math.min(maxC, selection.start.c + dc));
        setSelection({ start: { r: nr, c: nc }, end: { r: nr, c: nc } });
      }
      return;
    }

    // Delete / Backspace 清空选区为 0
    if (e.key === 'Delete' || e.key === 'Backspace') {
      e.preventDefault();
      clearSelectedCells();
      return;
    }

    // Ctrl+C 复制为制表符分隔文本，可直接粘贴到 Excel
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'c') {
      e.preventDefault();
      const lines: string[] = [];
      for (let r = r1; r <= Math.min(r2, maxR); r++) {
        const vals: string[] = [];
        for (let c = c1; c <= c2; c++) {
          vals.push(String(filteredRows[r][NUMERIC_COLUMNS[c].key]));
        }
        lines.push(vals.join('\t'));
      }
      navigator.clipboard?.writeText(lines.join('\n')).catch(() => {});
      onNotify('success', `已复制 ${(r2 - r1 + 1) * (c2 - c1 + 1)} 个单元格（可直接粘贴到 Excel）`);
      return;
    }

    // Enter / F2 进入编辑
    if (e.key === 'Enter' || e.key === 'F2') {
      e.preventDefault();
      const coord = selection.start;
      const curVal = filteredRows[coord.r]?.[NUMERIC_COLUMNS[coord.c].key] ?? 0;
      setEditingCell(coord);
      setEditDraft(String(curVal));
      return;
    }

    // 直接键入数字/负号/小数点开始编辑（支持多选后直接输入批量填充！）
    if (!e.ctrlKey && !e.metaKey && !e.altKey && /^[0-9.\-]$/.test(e.key)) {
      e.preventDefault();
      setEditingCell(selection.start);
      setEditDraft(e.key);
    }
  };

  // 从 Excel 直接 Ctrl+V 粘贴到表格选区
  const handleGridPaste = (e: React.ClipboardEvent<HTMLDivElement>) => {
    if (editingCell) return;
    if (!selection || filteredRows.length === 0) return;

    const text = e.clipboardData.getData('text/plain');
    if (!text) return;

    e.preventDefault();
    const matrix = text
      .replace(/\r\n/g, '\n')
      .replace(/\r/g, '\n')
      .replace(/\n+$/, '')
      .split('\n')
      .map((line) => line.split('\t'));

    const { r1, r2, c1, c2 } = normalizeRange(selection);
    const maxR = filteredRows.length - 1;
    const maxC = NUMERIC_COLUMNS.length - 1;

    // 如果剪贴板只有 1 个数值，且选区有多个单元格 → 批量填充整个选区（同 Excel 行为）
    const isSingleCellPaste = matrix.length === 1 && matrix[0].length === 1;
    const updates = new Map<number, Array<{ key: EditableNumericField; val: number }>>();
    let appliedCount = 0;

    if (isSingleCellPaste) {
      const cleaned = matrix[0][0].replace(/,/g, '').trim();
      const val = cleaned === '' ? 0 : Number(cleaned);
      if (!Number.isFinite(val)) {
        onNotify('error', '粘贴的内容不是有效数字');
        return;
      }
      for (let r = r1; r <= Math.min(r2, maxR); r++) {
        const rowId = filteredRows[r].rowIndex;
        const arr = updates.get(rowId) ?? [];
        for (let c = c1; c <= c2; c++) {
          arr.push({ key: NUMERIC_COLUMNS[c].key, val });
          appliedCount++;
        }
        updates.set(rowId, arr);
      }
    } else {
      for (let dr = 0; dr < matrix.length; dr++) {
        const r = r1 + dr;
        if (r > maxR) break;
        const rowId = filteredRows[r].rowIndex;
        const arr = updates.get(rowId) ?? [];
        for (let dc = 0; dc < matrix[dr].length; dc++) {
          const c = c1 + dc;
          if (c > maxC) break;
          const cleaned = matrix[dr][dc].replace(/,/g, '').trim();
          const val = cleaned === '' ? 0 : Number(cleaned);
          if (Number.isFinite(val)) {
            arr.push({ key: NUMERIC_COLUMNS[c].key, val });
            appliedCount++;
          }
        }
        if (arr.length > 0) updates.set(rowId, arr);
      }
    }

    if (appliedCount === 0) return;
    setRows((prev) =>
      prev.map((row) => {
        const list = updates.get(row.rowIndex);
        if (!list) return row;
        const copy = { ...row };
        for (const u of list) copy[u.key] = u.val;
        return copy;
      }),
    );
    onNotify('success', `已粘贴并更新 ${appliedCount} 个单元格`);
  };

  const handleCellMouseDown = (r: number, c: number, e: React.MouseEvent) => {
    if (e.button !== 0) return;
    // 如果正在编辑当前单元格，不干扰输入框光标
    if (editingCell && editingCell.r === r && editingCell.c === c) return;
    if (editingCell) commitEdit(false);

    gridContainerRef.current?.focus();

    if (e.shiftKey && selection) {
      setSelection({ start: selection.start, end: { r, c } });
    } else {
      isDraggingRef.current = true;
      setSelection({ start: { r, c }, end: { r, c } });
    }
  };

  const handleCellMouseEnter = (r: number, c: number) => {
    if (!isDraggingRef.current) return;
    setSelection((prev) => (prev ? { start: prev.start, end: { r, c } } : null));
  };

  const handleCellDoubleClick = (r: number, c: number) => {
    const curVal = filteredRows[r]?.[NUMERIC_COLUMNS[c].key] ?? 0;
    setSelection({ start: { r, c }, end: { r, c } });
    setEditingCell({ r, c });
    setEditDraft(String(curVal));
  };

  const handleColumnHeaderClick = (c: number) => {
    if (filteredRows.length === 0) return;
    setEditingCell(null);
    setSelection({ start: { r: 0, c }, end: { r: filteredRows.length - 1, c } });
    gridContainerRef.current?.focus();
  };

  const allFilteredSelected =
    filteredRows.length > 0 && filteredRows.every((r) => selectedIds.has(r.rowIndex));

  const toggleSelectAllFiltered = () => {
    setSelectedIds((prev) => {
      const next = new Set(prev);
      if (allFilteredSelected) {
        filteredRows.forEach((r) => next.delete(r.rowIndex));
      } else {
        filteredRows.forEach((r) => next.add(r.rowIndex));
      }
      return next;
    });
  };

  const selectByShift = (shift: '白班' | '夜班') => {
    const next = new Set<number>();
    rows.filter((r) => r.shift === shift).forEach((r) => next.add(r.rowIndex));
    setSelectedIds(next);
  };

  const toggleOne = (rowIndex: number) => {
    setSelectedIds((prev) => {
      const next = new Set(prev);
      if (next.has(rowIndex)) next.delete(rowIndex);
      else next.add(rowIndex);
      return next;
    });
  };

  const handleDeleteSelectedRows = () => {
    if (selectedIds.size === 0) return;
    const count = selectedIds.size;
    if (!window.confirm(`确定要从当前工资表中删除已勾选的 ${count} 名员工吗？\n（仅删除当前表格中的记录，不会修改原始 Excel 文件）`)) {
      return;
    }
    setRows((prev) =>
      prev
        .filter((r) => !selectedIds.has(r.rowIndex))
        .map((r, idx) => ({ ...r, indexNo: idx + 1 })),
    );
    setSelectedIds(new Set());
    setSelection(null);
    setEditingCell(null);
    onNotify('success', `已删除 ${count} 名员工记录`);
  };

  const handleDeleteOneRow = (row: PayrollRow) => {
    if (!window.confirm(`确定要删除「${row.name}」的工资记录吗？\n（仅删除当前表格中的记录，不会修改原始 Excel 文件）`)) {
      return;
    }
    setRows((prev) =>
      prev
        .filter((r) => r.rowIndex !== row.rowIndex)
        .map((r, idx) => ({ ...r, indexNo: idx + 1 })),
    );
    setSelectedIds((prev) => {
      const next = new Set(prev);
      next.delete(row.rowIndex);
      return next;
    });
    setSelection(null);
    setEditingCell(null);
    onNotify('success', `已删除「${row.name}」`);
  };

  const isBatchFieldText = FIELD_OPTIONS.find((f) => f.key === batchField)?.isText ?? false;

  const applyBatchEdit = () => {
    // 优先使用左侧复选框勾选的人；如果没勾选人但拖选了 Excel 单元格区域，直接应用到选区！
    if (selectedIds.size === 0) {
      if (selection && !isBatchFieldText && batchValue.trim() !== '') {
        const numVal = Number(batchValue);
        if (!Number.isFinite(numVal)) {
          onNotify('error', '请输入有效的数字');
          return;
        }
        const { r1, r2, c1, c2 } = normalizeRange(selection);
        const updates = new Map<number, EditableNumericField[]>();
        for (let r = r1; r <= Math.min(r2, filteredRows.length - 1); r++) {
          const cols: EditableNumericField[] = [];
          for (let c = c1; c <= c2; c++) cols.push(NUMERIC_COLUMNS[c].key);
          updates.set(filteredRows[r].rowIndex, cols);
        }
        setRows((prev) =>
          prev.map((row) => {
            const cols = updates.get(row.rowIndex);
            if (!cols) return row;
            const copy = { ...row };
            for (const key of cols) {
              const cur = copy[key];
              copy[key] =
                batchMode === 'set'
                  ? numVal
                  : batchMode === 'add'
                    ? Number((cur + numVal).toFixed(2))
                    : Number((cur - numVal).toFixed(2));
            }
            return copy;
          }),
        );
        const cnt = Array.from(updates.values()).reduce((s, a) => s + a.length, 0);
        onNotify('success', `已对拖选的 ${cnt} 个单元格执行批量修改`);
        return;
      }
      onNotify('error', '请先勾选员工行，或在表格中拖选单元格区域');
      return;
    }

    if (isBatchFieldText) {
      setRows((prev) =>
        prev.map((r) =>
          selectedIds.has(r.rowIndex) ? { ...r, [batchField]: batchValue.trim() } : r,
        ),
      );
      onNotify(
        'success',
        `已将 ${selectedIds.size} 名员工的「${FIELD_OPTIONS.find((f) => f.key === batchField)?.label}」批量更新`,
      );
      return;
    }

    const numVal = Number(batchValue);
    if (batchValue.trim() === '' || !Number.isFinite(numVal)) {
      onNotify('error', '请输入有效的数字');
      return;
    }

    const field = batchField as EditableNumericField;
    setRows((prev) =>
      prev.map((r) => {
        if (!selectedIds.has(r.rowIndex)) return r;
        const cur = r[field] as number;
        const nextVal =
          batchMode === 'set'
            ? numVal
            : batchMode === 'add'
              ? Number((cur + numVal).toFixed(2))
              : Number((cur - numVal).toFixed(2));
        return { ...r, [field]: nextVal };
      }),
    );

    const label = FIELD_OPTIONS.find((f) => f.key === batchField)?.label ?? batchField;
    const modeText =
      batchMode === 'set' ? `设为 ${numVal}` : batchMode === 'add' ? `增加 ${numVal}` : `减少 ${numVal}`;
    onNotify('success', `已批量修改 ${selectedIds.size} 人：${label} ${modeText}`);
  };

  const handleExportPayroll = async () => {
    if (filteredRows.length === 0) return;
    setExporting(true);
    try {
      const res = await window.api.exportPayrollWorkbook({
        monthLabel: activeMonthLabel || monthLabel || '工资表',
        rows: filteredRows,
      });
      if (res) {
        onNotify('success', `已导出 ${res.count} 人工资结算表（含 Excel 计算公式）`, res.path);
      }
    } catch (err) {
      onNotify('error', err instanceof Error ? err.message : '导出工资表失败');
    } finally {
      setExporting(false);
    }
  };

  const fmt = (n: number) =>
    n.toLocaleString('zh-CN', { minimumFractionDigits: 0, maximumFractionDigits: 2 });

  const normSel = selection ? normalizeRange(selection) : null;

  return (
    <div className="flex flex-col gap-3 flex-1 min-h-0">
      {/* 顶部统计卡片 */}
      <div className="grid grid-cols-2 lg:grid-cols-5 gap-3 shrink-0">
        <div className="bg-white border border-slate-200 rounded-xl px-4 py-2.5 shadow-sm">
          <div className="text-xs text-slate-500">当前结算人数</div>
          <div className="text-xl font-bold text-slate-800 mt-0.5 tabular-nums">{filteredRows.length}</div>
        </div>
        <div className="bg-sky-50/70 border border-sky-200/80 rounded-xl px-4 py-2.5 shadow-sm">
          <div className="text-xs text-sky-700">应发工资合计</div>
          <div className="text-xl font-bold text-sky-800 mt-0.5 tabular-nums">¥{fmt(summary.gross)}</div>
        </div>
        <div className="bg-rose-50/70 border border-rose-200/80 rounded-xl px-4 py-2.5 shadow-sm">
          <div className="text-xs text-rose-700">应扣工资合计</div>
          <div className="text-xl font-bold text-rose-800 mt-0.5 tabular-nums">¥{fmt(summary.ded)}</div>
        </div>
        <div className="bg-emerald-50/70 border border-emerald-200/80 rounded-xl px-4 py-2.5 shadow-sm">
          <div className="text-xs text-emerald-700">实发工资合计</div>
          <div className="text-xl font-bold text-emerald-800 mt-0.5 tabular-nums">¥{fmt(summary.net)}</div>
        </div>
        <div className="bg-white border border-slate-200 rounded-xl px-4 py-2.5 shadow-sm">
          <div className="text-xs text-slate-500">模板匹配率</div>
          <div className="text-xl font-bold text-slate-800 mt-0.5 tabular-nums">
            {summary.matched} / {filteredRows.length}
          </div>
        </div>
      </div>

      {/* 操作栏 */}
      <div className="bg-white border border-slate-200 rounded-xl px-4 py-2.5 flex flex-wrap items-center gap-2.5 shadow-sm shrink-0">
        {employees.length > 0 ? (
          <>
            <button
              onClick={handleImportTemplate}
              title="按姓名导入工资表的基础薪资/补贴/提成/银行卡号，并结合已导入的飞书考勤表自动计算迟到、缺卡、旷工和满勤"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-slate-900 text-white text-xs font-medium hover:bg-slate-800 transition-colors"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              {templateName && !editedSourceName
                ? `已匹配工资表：${templateName}`
                : '导入工资表（匹配考勤算薪）'}
            </button>

            <button
              onClick={handleImportEditedPayroll}
              title="直接导入人工在 Excel 上修改好的工资表，完整保留所有手工数值，不再按考勤规则覆盖"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-300 bg-white text-slate-700 text-xs font-medium hover:bg-slate-50 transition-colors"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              {editedSourceName ? `已导入：${editedSourceName}` : '导入已编辑表（保留原值）'}
            </button>
          </>
        ) : (
          <>
            <button
              onClick={handleImportEditedPayroll}
              title="完整导入你在 Excel 上编辑过的工资表，保留所有手工修改值（扣款、请假、满勤等不会被覆盖）"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-slate-900 text-white text-xs font-medium hover:bg-slate-800 transition-colors"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              {editedSourceName ? `已导入：${editedSourceName}` : '导入已编辑工资表'}
            </button>

            <button
              onClick={handleImportTemplate}
              title="请先在顶部「导入飞书考勤表」后再导入工资模板匹配算薪"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-300 bg-white text-slate-700 text-xs font-medium hover:bg-slate-50 transition-colors"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" />
              导入模板(重算考勤)
            </button>
          </>
        )}

        <button
          onClick={() => setShowRules((v) => !v)}
          className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border text-xs font-medium transition-colors ${
            showRules
              ? 'bg-blue-50 border-blue-300 text-blue-700'
              : 'bg-white border-slate-300 text-slate-700 hover:bg-slate-50'
          }`}
        >
          <SlidersHorizontal className="w-3.5 h-3.5" />
          计薪规则设置
        </button>

        <button
          onClick={handleRecalculate}
          className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-300 bg-white text-slate-700 text-xs font-medium hover:bg-slate-50 transition-colors"
        >
          <RefreshCw className="w-3.5 h-3.5" />
          按规则重算
        </button>

        <div className="inline-flex bg-slate-100 p-0.5 rounded-lg ml-1">
          {(['全部', '白班', '夜班'] as const).map((opt) => (
            <button
              key={opt}
              onClick={() => setShiftFilter(opt)}
              className={`px-2.5 py-1 rounded-md text-xs font-medium ${
                shiftFilter === opt ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600'
              }`}
            >
              {opt}
            </button>
          ))}
        </div>

        <div className="relative min-w-[160px] max-w-[220px]">
          <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
          <input
            type="text"
            value={keyword}
            onChange={(e) => setKeyword(e.target.value)}
            placeholder="搜索姓名/岗位..."
            className="w-full text-xs pl-8 pr-2.5 py-1.5 border border-slate-200 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-500/30"
          />
        </div>

        <button
          onClick={handleExportPayroll}
          disabled={filteredRows.length === 0 || exporting}
          className="ml-auto inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-lg bg-emerald-600 text-white text-xs font-medium hover:bg-emerald-700 disabled:opacity-40 transition-colors shadow-sm"
        >
          <Download className="w-3.5 h-3.5" />
          导出工资结算表 (.xlsx)
        </button>
      </div>

      {/* 可折叠的《考勤制度》规则配置面板 */}
      {showRules && (
        <div className="bg-blue-50/60 border border-blue-200 rounded-xl px-4 py-3 text-xs shrink-0">
          <div className="flex items-center justify-between mb-2">
            <div className="font-semibold text-blue-900 inline-flex items-center gap-1.5">
              <Calculator className="w-3.5 h-3.5" />
              考勤制度计薪规则（默认值已按上传的《考勤制度》配置）
            </div>
            <button onClick={() => setShowRules(false)} className="text-blue-600 hover:text-blue-800">
              <X className="w-4 h-4" />
            </button>
          </div>
          <div className="grid grid-cols-2 md:grid-cols-4 lg:grid-cols-6 gap-2.5">
            {[
              { key: 'fullAttendanceBonus' as const, label: '满勤奖(元)' },
              { key: 'nightShiftAllowance' as const, label: '夜班补贴(元)' },
              { key: 'latePenalty1To10' as const, label: '迟到1-10分(元/次)' },
              { key: 'latePenalty11To30' as const, label: '迟到11-30分(元/次)' },
              { key: 'latePenaltyOver30' as const, label: '迟到>30分(元/次)' },
              { key: 'missingPunchPenalty' as const, label: '缺卡/漏打卡(元/次)' },
              { key: 'missingPunchFreeQuota' as const, label: '每月免费缺卡(次)' },
              { key: 'fullAttendanceMaxLateCount' as const, label: '取消全勤迟到次数' },
              { key: 'fullAttendanceMaxLateMinutes' as const, label: '取消全勤累计分钟' },
            ].map((item) => (
              <label key={item.key} className="flex flex-col gap-1">
                <span className="text-slate-600">{item.label}</span>
                <input
                  type="number"
                  value={rules[item.key]}
                  onChange={(e) =>
                    setRules((prev) => ({ ...prev, [item.key]: Number(e.target.value) || 0 }))
                  }
                  className="px-2 py-1 border border-blue-200 rounded bg-white text-slate-800 tabular-nums"
                />
              </label>
            ))}
          </div>
          <div className="mt-2.5 flex flex-wrap items-center gap-5">
            <label className="inline-flex items-center gap-1.5 text-slate-700 cursor-pointer">
              <input
                type="checkbox"
                checked={rules.excludeNewOrLeftFullAttendance}
                onChange={(e) =>
                  setRules((prev) => ({ ...prev, excludeNewOrLeftFullAttendance: e.target.checked }))
                }
                className="rounded border-blue-300"
              />
              新入职 / 当月离职取消全勤奖
            </label>
            <label className="inline-flex items-center gap-1.5 text-slate-700 cursor-pointer">
              <input
                type="checkbox"
                checked={rules.autoAbsentPenalty}
                onChange={(e) =>
                  setRules((prev) => ({ ...prev, autoAbsentPenalty: e.target.checked }))
                }
                className="rounded border-blue-300"
              />
              自动计入旷工扣款到「其他扣款」（当日工资 + 2倍基础工资罚款；可在表格中手动修改或取消勾选重算）
            </label>
            <button
              onClick={handleRecalculate}
              className="ml-auto px-3 py-1 rounded-md bg-blue-600 text-white font-medium hover:bg-blue-700"
            >
              保存并重算
            </button>
          </div>
        </div>
      )}

      {/* 批量编辑 & Excel 选区状态栏 */}
      <div
        className={`rounded-xl px-4 py-2 flex flex-wrap items-center gap-2 text-xs border shrink-0 transition-colors ${
          selectedIds.size > 0 || (selectedCellStats && selectedCellStats.count > 1)
            ? 'bg-violet-50 border-violet-300 text-violet-900'
            : 'bg-slate-50 border-slate-200 text-slate-600'
        }`}
      >
        <div className="flex items-center gap-1.5 font-medium">
          <Edit3 className="w-3.5 h-3.5" />
          <span>批量编辑</span>
          {selectedIds.size > 0 && (
            <span className="px-2 py-0.5 rounded-full bg-violet-600 text-white font-semibold">
              已勾 {selectedIds.size} 人
            </span>
          )}
          {selectedCellStats && (
            <span className="px-2 py-0.5 rounded-full bg-blue-600 text-white font-semibold tabular-nums">
              选区 {selectedCellStats.rows}×{selectedCellStats.cols}（合计 ¥{fmt(selectedCellStats.sum)}）
            </span>
          )}
        </div>

        <button
          onClick={toggleSelectAllFiltered}
          className="px-2 py-1 rounded border border-slate-300 bg-white hover:bg-slate-50 text-slate-700"
        >
          {allFilteredSelected ? '取消全选' : '全选'}
        </button>
        <button
          onClick={() => selectByShift('白班')}
          className="px-2 py-1 rounded border border-sky-200 bg-sky-50 hover:bg-sky-100 text-sky-700"
        >
          选白班
        </button>
        <button
          onClick={() => selectByShift('夜班')}
          className="px-2 py-1 rounded border border-violet-200 bg-violet-50 hover:bg-violet-100 text-violet-700"
        >
          选夜班
        </button>

        <div className="h-4 w-px bg-slate-300 mx-0.5 hidden sm:block" />

        <select
          value={batchField}
          onChange={(e) => setBatchField(e.target.value as BatchField)}
          className="px-2 py-1 border border-slate-300 rounded bg-white text-slate-800"
        >
          {FIELD_OPTIONS.map((f) => (
            <option key={f.key} value={f.key}>
              {f.label}
            </option>
          ))}
        </select>

        {!isBatchFieldText && (
          <select
            value={batchMode}
            onChange={(e) => setBatchMode(e.target.value as 'set' | 'add' | 'sub')}
            className="px-2 py-1 border border-slate-300 rounded bg-white text-slate-800"
          >
            <option value="set">设为固定值</option>
            <option value="add">增加 (+)</option>
            <option value="sub">减少 (-)</option>
          </select>
        )}

        <input
          type={isBatchFieldText ? 'text' : 'number'}
          value={batchValue}
          onChange={(e) => setBatchValue(e.target.value)}
          placeholder={isBatchFieldText ? '新内容...' : '数值...'}
          className="w-24 px-2 py-1 border border-slate-300 rounded bg-white text-slate-800"
        />

        <button
          onClick={applyBatchEdit}
          className="px-3 py-1 rounded bg-violet-600 text-white font-medium hover:bg-violet-700"
        >
          {selectedIds.size > 0
            ? `应用到 ${selectedIds.size} 人`
            : selectedCellStats && selectedCellStats.count > 0
              ? `应用到选区(${selectedCellStats.count})`
              : '应用'}
        </button>

        {selectedIds.size > 0 && (
          <button
            onClick={handleDeleteSelectedRows}
            className="inline-flex items-center gap-1 px-2.5 py-1 rounded bg-rose-600 text-white font-medium hover:bg-rose-700"
          >
            <Trash2 className="w-3.5 h-3.5" />
            删除已选 ({selectedIds.size})
          </button>
        )}

        <span className="ml-auto text-[11px] text-slate-500 hidden xl:inline">
          操作提示：鼠标拖选/Shift+点击/点击列头全选整列 · 直接输数字回车批量填充 · Ctrl+C/V 与 Excel 互通 · Delete 清空
        </span>
      </div>

      {/* 类 Excel 可拖选、可粘贴、可批量填充的薪资宽表 */}
      <div
        ref={gridContainerRef}
        tabIndex={0}
        onKeyDown={handleGridKeyDown}
        onPaste={handleGridPaste}
        className="bg-white border border-slate-200 rounded-xl overflow-hidden shadow-sm flex-1 min-h-0 flex flex-col outline-none focus:ring-2 focus:ring-blue-500/20"
      >
        <div className="overflow-auto flex-1">
          <table className="text-xs border-collapse w-max min-w-full">
            <thead className="sticky top-0 z-10">
              <tr className="bg-slate-800 text-white border-b border-slate-700">
                <th rowSpan={2} className="px-2 py-2 sticky left-0 bg-slate-800 z-20 border-r border-slate-700">
                  <button onClick={toggleSelectAllFiltered} title="全选/取消">
                    {allFilteredSelected ? (
                      <CheckSquare className="w-4 h-4 text-violet-300" />
                    ) : (
                      <Square className="w-4 h-4 text-slate-400" />
                    )}
                  </button>
                </th>
                <th rowSpan={2} className="px-2 py-2 sticky left-8 bg-slate-800 z-20 border-r border-slate-700 whitespace-nowrap">
                  姓名
                </th>
                <th rowSpan={2} className="px-2 py-2 whitespace-nowrap">班次</th>
                <th rowSpan={2} className="px-2 py-2 whitespace-nowrap">岗位</th>
                <th rowSpan={2} className="px-2 py-2 whitespace-nowrap">应/实出勤</th>
                <th colSpan={10} className="px-2 py-1 bg-sky-900 border-l border-r border-slate-700">
                  应发工资（拖选/点击列头全选整列，直接输入回车批量填充）
                </th>
                <th rowSpan={2} className="px-2.5 py-2 bg-sky-800 whitespace-nowrap">应发共计</th>
                <th colSpan={8} className="px-2 py-1 bg-rose-900 border-l border-r border-slate-700">
                  应扣工资（已按《考勤制度》预填，支持 Excel 复制粘贴）
                </th>
                <th rowSpan={2} className="px-2.5 py-2 bg-rose-800 whitespace-nowrap">应扣共计</th>
                <th rowSpan={2} className="px-3 py-2 bg-emerald-800 whitespace-nowrap">实发工资</th>
                <th rowSpan={2} className="px-2 py-2 whitespace-nowrap">全勤说明</th>
                <th rowSpan={2} className="px-2 py-2 whitespace-nowrap">银行卡号</th>
                <th rowSpan={2} className="px-2 py-2 whitespace-nowrap">操作</th>
              </tr>
              <tr className="bg-slate-100 text-slate-700 border-b border-slate-200">
                {NUMERIC_COLUMNS.map((col, cIdx) => {
                  const colSelected = normSel !== null && cIdx >= normSel.c1 && cIdx <= normSel.c2;
                  return (
                    <th
                      key={col.key}
                      onClick={() => handleColumnHeaderClick(cIdx)}
                      title={`点击全选「${col.label}」整列`}
                      className={`px-1.5 py-1.5 font-semibold whitespace-nowrap border-r border-slate-200/70 cursor-pointer select-none transition-colors ${
                        col.widthClass
                      } ${
                        colSelected
                          ? 'bg-blue-200 text-blue-900'
                          : col.group === 'gross'
                            ? 'bg-sky-50 hover:bg-sky-100'
                            : 'bg-rose-50 hover:bg-rose-100'
                      }`}
                    >
                      {col.label}
                    </th>
                  );
                })}
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {filteredRows.map((row, rIdx) => {
                const rowChecked = selectedIds.has(row.rowIndex);
                const gross = calcGrossPay(row);
                const ded = calcTotalDeduction(row);
                const net = calcNetPay(row);

                return (
                  <tr
                    key={row.rowIndex}
                    className={rowChecked ? 'bg-violet-50/70' : 'hover:bg-slate-50/70 bg-white'}
                  >
                    <td
                      className={`px-2 py-1 text-center sticky left-0 z-[5] border-r border-slate-200 ${
                        rowChecked ? 'bg-violet-50' : 'bg-white'
                      }`}
                    >
                      <button onClick={() => toggleOne(row.rowIndex)}>
                        {rowChecked ? (
                          <CheckSquare className="w-4 h-4 text-violet-600" />
                        ) : (
                          <Square className="w-4 h-4 text-slate-300" />
                        )}
                      </button>
                    </td>
                    <td
                      className={`px-2 py-1 font-medium text-slate-800 whitespace-nowrap sticky left-8 z-[5] border-r border-slate-200 ${
                        rowChecked ? 'bg-violet-50' : 'bg-white'
                      }`}
                    >
                      <span>{row.name}</span>
                      {!row.matchedTemplate && (
                        <span
                          title="未在模板中匹配到该员工，请手动录入或批量设置"
                          className="ml-1 inline-block w-1.5 h-1.5 rounded-full bg-amber-400"
                        />
                      )}
                    </td>
                    <td className="px-2 py-1 text-center whitespace-nowrap">
                      {row.shift === '夜班' ? (
                        <span className="inline-flex items-center gap-0.5 px-1.5 py-0.5 rounded bg-violet-100 text-violet-700">
                          <Moon className="w-3 h-3" />夜
                        </span>
                      ) : (
                        <span className="inline-flex items-center gap-0.5 px-1.5 py-0.5 rounded bg-sky-100 text-sky-700">
                          <Sun className="w-3 h-3" />白
                        </span>
                      )}
                    </td>
                    <td className="px-1 py-1">
                      <input
                        type="text"
                        value={row.position}
                        onChange={(e) => updateCell(row.rowIndex, 'position', e.target.value)}
                        className="w-16 px-1 py-0.5 text-center border border-transparent hover:border-slate-300 focus:border-blue-500 focus:bg-white rounded bg-transparent outline-none"
                      />
                    </td>
                    <td className="px-2 py-1 text-center tabular-nums text-slate-600 whitespace-nowrap">
                      {row.requiredDays}/{row.actualDays}
                    </td>

                    {/* 应发工资列 (cIdx = 0..9) */}
                    {NUMERIC_COLUMNS.slice(0, 10).map((col, idx) => {
                      const cIdx = idx;
                      const isInSel =
                        normSel !== null &&
                        rIdx >= normSel.r1 &&
                        rIdx <= normSel.r2 &&
                        cIdx >= normSel.c1 &&
                        cIdx <= normSel.c2;
                      const isEditing =
                        editingCell !== null && editingCell.r === rIdx && editingCell.c === cIdx;
                      const isAnchor =
                        selection !== null &&
                        selection.start.r === rIdx &&
                        selection.start.c === cIdx;

                      return (
                        <td
                          key={col.key}
                          onMouseDown={(e) => handleCellMouseDown(rIdx, cIdx, e)}
                          onMouseEnter={() => handleCellMouseEnter(rIdx, cIdx)}
                          onDoubleClick={() => handleCellDoubleClick(rIdx, cIdx)}
                          className={`p-0 border-r border-slate-100 text-center tabular-nums select-none relative cursor-cell ${
                            col.widthClass
                          } ${isInSel ? 'bg-blue-100/80' : ''} ${
                            isAnchor ? 'ring-2 ring-inset ring-blue-600 z-[2]' : ''
                          } ${
                            isInSel && normSel && rIdx === normSel.r1 ? 'border-t border-t-blue-500' : ''
                          } ${
                            isInSel && normSel && rIdx === normSel.r2 ? 'border-b border-b-blue-500' : ''
                          } ${
                            isInSel && normSel && cIdx === normSel.c1 ? 'border-l border-l-blue-500' : ''
                          } ${
                            isInSel && normSel && cIdx === normSel.c2 ? 'border-r border-r-blue-500' : ''
                          }`}
                        >
                          {isEditing ? (
                            <input
                              ref={editInputRef}
                              type="number"
                              value={editDraft}
                              onChange={(e) => setEditDraft(e.target.value)}
                              onBlur={() => commitEdit(false)}
                              onKeyDown={(e) => {
                                if (e.key === 'Enter') {
                                  e.preventDefault();
                                  e.stopPropagation();
                                  // 多选时直接按 Enter 或 Ctrl+Enter 批量填充整个选区
                                  const multi =
                                    selectedCellStats !== null && selectedCellStats.count > 1;
                                  commitEdit(multi || e.ctrlKey || e.metaKey);
                                } else if (e.key === 'Escape') {
                                  e.preventDefault();
                                  e.stopPropagation();
                                  setEditingCell(null);
                                  gridContainerRef.current?.focus();
                                }
                              }}
                              className="w-full h-full px-1 py-1 text-center bg-white text-slate-900 outline-none ring-2 ring-inset ring-blue-600 tabular-nums"
                            />
                          ) : (
                            <div className="px-1.5 py-1 truncate text-slate-800">{row[col.key]}</div>
                          )}
                        </td>
                      );
                    })}

                    <td className="px-2 py-1 text-center font-semibold text-sky-800 bg-sky-50/70 tabular-nums whitespace-nowrap">
                      {fmt(gross)}
                    </td>

                    {/* 应扣工资列 (cIdx = 10..17) */}
                    {NUMERIC_COLUMNS.slice(10).map((col, idx) => {
                      const cIdx = 10 + idx;
                      const val = row[col.key];
                      const isInSel =
                        normSel !== null &&
                        rIdx >= normSel.r1 &&
                        rIdx <= normSel.r2 &&
                        cIdx >= normSel.c1 &&
                        cIdx <= normSel.c2;
                      const isEditing =
                        editingCell !== null && editingCell.r === rIdx && editingCell.c === cIdx;
                      const isAnchor =
                        selection !== null &&
                        selection.start.r === rIdx &&
                        selection.start.c === cIdx;

                      return (
                        <td
                          key={col.key}
                          onMouseDown={(e) => handleCellMouseDown(rIdx, cIdx, e)}
                          onMouseEnter={() => handleCellMouseEnter(rIdx, cIdx)}
                          onDoubleClick={() => handleCellDoubleClick(rIdx, cIdx)}
                          className={`p-0 border-r border-slate-100 text-center tabular-nums select-none relative cursor-cell ${
                            col.widthClass
                          } ${isInSel ? 'bg-blue-100/80' : ''} ${
                            isAnchor ? 'ring-2 ring-inset ring-blue-600 z-[2]' : ''
                          } ${
                            isInSel && normSel && rIdx === normSel.r1 ? 'border-t border-t-blue-500' : ''
                          } ${
                            isInSel && normSel && rIdx === normSel.r2 ? 'border-b border-b-blue-500' : ''
                          } ${
                            isInSel && normSel && cIdx === normSel.c1 ? 'border-l border-l-blue-500' : ''
                          } ${
                            isInSel && normSel && cIdx === normSel.c2 ? 'border-r border-r-blue-500' : ''
                          }`}
                        >
                          {isEditing ? (
                            <input
                              ref={editInputRef}
                              type="number"
                              value={editDraft}
                              onChange={(e) => setEditDraft(e.target.value)}
                              onBlur={() => commitEdit(false)}
                              onKeyDown={(e) => {
                                if (e.key === 'Enter') {
                                  e.preventDefault();
                                  e.stopPropagation();
                                  const multi =
                                    selectedCellStats !== null && selectedCellStats.count > 1;
                                  commitEdit(multi || e.ctrlKey || e.metaKey);
                                } else if (e.key === 'Escape') {
                                  e.preventDefault();
                                  e.stopPropagation();
                                  setEditingCell(null);
                                  gridContainerRef.current?.focus();
                                }
                              }}
                              className="w-full h-full px-1 py-1 text-center bg-white text-slate-900 outline-none ring-2 ring-inset ring-blue-600 tabular-nums"
                            />
                          ) : (
                            <div
                              className={`px-1.5 py-1 truncate ${
                                val > 0 ? 'text-rose-700 font-medium' : 'text-slate-400'
                              }`}
                            >
                              {val}
                            </div>
                          )}
                        </td>
                      );
                    })}

                    <td className="px-2 py-1 text-center font-semibold text-rose-700 bg-rose-50/70 tabular-nums whitespace-nowrap">
                      {fmt(ded)}
                    </td>
                    <td className="px-3 py-1 text-center font-bold text-emerald-700 bg-emerald-50/70 tabular-nums whitespace-nowrap">
                      {fmt(net)}
                    </td>
                    <td className="px-2 py-1 text-center whitespace-nowrap">
                      <span
                        className={`px-1.5 py-0.5 rounded text-[11px] ${
                          row.fullAttendance > 0
                            ? 'bg-emerald-50 text-emerald-700'
                            : 'bg-amber-50 text-amber-700'
                        }`}
                      >
                        {row.fullAttendanceNote}
                      </span>
                    </td>
                    <td className="px-1 py-1">
                      <input
                        type="text"
                        value={row.bankCard}
                        onChange={(e) => updateCell(row.rowIndex, 'bankCard', e.target.value)}
                        className="w-40 px-1.5 py-0.5 text-left border border-transparent hover:border-slate-300 focus:border-blue-500 focus:bg-white rounded bg-transparent outline-none text-slate-600"
                      />
                    </td>
                    <td className="px-2 py-1 text-center whitespace-nowrap">
                      <button
                        onClick={() => handleDeleteOneRow(row)}
                        title={`删除「${row.name}」`}
                        className="p-1 rounded text-slate-400 hover:text-rose-600 hover:bg-rose-50 transition-colors"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
};
