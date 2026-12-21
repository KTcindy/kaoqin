import type { AttendanceWorkbookData, PayrollRow, SalaryTemplateRow } from './attendance';

export interface DesktopAPI {
  getDefaultFile: () => Promise<string | null>;
  openFileDialog: () => Promise<string | null>;
  loadFile: (filePath: string) => Promise<AttendanceWorkbookData>;
  exportSummary: (payload: {
    employeeRowIndexes: number[];
    shiftTag: string;
  }) => Promise<{ path: string; count: number } | null>;
  exportIndividual: (payload: { rowIndex: number }) => Promise<{ path: string } | null>;
  exportAllIndividuals: (payload: {
    employeeRowIndexes: number[];
    groupByShift: boolean;
  }) => Promise<{ dir: string; count: number } | null>;
  getDefaultSalaryTemplate: () => Promise<string | null>;
  openSalaryTemplateDialog: () => Promise<string | null>;
  loadSalaryTemplate: (filePath: string) => Promise<{
    filePath: string;
    fileName: string;
    rows: SalaryTemplateRow[];
  }>;
  openEditedPayrollDialog: () => Promise<string | null>;
  loadEditedPayroll: (filePath: string) => Promise<{
    filePath: string;
    fileName: string;
    monthLabel: string;
    rows: PayrollRow[];
  }>;
  exportPayrollWorkbook: (payload: {
    monthLabel: string;
    rows: PayrollRow[];
  }) => Promise<{ path: string; count: number } | null>;
  openPath: (targetPath: string) => Promise<void>;
}

declare global {
  interface Window {
    api: DesktopAPI;
  }
}

export {};
