import { contextBridge, ipcRenderer } from 'electron';
import type { AttendanceWorkbookData, PayrollRow, SalaryTemplateRow } from './types';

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

const api: DesktopAPI = {
  getDefaultFile: () => ipcRenderer.invoke('attendance:getDefaultFile'),
  openFileDialog: () => ipcRenderer.invoke('attendance:openFileDialog'),
  loadFile: (filePath) => ipcRenderer.invoke('attendance:loadFile', filePath),
  exportSummary: (payload) => ipcRenderer.invoke('attendance:exportSummary', payload),
  exportIndividual: (payload) => ipcRenderer.invoke('attendance:exportIndividual', payload),
  exportAllIndividuals: (payload) => ipcRenderer.invoke('attendance:exportAllIndividuals', payload),
  getDefaultSalaryTemplate: () => ipcRenderer.invoke('payroll:getDefaultTemplate'),
  openSalaryTemplateDialog: () => ipcRenderer.invoke('payroll:openTemplateDialog'),
  loadSalaryTemplate: (filePath) => ipcRenderer.invoke('payroll:loadTemplate', filePath),
  openEditedPayrollDialog: () => ipcRenderer.invoke('payroll:openEditedDialog'),
  loadEditedPayroll: (filePath) => ipcRenderer.invoke('payroll:loadEdited', filePath),
  exportPayrollWorkbook: (payload) => ipcRenderer.invoke('payroll:exportWorkbook', payload),
  openPath: (targetPath) => ipcRenderer.invoke('shell:openPath', targetPath),
};

contextBridge.exposeInMainWorld('api', api);
