import { app, BrowserWindow, dialog, ipcMain, shell } from 'electron';
import fs from 'fs';
import path from 'path';
import { loadAttendanceExcel } from './services/attendanceParser';
import {
  exportAllIndividuals,
  exportIndividualWorkbook,
  exportSummaryWorkbook,
} from './services/attendanceExporter';
import {
  exportPayrollWorkbook,
  loadEditedPayrollExcel,
  loadSalaryTemplateExcel,
} from './services/payrollService';
import type { AttendanceWorkbookData, EmployeeAttendance, PayrollRow } from './types';

let mainWindow: BrowserWindow | null = null;
let cachedData: AttendanceWorkbookData | null = null;

function getDefaultExcelDir(): string {
  if (!app.isPackaged) {
    return path.resolve(__dirname, '..');
  }
  // macOS 打包后 exe 位于 .app/Contents/MacOS 内，默认定位到用户桌面更合理
  if (process.platform === 'darwin') {
    return app.getPath('desktop');
  }
  return path.dirname(app.getPath('exe'));
}

function findDefaultExcelFile(): string | null {
  const dir = getDefaultExcelDir();
  if (!fs.existsSync(dir)) return null;
  const files = fs
    .readdirSync(dir)
    .filter(
      (f) =>
        f.toLowerCase().endsWith('.xlsx') &&
        !f.startsWith('~$') &&
        !f.startsWith('考勤汇总导出_') &&
        !f.startsWith('个人考勤_') &&
        !f.includes('工资结算'),
    )
    .sort();
  return files.length > 0 ? path.join(dir, files[0]) : null;
}

function findDefaultSalaryTemplateFile(): string | null {
  const dir = getDefaultExcelDir();
  if (!fs.existsSync(dir)) return null;
  const files = fs
    .readdirSync(dir)
    .filter(
      (f) =>
        f.toLowerCase().endsWith('.xlsx') &&
        !f.startsWith('~$') &&
        f.includes('工资结算') &&
        !f.startsWith('工资结算导出_'),
    )
    .sort();
  return files.length > 0 ? path.join(dir, files[0]) : null;
}

function createWindow(): void {
  mainWindow = new BrowserWindow({
    width: 1320,
    height: 820,
    minWidth: 1040,
    minHeight: 660,
    title: '飞书考勤与薪资结算工具',
    backgroundColor: '#f8fafc',
    autoHideMenuBar: true,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
    },
  });

  const devUrl = process.env.VITE_DEV_SERVER_URL;
  if (devUrl) {
    mainWindow.loadURL(devUrl);
  } else {
    mainWindow.loadFile(path.join(__dirname, '../dist/index.html'));
  }

  mainWindow.on('closed', () => {
    mainWindow = null;
  });
}

function registerIpcHandlers(): void {
  ipcMain.handle('attendance:getDefaultFile', async () => {
    return findDefaultExcelFile();
  });

  ipcMain.handle('attendance:openFileDialog', async () => {
    const win = mainWindow ?? BrowserWindow.getFocusedWindow();
    const res = await dialog.showOpenDialog(win!, {
      title: '选择飞书月度考勤汇总 Excel',
      defaultPath: getDefaultExcelDir(),
      properties: ['openFile'],
      filters: [{ name: 'Excel 文件', extensions: ['xlsx'] }],
    });
    if (res.canceled || res.filePaths.length === 0) return null;
    return res.filePaths[0];
  });

  ipcMain.handle('attendance:loadFile', async (_event, filePath: string) => {
    const data = await loadAttendanceExcel(filePath);
    cachedData = data;
    return data;
  });

  ipcMain.handle(
    'attendance:exportSummary',
    async (_event, payload: { employeeRowIndexes: number[]; shiftTag: string }) => {
      if (!cachedData) throw new Error('尚未加载考勤数据');
      const idSet = new Set(payload.employeeRowIndexes);
      const selected = cachedData.employees.filter((e) => idSet.has(e.rowIndex));
      if (selected.length === 0) throw new Error('当前筛选结果为空，无法导出');

      const suffix = payload.shiftTag && payload.shiftTag !== '全部' ? `_${payload.shiftTag}` : '';
      const defaultName = `考勤汇总导出_${cachedData.monthLabel}${suffix}.xlsx`;
      const win = mainWindow ?? BrowserWindow.getFocusedWindow();
      const res = await dialog.showSaveDialog(win!, {
        title: '导出考勤汇总 Excel',
        defaultPath: path.join(path.dirname(cachedData.sourcePath), defaultName),
        filters: [{ name: 'Excel 文件', extensions: ['xlsx'] }],
      });
      if (res.canceled || !res.filePath) return null;

      await exportSummaryWorkbook(cachedData, selected, res.filePath);
      return { path: res.filePath, count: selected.length };
    },
  );

  ipcMain.handle(
    'attendance:exportIndividual',
    async (_event, payload: { rowIndex: number }) => {
      if (!cachedData) throw new Error('尚未加载考勤数据');
      const emp: EmployeeAttendance | undefined = cachedData.employees.find(
        (e) => e.rowIndex === payload.rowIndex,
      );
      if (!emp) throw new Error('未找到对应员工');

      const win = mainWindow ?? BrowserWindow.getFocusedWindow();
      const res = await dialog.showSaveDialog(win!, {
        title: `导出 ${emp.name} 个人考勤表`,
        defaultPath: path.join(
          path.dirname(cachedData.sourcePath),
          `${emp.name}_${cachedData.monthLabel}_考勤.xlsx`,
        ),
        filters: [{ name: 'Excel 文件', extensions: ['xlsx'] }],
      });
      if (res.canceled || !res.filePath) return null;

      await exportIndividualWorkbook(cachedData, emp, res.filePath);
      return { path: res.filePath };
    },
  );

  ipcMain.handle(
    'attendance:exportAllIndividuals',
    async (_event, payload: { employeeRowIndexes: number[]; groupByShift: boolean }) => {
      if (!cachedData) throw new Error('尚未加载考勤数据');
      const idSet = new Set(payload.employeeRowIndexes);
      const selected = cachedData.employees.filter((e) => idSet.has(e.rowIndex));
      if (selected.length === 0) throw new Error('当前筛选结果为空，无法导出');

      const defaultDir = path.join(
        path.dirname(cachedData.sourcePath),
        `个人考勤_${cachedData.monthLabel}`,
      );
      const win = mainWindow ?? BrowserWindow.getFocusedWindow();
      const res = await dialog.showOpenDialog(win!, {
        title: '选择保存个人考勤表的文件夹',
        defaultPath: fs.existsSync(defaultDir) ? defaultDir : path.dirname(cachedData.sourcePath),
        properties: ['openDirectory', 'createDirectory'],
      });
      if (res.canceled || res.filePaths.length === 0) return null;

      const outDir = res.filePaths[0];
      const files = await exportAllIndividuals(cachedData, selected, outDir, payload.groupByShift);
      return { dir: outDir, count: files.length };
    },
  );

  ipcMain.handle('shell:openPath', async (_event, targetPath: string) => {
    if (fs.existsSync(targetPath)) {
      const stat = fs.statSync(targetPath);
      if (stat.isDirectory()) {
        await shell.openPath(targetPath);
      } else {
        shell.showItemInFolder(targetPath);
      }
    }
  });

  // 薪资结算模板与导出
  ipcMain.handle('payroll:getDefaultTemplate', async () => {
    return findDefaultSalaryTemplateFile();
  });

  ipcMain.handle('payroll:openTemplateDialog', async () => {
    const win = mainWindow ?? BrowserWindow.getFocusedWindow();
    const res = await dialog.showOpenDialog(win!, {
      title: '选择工资结算模板 Excel',
      defaultPath: getDefaultExcelDir(),
      properties: ['openFile'],
      filters: [{ name: 'Excel 文件', extensions: ['xlsx'] }],
    });
    if (res.canceled || res.filePaths.length === 0) return null;
    return res.filePaths[0];
  });

  ipcMain.handle('payroll:loadTemplate', async (_event, filePath: string) => {
    const rows = await loadSalaryTemplateExcel(filePath);
    return { filePath, fileName: path.basename(filePath), rows };
  });

  ipcMain.handle('payroll:openEditedDialog', async () => {
    const win = mainWindow ?? BrowserWindow.getFocusedWindow();
    const res = await dialog.showOpenDialog(win!, {
      title: '导入已编辑的工资结算表 Excel（完整保留手工修改值）',
      defaultPath: getDefaultExcelDir(),
      properties: ['openFile'],
      filters: [{ name: 'Excel 文件', extensions: ['xlsx'] }],
    });
    if (res.canceled || res.filePaths.length === 0) return null;
    return res.filePaths[0];
  });

  ipcMain.handle('payroll:loadEdited', async (_event, filePath: string) => {
    const result = await loadEditedPayrollExcel(filePath);
    return { filePath, fileName: path.basename(filePath), ...result };
  });

  ipcMain.handle(
    'payroll:exportWorkbook',
    async (_event, payload: { monthLabel: string; rows: PayrollRow[] }) => {
      const defaultName = `工资结算导出_${payload.monthLabel}.xlsx`;
      const defaultDir = cachedData ? path.dirname(cachedData.sourcePath) : getDefaultExcelDir();
      const win = mainWindow ?? BrowserWindow.getFocusedWindow();
      const res = await dialog.showSaveDialog(win!, {
        title: '导出工资结算表 Excel',
        defaultPath: path.join(defaultDir, defaultName),
        filters: [{ name: 'Excel 文件', extensions: ['xlsx'] }],
      });
      if (res.canceled || !res.filePath) return null;
      await exportPayrollWorkbook(payload.monthLabel, payload.rows, res.filePath);
      return { path: res.filePath, count: payload.rows.length };
    },
  );
}

app.whenReady().then(() => {
  registerIpcHandlers();
  createWindow();

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});
