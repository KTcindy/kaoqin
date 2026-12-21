# 飞书考勤与薪资结算桌面端工具

基于 **Electron + React + TypeScript + Tailwind CSS + ExcelJS** 构建的工程化桌面应用。

## 目录结构

```text
├── electron/
│   ├── main.ts                      # Electron 主进程（窗口、IPC、对话框）
│   ├── preload.ts                   # contextBridge 安全通信层
│   ├── types.ts                     # 核心领域类型定义（考勤与薪资预留接口）
│   └── services/
│       ├── attendanceParser.ts      # 飞书月度考勤 Excel 解析 & 白/夜班智能识别
│       └── attendanceExporter.ts    # ExcelJS 汇总报表 & 个人独立考勤表导出
├── src/
│   ├── App.tsx                      # 主布局与导航（考勤汇总 / 异常明细 / 薪资结算）
│   ├── types/                       # 前端类型定义
│   └── components/
│       ├── StatCards.tsx            # 核心统计卡片
│       ├── AttendanceTable.tsx      # 可排序考勤主表
│       ├── AbnormalPanel.tsx        # 异常明细筛选面板
│       ├── EmployeeDetailModal.tsx  # 员工每日打卡详情弹窗
│       └── PayrollPlaceholder.tsx   # 薪资结算模块预留入口
└── 启动考勤工作台.bat               # Windows 一键启动脚本
```

## 常用命令

```bash
npm run dev       # 启动开发模式（Vite 热更新 + Electron）
npm run typecheck # TypeScript 类型检查（前端 + 主进程）
npm run build     # 编译前端与 Electron 主进程
npm run start     # 构建并启动桌面应用
npm run pack      # 打包为免安装桌面目录（release/win-unpacked）
```

## 白班 / 夜班识别逻辑

1. 优先依据**工作日上班打卡时间**判断（`20:00 ~ 04:59` 判定为夜班，`05:00 ~ 19:59` 判定为白班），可准确识别考勤组未标注“夜班”的部门（如「游戏推广二部」）。
2. 无工作日打卡时，依次结合**考勤组名称关键词**、**休息打卡时间**与**同考勤组多数班次**进行兜底推断。

## 后续集成薪资结算建议

* 复用 `electron/types.ts` 中已预留的 `PayrollRuleConfig` 与 `EmployeeAttendance`。
* 在 `electron/services/` 下新增 `payrollCalculator.ts` 实现纯函数算薪引擎（底薪、夜班津贴、迟到/缺卡扣款、加班折算），并配合单元测试确保金额精确。
* 如需本地持久化员工薪资档案与历史结算单，可接入 `better-sqlite3` 或 Prisma SQLite。
