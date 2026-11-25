# 报销发票扫码查重与 Excel 导出工具（单文件 H5 · 腾讯云 CloudBase 云函数 + PostgreSQL）

## 1. 目标与使用场景
- **核心用途**：财务报销发票数量多，在手机端通过扫发票左上角二维码，自动解析发票信息、持久化入库、实时查重防漏/防重，并支持一键导出 `.xlsx` Excel 表格。
- **目标设备与形态**：
  - 主要在 **苹果 iPhone**（Safari 浏览器及「添加到主屏幕」后的 PWA 桌面图标）上使用，同时兼容安卓/桌面浏览器。
  - **交付形态**：尽量收敛为**单个 `index.html` 文件**（通过 CDN 引入依赖），上传到腾讯云开发「静态网站托管」获得 `https://` 地址。
- **后端架构（本期采用云函数中转，禁止前端直连库）**：
  ```
  iPhone H5  --callFunction-->  云函数 invoicesApi  --pg Pool-->  PostgreSQL public.invoices
  ```
  - 前端只持有：`ENV_ID` +（可选）Publishable Key / 匿名登录，用于调用云函数。
  - **数据库 Host / 账号 / 密码 / API Key 只放在云函数环境变量**，绝不写入 `index.html`。
  - 表名：`public.invoices`。

- **权限模型（共享账本 + 简易门禁）**：
  - 多人共用同一张报销清单。
  - 云函数入口校验固定口令：前端配置 `APP_SECRET`，每次 `callFunction` 带上；云函数与环境变量 `APP_SECRET` 比对，不对则直接拒绝。链接外泄时至少多一道口令（仍非企业级鉴权；后续可换账号登录）。

## 2. 数据库表结构约定（`public.invoices`）
请严格对齐以下字段命名与类型（不要擅自改名）：
- `id`: `uuid`（数据库默认生成）
- `invoice_no`: `text`（`not null`，发票号码：20 位全电票或 8 位传统票）
- `invoice_code`: `text`（`not null`，默认 `''`；发票代码，全电票通常为空字符串 `''`）
- `amount`: `numeric(12, 2)`（二维码第 5 段金额原值；**传统票多为不含税金额，数电票多为价税合计**，前端展示时标注「二维码金额」即可，勿擅自换算）
- `invoice_date`: `text`（开票日期，如 `YYYYMMDD`）
- `invoice_type`: `text`（建议有；二维码第 2 段种类代码，如 `10`/`04`/`01`/`20`/`21` 等）
- `raw_code`: `text`（发票二维码原始字符串）
- `created_at`: `timestamptz`（数据库默认 `now()`）

**查重唯一约束（必须）**：
- 复合唯一：`UNIQUE (invoice_code, invoice_no)`。
- 不要只用 `invoice_no` 唯一。

**库侧权限（云函数直连模式）**：
1. 为云函数单独建/使用业务库账号（控制台「PostgreSQL 连接信息」），**最小权限**：对本表 `SELECT/INSERT/DELETE`。
2. 连接信息写入云函数环境变量，不进前端、不进 git。
3. 前端**不再**需要给 `anon` 开表读写；可关掉对 `anon` 的表 GRANT，降低泄露面。
4. **切勿**把库密码、`service_role` / 管理端 API Key 写进前端。

## 2.1 云函数约定（`invoicesApi`）

### 部署步骤（控制台）
1. 云开发控制台 → **云函数** → 新建 Node.js 函数，名称固定：`invoicesApi`。
2. 安装依赖：`pg`（`package.json` 中声明，部署时安装）。
3. 配置环境变量（以控制台实际字段为准）：
   - `PGHOST` / `PGPORT` / `PGDATABASE` / `PGUSER` / `PGPASSWORD`
   - `APP_SECRET`：与前端配置相同的简易口令
   - 可选：`PGPOOL_MAX=3`（serverless 连接池宜小）
4. 超时建议 ≥ 10s；同地域访问数据库优先内网地址。
5. 允许客户端调用该函数（按控制台「函数权限 / 安全规则」放开登录用户或匿名调用；前端仍须带 `APP_SECRET`）。

### 统一入参 / 出参
前端：
```js
const { result } = await app.callFunction({
  name: 'invoicesApi',
  data: { action, secret, payload },
});
// result: { ok: true, data } | { ok: false, code, message, data? }
```

| `action` | `payload` | 行为 |
| --- | --- | --- |
| `list` | `{ q?: string }` 可选搜索 | 按 `created_at desc` 返回列表 |
| `create` | 发票字段（见解析结果） | 插入；唯一冲突返回 `code: 'DUPLICATE'` 且 `data` 为已存在行（含 `created_at`） |
| `remove` | `{ id }` | 按主键删除 |

云函数伪代码要点：
```js
// 模块顶层建 Pool，复用实例，勿每次请求 new Pool
const pool = new pg.Pool({
  host: process.env.PGHOST,
  port: Number(process.env.PGPORT || 5432),
  database: process.env.PGDATABASE,
  user: process.env.PGUSER,
  password: process.env.PGPASSWORD,
  ssl: { rejectUnauthorized: false },
  max: Number(process.env.PGPOOL_MAX || 3),
});

exports.main = async (event) => {
  if (event.secret !== process.env.APP_SECRET) {
    return { ok: false, code: 'UNAUTHORIZED', message: '口令错误' };
  }
  // action 分支；SQL 一律 $1/$2 占位符，禁止拼接
  // create：捕获 unique_violation(23505) → SELECT 已有行 → DUPLICATE
};
```

> 官方参考：[Node.js 与云函数访问 PostgreSQL](https://docs.cloudbase.net/database/postgresql/nodejs-cloud-function)、[callFunction](https://docs.cloudbase.net/api-reference/webv3/functions)

## 2.2 前端 CloudBase 接入约定（钉死）
使用 `@cloudbase/js-sdk` 仅用于 **鉴权 + `callFunction`**，**禁止** `app.rdb()` / `app.database()` 直接操作 `invoices`。

```js
const CONFIG = {
  ENV_ID: 'your-env-id',
  ACCESS_KEY: 'your-publishable-key', // 或改用匿名登录
  REGION: 'ap-shanghai',
  APP_SECRET: 'change-me',           // 与云函数环境变量一致；勿提交真实口令到公开仓库
  FUNCTION_NAME: 'invoicesApi',
};

const app = cloudbase.init({
  env: CONFIG.ENV_ID,
  region: CONFIG.REGION,
  accessKey: CONFIG.ACCESS_KEY,
});
// 若不用 Publishable Key：await app.auth.signInAnonymously();

async function api(action, payload = {}) {
  const { result } = await app.callFunction({
    name: CONFIG.FUNCTION_NAME,
    data: { action, secret: CONFIG.APP_SECRET, payload },
  });
  return result;
}
```

仓库交付物建议：
- `index.html`：单文件 H5
- `cloudfunctions/invoicesApi/`：`index.js` + `package.json`（依赖 `pg`）
- 根目录 `README` 或本文件中的上线步骤

## 3. 发票二维码解析规则
国家税务总局标准增值税发票（含数电票）二维码通常为英文逗号 `,` 分隔的字符串，例如：
`01,10,032002300111,12345678,100.00,20261125,校验码,随机码`

字段含义（下标从 0）：
| 下标 | 含义 | 说明 |
| --- | --- | --- |
| `parts[0]` | 版本/系列标识 | 通常为 `01` |
| `parts[1]` | 发票种类代码 | 如 `10` 电子普票、`04` 普票、`01` 专票、数电相关如 `20`/`21`/`32` 等 |
| `parts[2]` | 发票代码 | 全电票常为空 |
| `parts[3]` | 发票号码 | 必填；传统约 8 位，全电约 20 位 |
| `parts[4]` | 金额 | 见上文「二维码金额」语义 |
| `parts[5]` | 开票日期 | `YYYYMMDD` |
| `parts[6+]` | 校验码/随机段等 | 可不入库 |

解析要求（**在前端完成**，云函数再做一遍字段校验更佳）：
1. 去除首尾空白后按 `,` 拆分；允许末尾空段，但有效段至少到 `parts[5]`（长度 ≥ 6）。
2. 校验：`parts[0] === '01'`、`parts[3]` 非空、金额 `Number.isFinite`；非法则提示音 + 状态栏，**不调用** `create`。
3. 提取字段：
   - `invoice_type`: `(parts[1] || '').trim()`
   - `invoice_code`: `(parts[2] || '').trim()`（空则 `''`）
   - `invoice_no`: `(parts[3] || '').trim()`
   - `amount`: `Number(parts[4])` + `Number.isFinite`；**禁止** `Number(x) || 0`
   - `invoice_date`: `(parts[5] || '').trim()`
   - `raw_code`: 原始字符串

## 4. 核心功能与交互细节

### 4.1 连续摄像头扫码与防连扫锁
- 使用 `html5-qrcode`，后置摄像头 `facingMode: "environment"`。
- **防抖/冷却锁**：同一二维码 `2500ms` 内或 `create` 请求进行中，不得重复触发。
- 一键开/停摄像头；展示总张数与累计金额。

### 4.2 实时查重与声光反馈（重点适配 iPhone）
- iPhone 无震动：靠声音 + 视觉；在点击「开启扫码」时 `AudioContext.resume()`。
- **成功**：`api('create', …)` 返回 `ok` → 清脆提示音 + 绿色横幅 + 列表顶部插入。
- **重复**：
  - 前端列表已有 `(invoice_code, invoice_no)` 则直接警报，可不请求。
  - 或云函数返回 `code: 'DUPLICATE'`（已附带已存在行的 `created_at`）→ 低沉警报 + 红色横幅展示号码与此前录入时间。
  - **不必**再靠前端二次查库；查重与「取旧记录」都在云函数 `create` 内完成。

### 4.3 记录列表、误扫删除与 Excel 导出
- 进入页面 / 下拉刷新：`api('list')`。
- 删除：二次确认后 `api('remove', { id })`。
- Excel：前端 SheetJS 生成；列含序号、发票号码、发票代码、金额、开票日期、扫码时间（可选种类）。
- **iOS 导出降级**：用户手势内生成 Blob → `<a download>` → 失败则打开 Blob URL / 系统分享；无数据勿空导出。

### 4.4 iPhone PWA 体验优化
- `viewport-fit=cover`、安全区、`apple-mobile-web-app-capable` / title；可补 `manifest` 与图标。
- 大按钮、防双击缩放、列表滚动流畅。

## 5. 输出要求给 Cursor 的指令
请按以下步骤完成：
1. 生成 `cloudfunctions/invoicesApi/index.js` + `package.json`（`pg`），实现 `list` / `create` / `remove` + `APP_SECRET` 校验 + 唯一冲突返回已存在行。
2. 生成单文件 `index.html`：扫码 / 声光提示 / 列表 / 删除 / Excel；数据层只通过 `callFunction('invoicesApi')`，禁止前端直连库。
3. 顶部配置区：`ENV_ID` / `ACCESS_KEY` / `REGION` / `APP_SECRET` / `FUNCTION_NAME`；注释写明云函数环境变量与表结构约束。
4. 上线步骤：建表与唯一约束 → 配置云函数环境变量并部署 → 静态托管上传 `index.html` → 填好前端配置 → iPhone Safari 打开 → 添加到主屏幕 → 测扫码查重、删除、导出。
