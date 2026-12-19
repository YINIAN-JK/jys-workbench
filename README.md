# 匠艺诗 · 圆弧接单工作台（ARC SYSTEM）

面向全屋定制圆弧 / 异形板加工厂的本地接单、核价与下单工作台：Python 标准库 HTTP 服务 + SQLite + 原生 JS 单页前端，一条命令启动，浏览器即用。

![界面预览](界面预览.png)

## 在线版（云端共享）

- 访问链接：<https://jys-arc-system.app.workbuddy.host/?sharecode=63WEPQBZOT&code=jys2026>
  （链接已带访问码 `jys2026`，整条转发即可；只打开域名会提示“链接不完整”）
- 本地版启动后访问：<http://127.0.0.1:8765/>
- 本地快捷方式：`匠艺诗圆弧系统-网络版.url`

## 功能

| 模块 | 说明 |
|---|---|
| 接单台 | 文本描述、图片 OCR、Excel 表格三种订单录入方式；实时解析规格（高×宽×深×R）、数量、颜色；按阶梯价自动核价 |
| 核价器 | 多行多件；双 R（×2）、齐边（×1.5）、封边（默认 50 元/个，可逐行改价）、加固（≤1m 70 / >1m 140）、木架 60、开料 20 单独成行 |
| 订单管理 | 自动编号 `0MMDD-N`（如 `01218-1`），记录客户 / 终端 / 渠道 / 收款 / 到厂日期；一键导出双 Sheet Excel（报价单 + 生产单） |
| 客户定价 | 按客户覆盖阶梯单价矩阵（R 档 × 高度档），标黄显示专属档；支持「价格方案」共用（如青白江价） |
| 规则配置 | R 档 × 高度档阶梯报价表（按个 / 按米）在线增删改；R≥150 停产拦截等规则 |
| 单据设置 | 报价单 / 生产单标题、底部条款、下料公式只读说明 |
| 操作日志 | 接单、改价、删除等关键操作留痕 |
| 输出设置 | 自选 Excel 输出目录，按 `YYYY-MM` 分月 |

**下料公式**（π = 3.14，向下取整到 mm）：

- 单 R：展开长 = 宽 + 深 + R×3.14/2 − R×2
- 双 R：展开长 = 宽 + 宽2 + 深 + (R×3.14/2 − R×2) + (R2×3.14/2 − R2×2)
- 下料尺寸 = 高 × 展开长

## 快速开始

**Windows 一键启动**：双击 `start.bat`。脚本会自动寻找本机 Python、缺 `openpyxl` 时自动 `pip install`，并通过 `pythonw` 后台启动、自动打开浏览器。

**命令行启动**：

```bash
pip install -r requirements.txt
python server.py --open
# 打开 http://127.0.0.1:8765/
```

其他常用参数：`--port 8765`、`--host 0.0.0.0`（局域网共享）、`--selftest`（自检）、`--ocr-test 图片路径`（测试 OCR）。

## 依赖

| 依赖 | 是否必需 | 用途 |
|---|---|---|
| Python 3.10+ | 必需 | 运行服务端（仅用标准库 `http.server` / `sqlite3` / `threading`） |
| `openpyxl` | 必需 | 读写 Excel 订单与导出报价单 / 生产单 |
| `rapidocr-onnxruntime` | 可选 | 图片订单 OCR 识别；未安装时文本 / Excel 导入不受影响 |
| WorkBuddy 云服务 SDK（`web/vendor/`） | 可选 | 表格大模型识别（匿名模式）；不通时自动回退本地规则解析 |

## 目录结构

```
.
├── start.bat              # Windows 一键启动（pythonw 后台 + 自动开浏览器）
├── server.py              # 本地服务端：HTTP API、计价、Excel 生成、SQLite
├── ocr_parser.py          # 订单解析：文本 / Excel / 图片 OCR / 表格识别
├── requirements.txt
├── data/
│   └── workbench.db       # SQLite 数据库（设置、客户、价格方案、订单、日志）
├── web/
│   ├── index.html         # 单页应用壳
│   ├── app.js             # 前端逻辑（接单台 / 核价器 / 订单 / 客户定价 / 规则 / 单据 / 日志）
│   ├── style.css          # 基础样式
│   ├── theme.css          # 主题皮肤（深空蓝 + 琥珀 / 青色点缀）
│   └── vendor/workbuddy-cloud-sdk.js
├── 订单输出/              # Excel 输出目录（运行时生成，不入库）
└── 界面预览.png
```

## 数据与隐私

- 所有数据保存在本机：`data/workbench.db`（SQLite）与 `订单输出/` 下的 Excel 文件，不上传任何服务器（表格大模型识别功能除外，可关闭 / 不使用）。
- **`data/workbench.db` 内含本厂 87 位历史客户、阶梯报价与示例订单等经营数据；`server.py` 的 `SEED_CUSTOMERS` 也内置了客户名单。本仓库建议保持 Private（私有）。** 如需公开，请先清空数据库并移除种子客户名单。
- 云端团队共享访问码通过环境变量 `JYS_ACCESS_CODE` 或程序目录下的 `access_code.txt` 启用，该文件不入库。

## 说明

- 打包版单文件 exe（PyInstaller，约 126 MB）超过 GitHub 单文件 100 MB 限制，未入库；可在本机用 PyInstaller 自行打包。
- 局域网共享：`python server.py --host 0.0.0.0 --port 8765`，同网段设备访问 `http://<本机IP>:8765/`。
