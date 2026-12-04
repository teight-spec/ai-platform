# AI 助手平台（部门版）

面向企业内网 NAS（群晖 DSM / Linux Docker）部署的多部门 AI 数据分析与文档汇报平台。员工通过浏览器按部门登录，在断外网、按部门隔离的沙箱终端中完成表格清洗、图表绘制、Excel 报表与同版对账周报 PDF 交付；全部上游大模型调用统一经过自研费用闸门（`cost-gate`）计费、限额与审计。

## 架构概览

```text
员工浏览器 (:8030)                         管理员 / 财务审计 (:8031)
       │                                           │
       ▼                                           ▼
┌─────────────────┐    OpenAI 兼容接口     ┌──────────────────┐    HTTPS (唯一出网口)
│   Open WebUI    │ ─────────────────────▶ │    cost-gate     │ ─────────────────────▶ 智谱 GLM API
│ (账号/分组/对话) │ ◀── 预算与长对话过滤 ── │ (计价/限额/基线)  │
└────────┬────────┘                        └────────┬─────────┘
         │  internal 网络 (断外网 / 非 root / cap_drop: ALL)
         ├───────────────────┬───────────────────┬───────────────────┐
         ▼                   ▼                   ▼                   ▼
   ┌───────────┐       ┌───────────┐       ┌───────────┐       ┌───────────┐
   │  term-zc  │       │  term-cw  │       │  term-yx  │       │  term-zb  │
   │  (资材部)  │       │  (财务部)  │       │  (营销部)  │       │  (总裁办)  │
   └─────┬─────┘       └─────┬─────┘       └─────┬─────┘       └─────┬─────┘
         ▼                   ▼                   ▼                   ▼
   仅挂载 AI资材        仅挂载 AI财务        仅挂载 AI营销      可写 AI总裁办 + 各部门只读
```

## 核心组件与目录结构

| 目录 / 文件 | 职责说明 |
| :--- | :--- |
| `cost-gate/app.py` | 费用闸门服务（FastAPI + SQLite WAL）：按部门 API 密钥鉴权、流式/非流式 Token 计价、月度预算硬拦截、单对话费用与单次输入上限、工具超长输出头尾截断、自检页、管理页、月度价值看板与 CSV 审计导出 |
| `cost-gate/dept_budget_filter.py` | Open WebUI 函数过滤器：对话顶部实时展示部门已用额度与单对话花费，长对话自动提示收尾并沉淀口径 |
| `cost-gate/owui_setup.py` | Open WebUI 一键初始化与配置漂移检查：自动同步部门权限组、模型助手、系统提示词、斜杠快捷指令，并保存配置基线快照 |
| `company/kit/` | 终端内置 Python 工具包：`peek.py`（大表结构与样本摘要）、`charts.py`（统一配色 200dpi 出图）、`tables.py`（统一版式与内部标注 Excel）、`runio.py` / `dept.py`（部门口径说明与可重跑配方回归）、`weekly.py` / `weekly_state.py`（补表对账、预审锁定与同版 PDF/Excel/回执原子交付） |
| `company/stamp_internal.py` | 交付件幂等内部水印标注（支持 `.xlsx` / `.xlsm` / `.docx` / `.pptx` / `.html` / `.pdf` 原子写回） |
| `company/office2pdf.py` | 并发隔离的用户配置目录调用 LibreOffice 无头导出 PDF |
| `company/term_guard.py` | 部门终端后台守护：自动终止超过 20 分钟的失控子进程树（保护终端主进程与交互式 Shell），定时清理 `/tmp` 过期临时文件 |
| `term-image/Dockerfile` | 办公增强版终端镜像定义（基于 Open Terminal 补装 LibreOffice/Poppler/ReportLab/xlrd/中文字体） |
| `docs/weekly-reconciliation-guide.md` | 数字周报入口。命令与缺数规则在 `weekly.py --help`，这里只保留同版目录和「回执不是签名」 |

## 快速开始

### 1. 环境配置

复制配置模板并填入智谱 API 密钥、管理密码及各部门随机内部密钥：

```bash
cp .env.example .env
```

必填项：
- `ZHIPU_API_KEY`：上游模型 API 密钥
- `GATE_ADMIN_PASSWORD` / `GATE_VIEWER_PASSWORD`：管理页管理员密码与只读查看密码
- `WEBUI_SECRET_KEY`、`DEPT_KEY_*`、`TERM_KEY_*`：替换为独立随机字符串（`cost-gate` 启动时会校验拒绝占位符与重复部门密钥）

### 2. 启动服务与一键初始化

1. 构建或导入办公终端镜像 `ai-term-office:1.1`（详见 `本机测试说明.txt`）。
2. 启动容器编排：
   ```bash
   docker compose up -d
   ```
3. 打开 `http://<NAS-IP>:8030` 注册首个账号（自动成为 Open WebUI 管理员）。
4. 打开 `http://<NAS-IP>:8031` 查看自检页，进入 `/admin` 点击「一键初始化」自动创建部门分组、模型助手、过滤器与快捷指令，并生成配置基线。

详细的 NAS 快照防误删、升级上线流程见 `README_先看我.txt` 与 `运维卡.txt`；Windows + Rancher Desktop 本机模拟模式联调见 `本机测试说明.txt`。

## 本地测试与静态检查

仓库包含 `cost-gate` 与 `company` 两套离线单元与集成回归测试（均仅读写临时目录，不依赖外网 API）：

```bash
# 费用闸门、预算过滤器与一键初始化基线测试
python3 -B -m unittest discover -s cost-gate/tests -p 'test_*.py' -v

# 公司工具包、内部标注、终端守护与周报对账交付测试
python3 -B -m unittest discover -s company/tests -p 'test_*.py' -v

# 代码与脚本语法检查
ruff check cost-gate company/kit company/tests company/init_folders.py company/office2pdf.py company/stamp_internal.py company/term_guard.py
sh -n company/selfcheck.sh && bash -n company/term_entry.sh
```

## 第三方技能与许可说明

`company/skills/` 下引用的开源文档处理技能及其许可证详见 [`company/skills/来源与许可.md`](company/skills/来源与许可.md)。
