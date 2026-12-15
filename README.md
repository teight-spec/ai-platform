# 共享 AI 平台（雏形）

[![License: MIT](https://img.shields.io/badge/License-MIT-2f6f4f?style=flat-square)](LICENSE)
[![CI](https://github.com/teight-spec/ai-platform/actions/workflows/ci.yml/badge.svg)](https://github.com/teight-spec/ai-platform/actions/workflows/ci.yml)

**多人共用的内网 AI 平台雏形**：用户按用户组登录，在断外网、按组隔离的沙箱终端里用 AI 处理文件、数据和文档；所有上游大模型调用都经过自研费用闸门 `cost-gate` 计费、限额与审计。

> 这是一个可以自己部署的原型，不是公有云 SaaS，也不是开箱即用的成品：用户组、终端和模型连接都是示例配置，需要按自己的环境调整。

![共享 AI 平台数据流示意](docs/assets/architecture.svg)

*示意图：浏览器 → Open WebUI → cost-gate → 上游模型 / 按组隔离的终端，不是界面截图；管理页与终端界面截图待补。*

## 30 秒入口

- **先看架构**：上方示意图 + 下方「架构概览」
- **离线验证**：`python3 -B -m unittest discover -s cost-gate/tests -p 'test_*.py' -v`（不依赖外网 API，详见下方「本地测试与静态检查」）
- **自己部署**：见下方「快速开始」
- **许可证**：[MIT](LICENSE) 覆盖原创代码；运行时依赖（Open WebUI、Open Terminal、LibreOffice 等）不随仓库分发，保留各自许可

---

## 架构概览

```text
用户浏览器 (:8030)                         管理员 (:8031)
       │                                           │
       ▼                                           ▼
┌─────────────────┐    OpenAI 兼容接口     ┌──────────────────┐    HTTPS (唯一出网口)
│   Open WebUI    │ ─────────────────────▶ │    cost-gate     │ ─────────────────────▶ 上游模型 API
│ (账号/分组/对话) │ ◀── 预算与长对话过滤 ── │ (计价/限额/审计)  │
└────────┬────────┘                        └────────┬─────────┘
         │  internal 网络 (断外网 / 非 root / cap_drop: ALL)
         ├───────────────────┬───────────────────┬───────────────────┐
         ▼                   ▼                   ▼                   ▼
   ┌───────────┐       ┌───────────┐       ┌────────────┐
   │  term-a   │       │  term-b   │       │ term-admin │
   │  (A 组)    │       │  (B 组)    │       │ (管理员组)  │
   └─────┬─────┘       └─────┬─────┘       └─────┬──────┘
         ▼                   ▼                   ▼
   仅挂载本组共享目录      仅挂载本组共享目录      本组可写 + 其他组只读
```

## 核心组件与目录结构

| 目录 / 文件 | 职责说明 |
| :--- | :--- |
| `cost-gate/app.py` | 费用闸门服务（FastAPI + SQLite WAL）：按用户组 API 密钥鉴权、流式/非流式 Token 计价、月度预算硬拦截、单对话费用与单次输入上限、工具超长输出头尾截断、自检页、管理页与 CSV 审计导出 |
| `cost-gate/team_budget_filter.py` | Open WebUI 函数过滤器：对话顶部实时展示本组已用额度与单对话花费，长对话自动提示收尾 |
| `cost-gate/owui_setup.py` | Open WebUI 一键初始化与配置漂移检查：自动同步用户组、模型助手、系统提示词、斜杠快捷指令，并保存配置基线快照 |
| `terminal/term_guard.py` | 终端后台守护：自动终止超过 20 分钟的失控子进程树（保护终端主进程与交互式 Shell），定时清理 `/tmp` 过期临时文件 |
| `terminal/term_entry.sh` | 终端启动包装：先起守护，再交给 Open Terminal 原版入口 |
| `term-image/Dockerfile` | 办公增强版终端镜像定义（基于 Open Terminal 补装 LibreOffice/Poppler/ReportLab/xlrd/中文字体） |

## 快速开始

### 1. 环境配置

复制配置模板并填入上游模型 API 密钥、管理密码及各用户组随机内部密钥：

```bash
cp .env.example .env
```

必填项：
- `ZHIPU_API_KEY`：上游模型 API 密钥
- `GATE_ADMIN_PASSWORD` / `GATE_VIEWER_PASSWORD`：管理页管理员密码与只读查看密码
- `WEBUI_SECRET_KEY`、`TEAM_KEY_*`、`TERM_KEY_*`：替换为独立随机字符串（`cost-gate` 启动时会校验拒绝占位符与重复密钥）

### 2. 启动服务与一键初始化

1. 构建办公终端镜像 `ai-term-office:1.1`（见 `term-image/Dockerfile`），并放到部署机上。
2. 启动容器编排：
   ```bash
   docker compose up -d
   ```
3. 打开 `http://<服务器地址>:8030` 注册首个账号（自动成为 Open WebUI 管理员）。
4. 打开 `http://<服务器地址>:8031` 查看自检页，进入 `/admin` 点击「一键初始化」自动创建用户组、模型助手、过滤器与快捷指令，并生成配置基线。

本机模拟（不连上游模型）可以叠加 `docker-compose.local.yml`：`docker compose -f docker-compose.yml -f docker-compose.local.yml up -d`。

## 本地测试与静态检查

仓库包含 `cost-gate` 的离线单元与集成回归测试（仅读写临时目录，不依赖外网 API）：

```bash
# 费用闸门、预算过滤器与一键初始化基线测试
python3 -B -m unittest discover -s cost-gate/tests -p 'test_*.py' -v

# 代码与脚本语法检查
ruff check cost-gate terminal
bash -n terminal/term_entry.sh
```

## 许可证

原创代码与文档以 [MIT](LICENSE) 发布（© 2026 teight-spec）；运行时依赖（Open WebUI、Open Terminal、FastAPI、LibreOffice 等）通过镜像与包管理器安装，不随本仓库分发，许可归各自作者。
