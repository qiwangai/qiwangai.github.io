# 护士文书助手 MVP

一个可本地运行、也可部署到公网 Web Service 的最小版本：登录/科室选择、聊天式收集信息、生成护理文书草稿、导出 Word 和 PDF。

## 功能

- 简单登录和科室选择
- 聊天式输入文书需求
- 自动生成护理计划、护理总结、质控整改、交班记录等草稿
- 支持 Word `.docx` 导出
- 支持 PDF 导出
- 可选接入 Gemini 免费 API 或 OpenAI API；没有 API Key 时使用本地规则模板生成

## 启动

在项目根目录运行：

```bash
python3 nurse_doc_assistant/app.py
```

然后打开：

```text
http://127.0.0.1:8765
```

如果要优先接入 Gemini 免费 API：

1. 打开 https://aistudio.google.com/app/apikey
2. 登录 Google 账号
3. 创建 API Key
4. 启动时配置环境变量：

```bash
export GEMINI_API_KEY="你的 Gemini API Key"
export GEMINI_MODEL="gemini-3.5-flash"
python3 nurse_doc_assistant/app.py
```

也可以复制 `.env.example` 为 `.env`，把 Key 放在 `.env` 里。`.env` 已被 git 忽略，不会作为源码提交：

```bash
GEMINI_API_KEY="你的 Gemini API Key"
GEMINI_MODEL="gemini-3.5-flash"
```

如果要接入 OpenAI API：

```bash
export OPENAI_API_KEY="你的 API Key"
export OPENAI_MODEL="gpt-4.1-mini"
python3 nurse_doc_assistant/app.py
```

优先级：`GEMINI_API_KEY` -> `OPENAI_API_KEY` -> 本地演示规则。

## 公网部署

GitHub Pages 不能运行 Python 后端。如果要让别人也能使用 Gemini 生成、Word/PDF 导出，请部署到 Render/Railway/Fly.io 这类 Web Service。

本仓库已提供 Render 配置：仓库根目录的 `render.yaml` 会把 `nurse_doc_assistant` 作为 Python Web Service 部署。

详细步骤见 [DEPLOY.md](./DEPLOY.md)。

## 医疗数据提醒

MVP 默认不做真实身份认证、权限控制、审计日志和患者隐私脱敏。真实医院场景上线前，应增加：

- 用户权限和科室权限
- 患者信息脱敏
- 操作审计日志
- 数据加密和备份
- 文书审核流程
- 医院合规要求确认
