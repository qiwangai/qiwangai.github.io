# 公网部署说明

GitHub Pages 只能托管静态页面，不能运行这个项目的 Python 后端。要让别人也能使用 Gemini 生成、Word/PDF 导出，需要把 `nurse_doc_assistant` 部署成公网 Web Service。

## Render 部署

1. 打开 https://render.com
2. 使用 GitHub 登录
3. New -> Blueprint
4. 选择仓库 `qiwangai/qiwangai.github.io`
5. Render 会读取仓库根目录的 `render.yaml`
6. 在环境变量里填：

```text
GEMINI_API_KEY=你的 Gemini API Key
GEMINI_MODEL=gemini-3.5-flash
```

7. 部署完成后，Render 会给一个公网地址，类似：

```text
https://nurse-doc-assistant.onrender.com
```

本项目当前公网应用地址：

```text
https://nurse-doc-assistant.onrender.com
```

这个地址就是别人可以使用的完整应用地址，包含：

- 登录/科室选择
- Gemini AI 文书生成
- Word 下载
- PDF 下载

## 本地启动

```bash
python3 nurse_doc_assistant/app.py
```

## 生产环境提醒

正式医院使用前应增加真实登录、权限、审计日志、数据加密、患者隐私脱敏和文书审核流程。
