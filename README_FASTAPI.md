# 组合净值与策略回测 FastAPI 部署版

这个目录现在可以作为一个标准 Python Web App 部署。核心分析逻辑仍在 `perform_display.py`，FastAPI 入口是 `app.py`。

## 本地运行

```powershell
cd D:\vscode\pandas\量化\工作代码
D:\vscode\.venv\Scripts\python.exe -m pip install -r requirements.txt
D:\vscode\.venv\Scripts\python.exe -m uvicorn app:app --host 0.0.0.0 --port 8501
```

打开：

```text
http://127.0.0.1:8501
```

## Render 部署

把整个项目推到 GitHub 后，在 Render 新建 Web Service。

推荐配置：

```text
Root Directory: pandas/量化/工作代码
Build Command: pip install -r requirements.txt
Start Command: uvicorn app:app --host 0.0.0.0 --port $PORT
```

也可以使用本目录的 `render.yaml` 创建 Blueprint。

## Railway 部署

在 Railway 项目中把根目录设为：

```text
pandas/量化/工作代码
```

启动命令：

```text
uvicorn app:app --host 0.0.0.0 --port $PORT
```

## API

前端仍然调用：

```text
POST /api/analyze
```

接口兼容两种请求：

- `application/json`：沿用当前前端的 base64 文件上传方式。
- `multipart/form-data`：字段为 `file`、可选 `strategyFile`、`options` JSON 字符串。

## 注意

- 页面不会保存 Tushare Token，但部署到公网后，用户上传的文件和 Token 会发到服务器内存中处理。
- 公开给多人使用前，建议再加登录鉴权、HTTPS 域名、请求限流和更严格的上传大小限制。
