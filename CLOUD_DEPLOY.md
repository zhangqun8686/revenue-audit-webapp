# 营收审计底稿 Web 应用 — 云端部署指南

## 方案 A：公网隧道（立即可用，每 60 分钟需重启）

双击 `webapp\start_public.bat`，自动获取公网地址。把地址发给同事即可。

⚠ 免费隧道每次 60 分钟有效期，过期重新双击即可。
⚠ 你的电脑需要保持开机。

---

## 方案 B：Render.com 免费云部署（推荐，24×7 运行）

Render 提供每月 750 小时免费额度，足够团队使用。

### 步骤

1. **注册** [Render.com](https://render.com)（用 GitHub 账号即可）

2. **将项目上传到 GitHub**：
   ```bash
   cd E:\workbuddyfiles\2026-06-24-18-54-18\revenue-audit-webapp
   git init
   git add .
   git commit -m "营收审计底稿 Web 应用"
   # 在 GitHub 创建仓库后：
   git remote add origin https://github.com/你的用户名/revenue-audit.git
   git push -u origin main
   ```

3. **在 Render 创建 Web Service**：
   - Dashboard → New → Web Service
   - 连接 GitHub 仓库
   - Name: `revenue-audit`
   - Region: Singapore
   - Build Command: `pip install -r requirements.txt`
   - Start Command: `gunicorn --bind 0.0.0.0:10000 --workers 2 --timeout 120 --chdir webapp server:app`
   - Plan: Free

4. **等待部署完成**（约 3-5 分钟），获得 `https://revenue-audit.onrender.com` 地址

---

## 方案 C：Docker 自行部署

```bash
cd E:\workbuddyfiles\2026-06-24-18-54-18\revenue-audit-webapp
docker build -t revenue-audit .
docker run -d -p 8091:8091 revenue-audit
```

---

## 方案 D：PythonAnywhere 免费部署

1. 注册 [PythonAnywhere.com](https://www.pythonanywhere.com)
2. 上传项目文件到 `/home/你的用户名/revenue-audit/`
3. 在 Web 选项卡创建新 Web App → Flask → Python 3.11
4. 修改 WSGI 配置文件指向 `server:app`
5. 在 Bash Console 安装依赖：`pip install -r requirements.txt`

---

## 注意事项

- **文件存储**：免费云服务通常有磁盘限制，上传的 Excel 文件建议定期清理
- **超时**：大型底稿生成可能较慢，gunicorn timeout 已设为 120 秒
- **安全性**：建议添加简单的账号密码认证（后续可扩展）
