import sys
import os

# ============================================================
# PythonAnywhere WSGI 配置
# 使用说明: 将此文件内容粘贴到 PythonAnywhere Web 面板的
# WSGI configuration file 编辑器中（替换原有内容）
# ============================================================

# 你的 PythonAnywhere 用户名（注册时填的那个）
USERNAME = "BJ10556"

# 项目路径
project_home = f"/home/{USERNAME}/revenue-audit-webapp/webapp"

if project_home not in sys.path:
    sys.path.insert(0, project_home)

# 添加脚本子目录
sys.path.insert(0, os.path.join(project_home, "scripts"))
sys.path.insert(0, os.path.join(project_home, "scripts", "utils"))
sys.path.insert(0, os.path.join(project_home, "scripts", "wrappers"))
sys.path.insert(0, os.path.join(project_home, "scripts", "skills"))

# 导入 Flask 应用（PythonAnywhere 需要名为 "application" 的变量）
from server import app as application
