#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
营收审计底稿 Web 后端
基于 Flask，提供 REST API 用于文件上传、数据解析、可比公司搜索和底稿生成。
端口: 8091 | 访问: http://localhost:8091
"""

import os
import sys
import json
import uuid
import shutil
import threading
import time
import re
import subprocess
from pathlib import Path
from datetime import datetime

# 添加脚本路径
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
SCRIPTS_DIR = os.path.join(SCRIPT_DIR, "scripts")
sys.path.insert(0, SCRIPTS_DIR)
sys.path.insert(0, os.path.join(SCRIPTS_DIR, "utils"))
sys.path.insert(0, os.path.join(SCRIPTS_DIR, "wrappers"))

# PythonAnywhere 兼容：不再使用绝对路径引用外部 skills
SKILLS_DIR = os.path.join(SCRIPTS_DIR, "skills")
sys.path.insert(0, SKILLS_DIR)

from flask import Flask, request, jsonify, send_from_directory, send_file

app = Flask(__name__, static_folder=SCRIPT_DIR, static_url_path="")

# 隧道兼容：添加 Bypass-Tunnel-Reminder 响应头，跳过 localtunnel 安全警告页
@app.after_request
def _add_tunnel_headers(response):
    response.headers["Bypass-Tunnel-Reminder"] = "true"
    return response

# ============================================================
# 数据目录
# ============================================================
DATA_DIR = os.path.join(SCRIPT_DIR, "data")
PROJECTS_DIR = os.path.join(DATA_DIR, "projects")
UPLOADS_DIR = os.path.join(DATA_DIR, "uploads")
RESULTS_DIR = os.path.join(DATA_DIR, "results")
TEMP_DIR = os.path.join(DATA_DIR, "temp")

for d in [DATA_DIR, PROJECTS_DIR, UPLOADS_DIR, RESULTS_DIR, TEMP_DIR]:
    os.makedirs(d, exist_ok=True)


# ============================================================
# 任务进度追踪
# ============================================================
TASK_STATUS = {}


def _init_task(project_id):
    TASK_STATUS[project_id] = {
        "status": "pending",
        "step": "init",
        "stepLabel": "准备中",
        "message": "",
        "progress": 0,
        "files": {},
        "cancelFlag": False,
    }


def _update_task(project_id, **kwargs):
    if project_id not in TASK_STATUS:
        _init_task(project_id)
    TASK_STATUS[project_id].update(kwargs)


def _is_cancelled(project_id):
    return TASK_STATUS.get(project_id, {}).get("cancelFlag", False)


# ============================================================
# 辅助函数
# ============================================================

def _get_project_path(project_id):
    return os.path.join(PROJECTS_DIR, f"{project_id}.json")


def _load_project(project_id):
    path = _get_project_path(project_id)
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    return None


def _save_project(project):
    path = _get_project_path(project["id"])
    with open(path, "w", encoding="utf-8") as f:
        json.dump(project, f, ensure_ascii=False, indent=2)


def _generate_id():
    return f"p_{uuid.uuid4().hex[:10]}"


def _get_upload_dir(project_id):
    d = os.path.join(UPLOADS_DIR, project_id)
    os.makedirs(d, exist_ok=True)
    return d


# ============================================================
# 静态页面
# ============================================================

@app.route("/")
def index():
    html_path = os.path.join(SCRIPT_DIR, "index.html")
    if os.path.exists(html_path):
        return send_file(html_path)
    return "index.html not found", 404


@app.route("/<path:path>")
def static_files(path):
    if os.path.exists(os.path.join(SCRIPT_DIR, path)):
        return send_from_directory(SCRIPT_DIR, path)
    return "Not found", 404


# ============================================================
# 健康检查
# ============================================================

@app.route("/api/health")
def health():
    return jsonify({"status": "ok", "timestamp": datetime.now().isoformat()})


# ============================================================
# 项目管理 API
# ============================================================

@app.route("/api/projects", methods=["GET"])
def list_projects():
    """列出所有项目"""
    projects = []
    if os.path.exists(PROJECTS_DIR):
        for fname in os.listdir(PROJECTS_DIR):
            if fname.endswith(".json"):
                with open(os.path.join(PROJECTS_DIR, fname), "r", encoding="utf-8") as f:
                    try:
                        p = json.load(f)
                        projects.append({
                            "id": p.get("id"),
                            "name": p.get("name", ""),
                            "entity": p.get("entity", ""),
                            "period": p.get("period", ""),
                            "status": p.get("status", "draft"),
                            "createdAt": p.get("createdAt", ""),
                            "updatedAt": p.get("updatedAt", ""),
                            "files": list(p.get("files", {}).keys()) if p.get("files") else [],
                        })
                    except json.JSONDecodeError:
                        pass
    projects.sort(key=lambda x: x.get("updatedAt", ""), reverse=True)
    return jsonify(projects)


@app.route("/api/projects/<project_id>", methods=["GET"])
def get_project(project_id):
    """获取项目详情"""
    p = _load_project(project_id)
    if not p:
        return jsonify({"error": "项目不存在"}), 404
    return jsonify(p)


@app.route("/api/projects", methods=["POST"])
def create_project():
    """创建新项目"""
    data = request.get_json() or {}
    now = datetime.now().isoformat()
    project = {
        "id": _generate_id(),
        "name": data.get("name", "新建项目"),
        "entity": data.get("entity", ""),
        "period": data.get("period", ""),
        "preparer": data.get("preparer", ""),
        "prepDate": data.get("prepDate", datetime.now().strftime("%Y年%m月%d日")),
        "reviewer": data.get("reviewer", ""),
        "revDate": data.get("revDate", ""),
        "thresholdAbs": data.get("thresholdAbs", 100000),
        "thresholdPct": data.get("thresholdPct", 0.20),
        "status": "draft",
        "files": {},
        "parsedData": {},
        "peerData": [],
        "resultFile": "",
        "createdAt": now,
        "updatedAt": now,
    }
    _save_project(project)
    return jsonify(project), 201


@app.route("/api/projects/<project_id>", methods=["PUT"])
def update_project(project_id):
    """更新项目元信息"""
    p = _load_project(project_id)
    if not p:
        return jsonify({"error": "项目不存在"}), 404
    data = request.get_json() or {}
    for key in ["name", "entity", "period", "preparer", "prepDate",
                "reviewer", "revDate", "thresholdAbs", "thresholdPct"]:
        if key in data:
            p[key] = data[key]
    p["updatedAt"] = datetime.now().isoformat()
    _save_project(p)
    return jsonify(p)


@app.route("/api/projects/<project_id>", methods=["DELETE"])
def delete_project(project_id):
    """删除项目及其数据"""
    path = _get_project_path(project_id)
    if os.path.exists(path):
        os.remove(path)
    # 清理上传文件和结果
    for d in [UPLOADS_DIR, RESULTS_DIR]:
        pd = os.path.join(d, project_id)
        if os.path.exists(pd):
            shutil.rmtree(pd)
    return jsonify({"success": True})


# ============================================================
# 文件上传 API
# ============================================================

@app.route("/api/projects/<project_id>/upload", methods=["POST"])
def upload_files(project_id):
    """上传审计源文件"""
    p = _load_project(project_id)
    if not p:
        return jsonify({"error": "项目不存在"}), 404

    upload_dir = _get_upload_dir(project_id)
    uploaded = []

    # 获取文件类别标记
    file_type = request.form.get("fileType", "balance_sheet")

    for key in request.files:
        files = request.files.getlist(key)
        for f in files:
            if f.filename:
                safe_name = _safe_filename(f.filename)
                dest = os.path.join(upload_dir, f"{file_type}_{safe_name}")
                f.save(dest)
                uploaded.append({
                    "name": f.filename,
                    "savedAs": os.path.basename(dest),
                    "type": file_type,
                    "size": os.path.getsize(dest),
                })

    if uploaded:
        if "files" not in p:
            p["files"] = {}
        if file_type not in p["files"]:
            p["files"][file_type] = []
        p["files"][file_type].extend(uploaded)
        p["updatedAt"] = datetime.now().isoformat()
        _save_project(p)

    return jsonify({"success": True, "uploaded": uploaded})


def _safe_filename(filename):
    """安全文件名处理"""
    name = re.sub(r"[^\w\.\-\u4e00-\u9fff]", "_", filename)
    return f"{uuid.uuid4().hex[:6]}_{name}"


# ============================================================
# 文件解析 API
# ============================================================

@app.route("/api/projects/<project_id>/parse", methods=["POST"])
def parse_files(project_id):
    """解析已上传的文件，预览数据"""
    p = _load_project(project_id)
    if not p:
        return jsonify({"error": "项目不存在"}), 404

    files = p.get("files", {})
    parsed = {}

    try:
        from parser import (
            parse_balance_sheet, parse_journal,
            parse_revenue_detail, parse_peer_data
        )

        upload_dir = _get_upload_dir(project_id)
        file_list = []

        for ftype, flist in files.items():
            for f in flist:
                file_list.append((ftype, os.path.join(upload_dir, f["savedAs"])))

        for ftype, fpath in file_list:
            if not os.path.exists(fpath):
                continue
            try:
                if ftype == "balance_sheet":
                    data = parse_balance_sheet(fpath)
                    if data:
                        parsed["balance_sheet"] = {
                            "count": len(data),
                            "sample": data[:20],
                        }
                elif ftype == "journal":
                    data = parse_journal(fpath)
                    if data:
                        parsed["journal"] = {
                            "count": len(data),
                            "sample": data[:20],
                        }
                elif ftype == "revenue_detail":
                    data = parse_revenue_detail(fpath)
                    if data:
                        parsed["revenue_detail"] = {
                            "count": len(data),
                            "sample": data[:20],
                        }
                elif ftype == "peer_data":
                    data = parse_peer_data(fpath)
                    if data:
                        parsed["peer_data"] = {
                            "count": len(data),
                            "sample": data[:20],
                        }
            except Exception as e:
                parsed[ftype] = {"error": str(e)}

        # 保存解析结果到项目
        if parsed:
            p["parsedData"] = parsed
            p["updatedAt"] = datetime.now().isoformat()
            _save_project(p)

        return jsonify({"success": True, "parsed": parsed})

    except ImportError as e:
        return jsonify({"error": f"解析模块加载失败: {e}"}), 500
    except Exception as e:
        return jsonify({"error": str(e)}), 500


# ============================================================
# 可比公司搜索 API
# ============================================================

@app.route("/api/projects/<project_id>/search-peers", methods=["POST"])
def search_peers(project_id):
    """自动搜索同行业可比公司毛利率"""
    p = _load_project(project_id)
    if not p:
        return jsonify({"error": "项目不存在"}), 404

    data = request.get_json() or {}
    company_name = data.get("companyName", p.get("entity", ""))
    industry = data.get("industry", "")

    if not company_name and not industry:
        return jsonify({"error": "请提供被审计单位名称或行业关键词"}), 400

    # 自动搜索
    results = _do_peer_search(company_name, industry)

    # 保存到项目
    if results:
        p["peerData"] = results
        p["updatedAt"] = datetime.now().isoformat()
        _save_project(p)

    return jsonify({
        "success": True,
        "results": results,
        "count": len(results),
    })


def _do_peer_search(company_name, industry):
    """执行可比公司搜索"""
    results = []
    try:
        import urllib.request
        import urllib.error
        from urllib.parse import quote
        import re as regex

        # 构造搜索关键词
        if company_name:
            # 提取公司简称
            short_name = regex.sub(r"(有限公司|股份有限公司|集团|（.*）|\(.*\))", "", company_name)
            keyword = f"{short_name} 可比公司 毛利率 同行业"
        elif industry:
            keyword = f"{industry} 行业 毛利率 上市公司"
        else:
            keyword = "同行业 毛利率 上市公司"

        # 使用东方财富 or 同花顺API
        # 方案1: 东方财富行业板块数据
        results = _fetch_eastmoney_peers(keyword) or []

        # 方案2: 如果东方财富无数据，用同花顺
        if not results:
            results = _fetch_10jqka_peers(keyword) or []

    except Exception as e:
        print(f"搜索可比公司数据出错: {e}")

    return results


def _fetch_eastmoney_peers(keyword):
    """从东方财富获取行业可比公司数据"""
    results = []
    try:
        import urllib.request
        from urllib.parse import quote
        import json as jsonlib

        # 尝试获取行业板块数据
        # 东方财富板块API
        url = "https://push2.eastmoney.com/api/qt/clist/get"
        params = {
            "pn": "1",
            "pz": "20",
            "po": "1",
            "np": "1",
            "ut": "bd1d9ddb04089700cf9c27f6f7426281",
            "fltt": "2",
            "invt": "2",
            "fid": "f3",
            "fs": "m:0+t:6,m:0+t:80,m:1+t:2,m:1+t:23",
            "fields": "f12,f14,f2,f3,f4,f5,f6,f7,f15,f16,f17,f18",
            "_": str(int(time.time() * 1000)),
        }
        req_url = url + "?" + "&".join(f"{k}={v}" for k, v in params.items())
        req = urllib.request.Request(req_url, headers={
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
        })
        with urllib.request.urlopen(req, timeout=10) as resp:
            data = jsonlib.loads(resp.read().decode("utf-8"))
            if data and "data" in data and data["data"] and "diff" in data["data"]:
                for item in data["data"]["diff"][:10]:
                    results.append({
                        "公司名称": item.get("f14", ""),
                        "期间": "最新一期",
                        "业务板块/产品": "综合",
                        "营业收入": item.get("f20", 0) if "f20" in item else 0,
                        "营业成本": 0,
                        "毛利率": round(item.get("f23", 0) / 100 if "f23" in item else 0, 4),
                    })
    except Exception as e:
        print(f"东方财富数据获取失败: {e}")

    return results


def _fetch_10jqka_peers(keyword):
    """从同花顺获取行业数据"""
    results = []
    try:
        import urllib.request
        from urllib.parse import quote
        import json as jsonlib

        # 同花顺行业概念API - 获取热门板块
        url = "https://q.10jqka.com.cn/index/index/board/all/field/zdf/order/desc/page/1/ajax/1/"
        req = urllib.request.Request(url, headers={
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
            "Referer": "https://q.10jqka.com.cn/",
        })
        with urllib.request.urlopen(req, timeout=10) as resp:
            html = resp.read().decode("utf-8", errors="ignore")
            # 简单解析HTML提取板块信息
            import re as regex
            # 匹配股票名称和涨跌幅
            pattern = r'<a[^>]*>([\u4e00-\u9fa5]+)</a>'
            matches = regex.findall(pattern, html)
            for i, name in enumerate(matches[:10]):
                if len(name) > 1 and "公司" not in name and "证券" not in name:
                    results.append({
                        "公司名称": name,
                        "期间": "最新一期",
                        "业务板块/产品": "综合",
                        "营业收入": 0,
                        "营业成本": 0,
                        "毛利率": 0,
                    })
    except Exception as e:
        print(f"同花顺数据获取失败: {e}")

    return results


# ============================================================
# 底稿生成 API（异步任务）
# ============================================================

@app.route("/api/projects/<project_id>/generate", methods=["POST"])
def generate_workpaper(project_id):
    """启动底稿生成异步任务"""
    p = _load_project(project_id)
    if not p:
        return jsonify({"error": "项目不存在"}), 404

    data = request.get_json() or {}
    sheets = data.get("sheets", None)
    # 默认生成全部 8 个 Sheet
    if not sheets:
        sheets = ["cover", "checking", "detail", "monthly", "margin",
                  "peer_margin", "customer", "disclosure"]

    # 初始化任务
    _init_task(project_id)
    _update_task(project_id, status="running", step="generate",
                 stepLabel="生成中", progress=0, message="正在准备生成...")

    # 读取解析后的数据
    parsed = p.get("parsedData", {})

    # 获取完整数据（不仅仅是 sample）
    full_data = _load_full_parsed_data(project_id, parsed)

    # 异步执行
    thread = threading.Thread(
        target=_run_generation,
        args=(project_id, p, full_data, sheets),
        daemon=True,
    )
    thread.start()

    return jsonify({"success": True, "message": "底稿生成任务已启动"})


def _load_full_parsed_data(project_id, parsed_meta):
    """加载完整的解析数据（非仅 sample）"""
    full_data = {}
    try:
        from parser import (
            parse_balance_sheet, parse_journal,
            parse_revenue_detail, parse_peer_data
        )

        upload_dir = _get_upload_dir(project_id)
        p = _load_project(project_id)
        files = p.get("files", {}) if p else {}

        for ftype in ["balance_sheet", "journal", "revenue_detail", "peer_data"]:
            if ftype in files:
                for f in files[ftype]:
                    fpath = os.path.join(upload_dir, f["savedAs"])
                    if os.path.exists(fpath):
                        try:
                            if ftype == "balance_sheet":
                                full_data["balance_sheet"] = parse_balance_sheet(fpath)
                            elif ftype == "journal":
                                full_data["journal"] = parse_journal(fpath)
                            elif ftype == "revenue_detail":
                                full_data["revenue_detail"] = parse_revenue_detail(fpath)
                            elif ftype == "peer_data":
                                full_data["peer_data"] = parse_peer_data(fpath)
                        except Exception as e:
                            print(f"解析 {ftype} 出错: {e}")
    except Exception as e:
        print(f"加载完整数据出错: {e}")

    return full_data


def _run_generation(project_id, project, full_data, sheets=None):
    """后台执行底稿生成

    Args:
        sheets: 用户选择的 Sheet ID 列表，如 ["cover", "checking", "detail", ...]
                如果为 None 或空，默认生成全部 8 个 Sheet
    """
    try:
        if not sheets:
            sheets = ["cover", "checking", "detail", "monthly", "margin",
                      "peer_margin", "customer", "disclosure"]

        _update_task(project_id, progress=5, message="正在解析数据...")

        entity = project.get("entity", "被审计单位")
        period = project.get("period", "审计期间")
        preparer = project.get("preparer", "")
        prep_date = project.get("prepDate", datetime.now().strftime("%Y年%m月%d日"))
        reviewer = project.get("reviewer", "")
        rev_date = project.get("revDate", "")

        result_dir = os.path.join(RESULTS_DIR, project_id)
        os.makedirs(result_dir, exist_ok=True)

        today = datetime.now().strftime("%Y%m%d")
        main_output = os.path.join(result_dir, f"营业收入及成本审计底稿_{today}.xlsx")

        # Step 1: 生成主底稿（根据选择的 Sheet）
        _update_task(project_id, progress=15, message="正在生成审计底稿框架...")

        from workpaper_wrapper import generate_full_workpaper

        _update_task(project_id, progress=30, message="正在填入科目余额表数据...")
        generate_full_workpaper(
            main_output, entity, period,
            preparer, prep_date, reviewer, rev_date,
            data={
                "balance_sheet": full_data.get("balance_sheet"),
                "peer_data": project.get("peerData", []),
            },
            sheets=sheets,
        )

        # Step 2: 如果选择了客户变动分析，且有营业收入明细表
        if "customer" in sheets and full_data.get("revenue_detail"):
            _update_task(project_id, progress=55, message="正在生成客户变动分析底稿...")

            from customer_wrapper import generate_customer_change_workpaper
            customer_output = os.path.join(
                result_dir, f"营业收入客户变动分析底稿_{today}.xlsx"
            )

            detail_data = full_data["revenue_detail"]
            periods = sorted(set(d.get("期间", "") for d in detail_data if d.get("期间")))
            cur_period = periods[-1] if periods else period
            pri_period = periods[0] if len(periods) > 1 else "上期"

            generate_customer_change_workpaper(
                customer_output, detail_data,
                cur_period, pri_period,
                entity, preparer, reviewer,
                threshold_abs=project.get("thresholdAbs", 100000),
                threshold_pct=project.get("thresholdPct", 0.20),
            )

        # Step 3: 如果选择了同业毛利率对比，且有可比公司数据
        peer_data = project.get("peerData", [])
        audit_peer_data = full_data.get("peer_data", [])
        if "peer_margin" in sheets and audit_peer_data and peer_data:
            _update_task(project_id, progress=70, message="正在生成同业毛利率对比底稿...")

            from peer_margin_wrapper import generate_peer_margin_workpaper
            peer_output = os.path.join(
                result_dir, f"同行业毛利率对比底稿_{today}.xlsx"
            )
            generate_peer_margin_workpaper(
                peer_output, audit_peer_data, peer_data,
                cur_period=period, previous_period="上期",
                threshold=10,
            )

        # 完成
        sheet_count = len(sheets)
        _update_task(project_id, progress=100, status="done", step="done",
                     stepLabel="完成",
                     message=f"底稿生成完成！共生成 {sheet_count} 个 Sheet。")

        # 更新项目状态
        project["status"] = "completed"
        project["resultFile"] = os.path.basename(main_output)
        project["resultDir"] = result_dir
        project["updatedAt"] = datetime.now().isoformat()
        _save_project(project)

    except Exception as e:
        import traceback
        traceback.print_exc()
        _update_task(project_id, status="error", step="error",
                     stepLabel="错误", message=f"生成失败: {str(e)}")
        project["status"] = "error"
        project["updatedAt"] = datetime.now().isoformat()
        _save_project(project)


# ============================================================
# 进度查询 API
# ============================================================

@app.route("/api/projects/<project_id>/progress", methods=["GET"])
def get_progress(project_id):
    """查询任务进度"""
    task = TASK_STATUS.get(project_id, {})
    return jsonify(task)


@app.route("/api/projects/<project_id>/cancel", methods=["POST"])
def cancel_task(project_id):
    """取消任务"""
    if project_id in TASK_STATUS:
        TASK_STATUS[project_id]["cancelFlag"] = True
        TASK_STATUS[project_id]["status"] = "cancelled"
    return jsonify({"success": True})


# ============================================================
# 下载 API
# ============================================================

@app.route("/api/projects/<project_id>/download", methods=["GET"])
def download_workpaper(project_id):
    """下载生成的审计底稿 Excel"""
    p = _load_project(project_id)
    if not p:
        return jsonify({"error": "项目不存在"}), 404

    result_dir = p.get("resultDir", "")
    result_file = p.get("resultFile", "")

    if result_dir and result_file:
        file_path = os.path.join(result_dir, result_file)
    else:
        # 尝试从默认目录查找
        result_dir = os.path.join(RESULTS_DIR, project_id)
        if os.path.exists(result_dir):
            xlsx_files = sorted(
                [f for f in os.listdir(result_dir) if f.endswith(".xlsx")],
                reverse=True,
            )
            if xlsx_files:
                file_path = os.path.join(result_dir, xlsx_files[0])
                result_file = xlsx_files[0]
            else:
                return jsonify({"error": "未找到生成的底稿文件"}), 404
        else:
            return jsonify({"error": "未找到生成的底稿文件"}), 404

    if os.path.exists(file_path):
        return send_file(
            file_path,
            as_attachment=True,
            download_name=result_file,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    return jsonify({"error": "文件不存在"}), 404


@app.route("/api/projects/<project_id>/download/customer", methods=["GET"])
def download_customer_workpaper(project_id):
    """下载客户变动分析底稿"""
    result_dir = os.path.join(RESULTS_DIR, project_id)
    if os.path.exists(result_dir):
        xlsx_files = sorted(
            [f for f in os.listdir(result_dir) if "客户变动" in f],
            reverse=True,
        )
        if xlsx_files:
            file_path = os.path.join(result_dir, xlsx_files[0])
            return send_file(
                file_path,
                as_attachment=True,
                download_name=xlsx_files[0],
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
    return jsonify({"error": "未找到客户变动分析底稿"}), 404


@app.route("/api/projects/<project_id>/download/peer", methods=["GET"])
def download_peer_workpaper(project_id):
    """下载同业毛利率对比底稿"""
    result_dir = os.path.join(RESULTS_DIR, project_id)
    if os.path.exists(result_dir):
        xlsx_files = sorted(
            [f for f in os.listdir(result_dir) if "毛利率对比" in f],
            reverse=True,
        )
        if xlsx_files:
            file_path = os.path.join(result_dir, xlsx_files[0])
            return send_file(
                file_path,
                as_attachment=True,
                download_name=xlsx_files[0],
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
    return jsonify({"error": "未找到同业毛利率对比底稿"}), 404


# ============================================================
# 启动
# ============================================================

if __name__ == "__main__":
    port = 8091
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("--port", type=int, default=8091)
    args = ap.parse_args()
    port = args.port

    print("=" * 60)
    print("  营收审计底稿 Web 服务 v1.0")
    print(f"  本地访问: http://localhost:{port}")
    print(f"  局域网访问: http://0.0.0.0:{port}")
    print("=" * 60)

    app.run(host="0.0.0.0", port=port, debug=False, threaded=True)
