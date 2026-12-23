#!/usr/bin/env python
# -*- coding: utf-8 -*-

"""
Script quản lý Nhật ký PDCA Log (Plan - Do - Check - Act) cho AI Agent CFS.
Tự động lưu log dạng JSON và xuất ra giao diện Markdown chuyên nghiệp tại .agents/pdca_log.md.
"""

import os
import sys
import json
import argparse
from datetime import datetime

# Handling console output encoding for Windows
if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')
if hasattr(sys.stderr, 'reconfigure'):
    sys.stderr.reconfigure(encoding='utf-8')

def get_agents_dir():
    script_dir = os.path.dirname(os.path.abspath(__file__))
    agents_dir = os.path.abspath(os.path.join(script_dir, "../../.."))
    if not os.path.exists(os.path.join(agents_dir, "skills")):
        agents_dir = r"C:\Users\PC\OneDrive - FPT Corporation\Documents\AI Agent - Trợ lý CFS\.agents"
    return agents_dir

def get_json_path():
    return os.path.join(get_agents_dir(), "pdca_log.json")

def get_md_path():
    return os.path.join(get_agents_dir(), "pdca_log.md")

def load_logs():
    json_path = get_json_path()
    if os.path.exists(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception as e:
            print(f"Lỗi đọc tệp json: {e}")
            return []
    return []

def save_logs(logs):
    json_path = get_json_path()
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(logs, f, ensure_ascii=False, indent=2)
    export_markdown(logs)

def generate_entry_id(logs):
    today_str = datetime.now().strftime("%Y%m%d")
    prefix = f"PDCA-{today_str}-"
    count = 1
    for item in logs:
        item_id = item.get("id", "")
        if item_id.startswith(prefix):
            try:
                num = int(item_id.split("-")[-1])
                if num >= count:
                    count = num + 1
            except ValueError:
                pass
    return f"{prefix}{count:03d}"

def export_markdown(logs):
    md_path = get_md_path()
    
    total_entries = len(logs)
    success_count = sum(1 for item in logs if item.get("status") == "SUCCESS")
    skills_covered = len(set(item.get("skill_name") for item in logs if item.get("skill_name")))
    
    now_str = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    
    lines = []
    lines.append("# 📋 Nhật ký Cải tiến Skill theo Chu trình PDCA (PDCA Improvement Logs)")
    lines.append("")
    lines.append(f"> Tệp này được tự động cập nhật bởi Skill `pdca-log-tracker`. Ghi nhận toàn bộ lịch sử Plan - Do - Check - Act cho việc bổ sung và nâng cấp các skill trong workspace.")
    lines.append(f"> **Cập nhật lần cuối:** `{now_str}` | **Tổng số cải tiến:** `{total_entries}` | **Thành công:** `{success_count}` | **Số Skill đã lưu vết:** `{skills_covered}`")
    lines.append("")
    lines.append("---")
    lines.append("")
    lines.append("## 📊 Tóm tắt Danh sách Cải tiến (Summary Table)")
    lines.append("")
    lines.append("| Mã Entry | Thời gian | Tên Skill | Yêu cầu cải tiến | Trạng thái | Bài học / Chuẩn hóa (Act) |")
    lines.append("| :--- | :--- | :--- | :--- | :---: | :--- |")
    
    # Sort logs reverse chronological
    sorted_logs = sorted(logs, key=lambda x: x.get("timestamp", ""), reverse=True)
    
    for item in sorted_logs:
        eid = item.get("id", "")
        ts = item.get("timestamp", "")
        skill = item.get("skill_name", "")
        req = item.get("user_request", "").replace("\n", " ").strip()
        status = item.get("status", "SUCCESS")
        act = item.get("act", "").replace("\n", " ").strip()
        
        # Truncate text for table
        req_short = (req[:45] + "...") if len(req) > 45 else req
        act_short = (act[:50] + "...") if len(act) > 50 else act
        
        status_badge = "🟢 SUCCESS" if status == "SUCCESS" else ("🟡 REFINING" if status == "NEEDS_REFINEMENT" else "🔴 FAILED")
        
        lines.append(f"| [{eid}](#{eid.lower()}) | {ts} | `{skill}` | {req_short} | {status_badge} | {act_short} |")
        
    lines.append("")
    lines.append("---")
    lines.append("")
    lines.append("## 🔍 Chi tiết các Chu trình PDCA (Detailed PDCA Logs)")
    lines.append("")
    
    for item in sorted_logs:
        eid = item.get("id", "")
        ts = item.get("timestamp", "")
        skill = item.get("skill_name", "")
        req = item.get("user_request", "")
        plan = item.get("plan", "")
        do_str = item.get("do", "")
        check = item.get("check", "")
        act = item.get("act", "")
        status = item.get("status", "SUCCESS")
        
        lines.append(f"### <a id=\"{eid.lower()}\"></a>📌 {eid} - Skill: `{skill}`")
        lines.append(f"- **Thời gian thực hiện**: `{ts}`")
        lines.append(f"- **Trạng thái**: `{status}`")
        lines.append(f"- **Yêu cầu từ người dùng**: {req}")
        lines.append("")
        lines.append("#### 📑 Chu trình PDCA:")
        lines.append(f"1. 🎯 **Plan (Lập kế hoạch & Phân tích)**:\n   {plan.replace(chr(10), chr(10) + '   ')}")
        lines.append(f"2. 🛠️ **Do (Thực hiện & Cập nhật Code/Docs)**:\n   {do_str.replace(chr(10), chr(10) + '   ')}")
        lines.append(f"3. ✅ **Check (Kiểm tra & Xác minh Kết quả)**:\n   {check.replace(chr(10), chr(10) + '   ')}")
        lines.append(f"4. 🔄 **Act (Chuẩn hóa & Bài học rút ra)**:\n   {act.replace(chr(10), chr(10) + '   ')}")
        lines.append("")
        lines.append("---")
        lines.append("")
        
    with open(md_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
        
    print(f"[SUCCESS] Đã đồng bộ nhật ký PDCA sang tệp: {md_path}")

def add_log_entry(skill_name, request_str, plan_str, do_str, check_str, act_str, status_str="SUCCESS"):
    logs = load_logs()
    entry_id = generate_entry_id(logs)
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    
    new_entry = {
        "id": entry_id,
        "timestamp": now_str,
        "skill_name": skill_name,
        "user_request": request_str,
        "plan": plan_str,
        "do": do_str,
        "check": check_str,
        "act": act_str,
        "status": status_str
    }
    
    logs.append(new_entry)
    save_logs(logs)
    print(f"[SUCCESS] Đã ghi thành công entry mới {entry_id} cho skill '{skill_name}'.")
    return entry_id

def list_logs(skill_filter=None):
    logs = load_logs()
    if not logs:
        print("Chưa có nhật ký PDCA nào được ghi nhận.")
        return
        
    print(f"\n================ NHẬT KÝ PDCA ({len(logs)} entries) ================")
    for item in sorted(logs, key=lambda x: x.get("timestamp", ""), reverse=True):
        if skill_filter and skill_filter.lower() not in item.get("skill_name", "").lower():
            continue
        print(f"[{item.get('id')}] {item.get('timestamp')} | Skill: {item.get('skill_name')} | Status: {item.get('status')}")
        print(f"  Request: {item.get('user_request')[:60]}")
        print(f"  Act: {item.get('act')[:60]}")
        print("-" * 65)

def main():
    parser = argparse.ArgumentParser(description="Ghi nhận và tra cứu nhật ký PDCA Log.")
    parser.add_argument("--add", action="store_true", help="Thêm entry mới vào nhật ký PDCA.")
    parser.add_argument("--list", action="store_true", help="Liệt kê nhật ký PDCA.")
    parser.add_argument("--export", action="store_true", help="Render lại file pdca_log.md.")
    
    parser.add_argument("--skill", type=str, default="", help="Tên skill bị ảnh hưởng.")
    parser.add_argument("--request", type=str, default="", help="Mô tả yêu cầu người dùng.")
    parser.add_argument("--plan", type=str, default="", help="Nội dung bước Plan.")
    parser.add_argument("--do", type=str, default="", help="Nội dung bước Do.")
    parser.add_argument("--check", type=str, default="", help="Nội dung bước Check.")
    parser.add_argument("--act", type=str, default="", help="Nội dung bước Act.")
    parser.add_argument("--status", type=str, default="SUCCESS", help="Trạng thái (SUCCESS/NEEDS_REFINEMENT/FAILED).")
    
    args = parser.parse_args()
    
    if args.add:
        if not args.skill or not args.request:
            print("Lỗi: Cần cung cấp ít nhất --skill và --request khi thêm log mới.")
            sys.exit(1)
        add_log_entry(
            skill_name=args.skill,
            request_str=args.request,
            plan_str=args.plan or "Đã phân tích mục tiêu cải tiến theo yêu cầu.",
            do_str=args.do or "Đã cập nhật code và tài liệu hướng dẫn.",
            check_str=args.check or "Đã xác minh chạy thử nghiệm không phát sinh lỗi.",
            act_str=args.act or "Ghi nhận bài học kinh nghiệm và duy trì quy chuẩn.",
            status_str=args.status
        )
    elif args.list:
        list_logs(skill_filter=args.skill)
    elif args.export:
        logs = load_logs()
        export_markdown(logs)
    else:
        # Default behavior if no flag passed
        list_logs(skill_filter=args.skill)

if __name__ == "__main__":
    main()
