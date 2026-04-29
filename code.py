import requests
import pandas as pd
import os
import queue
import threading
import time
import math
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinter.scrolledtext import ScrolledText

# =========================
# API
# =========================
LOGIN_URL = "https://crjyxspt.zikaoj.com/api/v1/user/password/check"
EXAM_URL  = "https://crjyxspt.zikaoj.com/api/v1/achievement/web/myscore"

# =========================
# 学期映射
# =========================
semester_map = {
    "6998": "第一学期",
    "6999": "第二学期",
    "7000": "第三学期",
    "7001": "第四学期",
    "7002": "第五学期",
    "7003": "第六学期"
}
ORDERED_SEMESTERS = [semester_map[k] for k in sorted(semester_map.keys())]

MAX_RETRY  = 3   # 单账号最多尝试次数（含首次）
RETRY_WAIT = 5   # 每次重试前等待秒数

# =========================
# 消息队列 & 停止标志
# =========================
msg_queue = queue.Queue()
stop_flag = threading.Event()

# =========================
# GUI
# =========================
root = tk.Tk()
root.title("考试数据批量导出工具")
root.geometry("700x800")
root.configure(bg="#f5f5f5")

# ---------- 日志窗口 ----------
log_box = ScrolledText(root, height=12)
log_box.pack(fill="both", padx=12, pady=8)

def _append_log(msg):
    log_box.insert(tk.END, msg + "\n")
    log_box.see(tk.END)

def log(msg):
    msg_queue.put(("log", msg))

# ---------- 输入区 ----------
frame = tk.Frame(root, bg="#f5f5f5")
frame.pack()

# ---- Excel 账号文件 ----
tk.Label(frame, text="账号 Excel 文件（需含 phone / password 列）",
         bg="#f5f5f5").pack(anchor="w")

account_path  = tk.StringVar()
account_frame = tk.Frame(frame, bg="#f5f5f5")
account_frame.pack(fill="x", pady=(0, 4))

entry_account = tk.Entry(account_frame, textvariable=account_path, width=38)
entry_account.pack(side="left")

def choose_account_file():
    path = filedialog.askopenfilename(
        filetypes=[("Excel 文件", "*.xlsx *.xls"), ("所有文件", "*.*")])
    if path:
        account_path.set(path)
        _append_log(f"📋 账号文件：{path}")

tk.Button(account_frame, text="选择文件", command=choose_account_file,
          bg="#2196F3", fg="white", width=10).pack(side="left", padx=(6, 0))

# ---- 模板下载 ----
def create_template():
    path = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        filetypes=[("Excel 文件", "*.xlsx")],
        initialfile="账号模板.xlsx")
    if not path:
        return
    try:
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "账号列表"
        ws["A1"] = "phone";  ws["A1"].number_format = "@"
        ws["B1"] = "password"; ws["B1"].number_format = "@"
        ws.column_dimensions["A"].number_format = "@"
        ws.column_dimensions["B"].number_format = "@"
        for r, (p, pw) in enumerate([("13800000001","yourpassword1"),
                                      ("13800000002","yourpassword2")], start=2):
            c1 = ws.cell(row=r, column=1, value=p);  c1.number_format = "@"
            c2 = ws.cell(row=r, column=2, value=pw); c2.number_format = "@"
        wb.save(path)
        _append_log(f"✅ 模板已保存（A/B 列文本格式）：{path}")
    except Exception as e:
        messagebox.showerror("保存失败", str(e))

tk.Button(frame, text="📥 下载账号模板", command=create_template,
          bg="#9E9E9E", fg="white", width=20).pack(anchor="w", pady=(2, 8))

# ---- 查询间隔 ----
rate_frame = tk.Frame(frame, bg="#f5f5f5")
rate_frame.pack(anchor="w", pady=(0, 4))
tk.Label(rate_frame, text="查询间隔：每", bg="#f5f5f5").pack(side="left")
rate_var = tk.StringVar(value="5")
rate_entry = tk.Entry(rate_frame, textvariable=rate_var, width=6, justify="center")
rate_entry.pack(side="left", padx=4)
tk.Label(rate_frame, text="秒查一个批次", bg="#f5f5f5").pack(side="left")
tk.Label(frame,
         text="（每个批次内所有并发账号同时开始，批次间等待上述秒数）",
         bg="#f5f5f5", fg="#888", font=("", 8)).pack(anchor="w", pady=(0, 8))

# ---- 并发数 ----
concur_frame = tk.Frame(frame, bg="#f5f5f5")
concur_frame.pack(anchor="w", pady=(0, 2))
tk.Label(concur_frame, text="并发数量：", bg="#f5f5f5").pack(side="left")
concur_var = tk.StringVar(value="1")
concur_spin = tk.Spinbox(concur_frame, from_=1, to=20, width=5,
                          textvariable=concur_var, justify="center")
concur_spin.pack(side="left", padx=4)

def show_concur_help():
    msg = (
        "【并发数量说明】\n\n"
        "并发数量 = 同一时刻同时查询的账号数量。\n\n"
        "● 并发 = 1（默认，顺序模式）\n"
        "  每次只查 1 个账号，查完等待间隔后再查下一个。\n"
        "  最安全，不会触发服务器限流，适合间隔较短时使用。\n\n"
        "● 并发 = N（批量模式）\n"
        "  每次同时查 N 个账号，全部完成后等待间隔，再查下一批。\n"
        "  速度提升 N 倍，但并发越高越容易触发服务器限流，\n"
        "  建议搭配较长间隔（≥10 秒）使用。\n\n"
        "● 建议设置\n"
        "  账号 ≤ 50：并发 2~3，间隔 5 秒\n"
        "  账号 ≤ 200：并发 3~5，间隔 10 秒\n"
        "  账号 > 200：并发 5~10，间隔 15~30 秒\n\n"
        "⚠️ 并发过高或间隔过短可能导致服务器返回空响应，\n"
        "   工具会自动重试 3 次，仍失败则记入失败账号文件。"
    )
    messagebox.showinfo("并发数量说明", msg)

tk.Button(concur_frame, text="❓ 什么是并发？", command=show_concur_help,
          bg="#607D8B", fg="white", width=14).pack(side="left", padx=(10, 0))

tk.Label(frame,
         text="（并发越高速度越快，但过高易被服务器限流，建议从小值开始）",
         bg="#f5f5f5", fg="#888", font=("", 8)).pack(anchor="w", pady=(0, 8))

# ---- 保存路径 ----
save_path = tk.StringVar()

def choose_folder():
    path = filedialog.askdirectory()
    if path:
        save_path.set(path)
        _append_log(f"📁 保存路径：{path}")

tk.Button(frame, text="选择保存路径", command=choose_folder,
          bg="#FFD700", fg="black", width=20).pack(pady=(2, 4))
tk.Label(frame, textvariable=save_path, fg="blue", bg="#f5f5f5").pack()

# ---- 进度条 ----
progress_var = tk.DoubleVar(value=0)
ttk.Progressbar(root, variable=progress_var,
                maximum=100, length=660, mode="determinate").pack(pady=(10, 0))

progress_label = tk.Label(root, text="", bg="#f5f5f5", fg="#333", font=("", 9))
progress_label.pack()

# ---- 状态/倒计时 ----
countdown_label = tk.Label(root, text="", bg="#f5f5f5", fg="#E65100",
                            font=("", 10, "bold"))
countdown_label.pack()

# ---- 预计剩余时间 ----
eta_label = tk.Label(root, text="", bg="#f5f5f5", fg="#1565C0", font=("", 9))
eta_label.pack()

# =========================
# UI 状态控制
# =========================
start_btn = None
stop_btn  = None

def set_ui_running(running: bool):
    start_btn.config(state="disabled" if running else "normal")
    stop_btn.config(state="normal"   if running else "disabled")
    for w in [entry_account, rate_entry, concur_spin]:
        w.config(state="disabled" if running else "normal")

# =========================
# 主线程队列轮询
# =========================
def poll_queue():
    try:
        while True:
            kind, payload = msg_queue.get_nowait()
            if kind == "log":
                _append_log(payload)
            elif kind == "progress":
                pct, label = payload
                progress_var.set(pct)
                progress_label.config(text=label)
            elif kind == "countdown":
                countdown_label.config(text=payload)
            elif kind == "eta":
                eta_label.config(text=payload)
            elif kind == "done":
                set_ui_running(False)
                progress_var.set(100)
                progress_label.config(text="✅ 全部完成")
                countdown_label.config(text="")
                eta_label.config(text="")
                messagebox.showinfo("完成", payload)
            elif kind == "stopped":
                set_ui_running(False)
                progress_label.config(text="⏹ 已停止")
                countdown_label.config(text="")
                eta_label.config(text="")
                messagebox.showinfo("已停止", payload)
            elif kind == "error":
                set_ui_running(False)
                progress_label.config(text="❌ 出错")
                countdown_label.config(text="")
                eta_label.config(text="")
                messagebox.showerror("错误", payload)
    except queue.Empty:
        pass
    root.after(50, poll_queue)

# =========================
# 格式化秒数为可读时间
# =========================
def fmt_time(seconds):
    seconds = int(seconds)
    if seconds < 60:
        return f"{seconds} 秒"
    elif seconds < 3600:
        m, s = divmod(seconds, 60)
        return f"{m} 分 {s} 秒"
    else:
        h, rem = divmod(seconds, 3600)
        m, s   = divmod(rem, 60)
        return f"{h} 小时 {m} 分 {s} 秒"

# =========================
# 考试数据抓取（单账号）
# =========================
def fetch_exam(phone, password):
    session    = requests.Session()
    login_data = {
        "phone": phone, "password": password,
        "loginimg": {"imgtitle": "系统", "imgurl": "", "showhead": False}
    }
    try:
        res      = session.post(LOGIN_URL, json=login_data, timeout=15)
        res_json = res.json()
        token    = res_json["data"]["my_token"]
        student  = res_json["data"]["student"]
        stu_id   = student["stu_id"]
        major_id = student["major"]
        name     = student.get("name", "")
        display  = f"{name}({phone})" if name else phone
    except Exception as e:
        log(f"  ❌ [{phone}] 登录失败：{e}")
        return None

    log(f"  ✅ [{display}] 登录成功")

    headers = {"authorization": token,
               "content-type": "application/json;charset=UTF-8"}
    try:
        resp = session.get(EXAM_URL, headers=headers,
                           params={"stuId": stu_id, "majorId": major_id},
                           timeout=15)
        text = resp.text.strip()
        if not text:
            raise ValueError("服务器返回空响应")
        e_all_data = resp.json().get("data", [])
    except Exception as e:
        log(f"  ❌ [{display}] 考试数据获取失败：{e}")
        return None

    rows = []
    for idx, semester_rows in enumerate(e_all_data):
        if idx >= len(ORDERED_SEMESTERS):
            break
        s_name = ORDERED_SEMESTERS[idx]
        if semester_rows:
            for item in semester_rows:
                rows.append({"账号": display, "学期": s_name,
                             "课程名称": item.get("crs_name", ""),
                             "授课老师": item.get("instru_name", ""),
                             "考试成绩": item.get("total", "")})
        else:
            rows.append({"账号": display, "学期": s_name,
                         "课程名称": "无数据", "授课老师": "", "考试成绩": ""})

    log(f"  ✅ [{display}] 完成，{len(rows)} 条记录")
    return pd.DataFrame(rows)

# =========================
# 单账号：带重试
# =========================
def run_with_retry(phone, password):
    for attempt in range(1, MAX_RETRY + 1):
        if stop_flag.is_set():
            return None
        if attempt > 1:
            log(f"  🔄 [{phone}] 第 {attempt} 次重试...")
            for remaining in range(RETRY_WAIT, 0, -1):
                if stop_flag.is_set():
                    return None
                msg_queue.put(("countdown",
                               f"⏳ [{phone}] 重试等待 {remaining} 秒..."))
                time.sleep(1)
            msg_queue.put(("countdown", ""))
            if stop_flag.is_set():
                return None

        df = fetch_exam(phone, password)
        if df is not None:
            return df

    log(f"  ❌ [{phone}] 重试 {MAX_RETRY} 次后仍失败")
    return None

# =========================
# 保存失败账号 Excel（文本格式）
# =========================
def save_failed_excel(failed_accts, save_dir):
    try:
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "失败账号"
        for col in ("A", "B"):
            ws.column_dimensions[col].number_format = "@"
        ws["A1"] = "phone";    ws["A1"].number_format = "@"
        ws["B1"] = "password"; ws["B1"].number_format = "@"
        for r, acct in enumerate(failed_accts, start=2):
            c1 = ws.cell(row=r, column=1, value=acct["phone"])
            c2 = ws.cell(row=r, column=2, value=acct["password"])
            c1.number_format = "@"; c2.number_format = "@"
        fpath = os.path.join(save_dir, "失败账号.xlsx")
        wb.save(fpath)
        log(f"📁 失败账号已保存：{fpath}")
    except Exception as e:
        log(f"⚠️ 失败账号导出出错：{e}")

# =========================
# 主工作线程（批次并发 + 间隔 + ETA）
# =========================
def worker(accounts, interval_sec, concur, save_dir):
    total        = len(accounts)
    all_dfs      = []
    failed_accts = []
    lock         = threading.Lock()
    success      = 0
    fail         = 0

    # 按并发数切分批次
    batches     = [accounts[i:i+concur] for i in range(0, total, concur)]
    n_batches   = len(batches)
    start_time  = time.time()
    done_count  = 0   # 已完成账号数（含失败）

    for b_idx, batch in enumerate(batches, start=1):
        if stop_flag.is_set():
            log("\n⏹ 已手动停止")
            break

        b_size    = len(batch)
        b_start   = done_count + 1
        b_end     = done_count + b_size
        log(f"\n📦 批次 [{b_idx}/{n_batches}]  账号 {b_start}~{b_end}/{total}  （并发 {b_size} 个）")

        # 批次内并发：每个账号一个线程
        batch_results = {}   # phone -> df or None
        threads = []

        def _task(row):
            p  = str(row["phone"]).strip()
            pw = str(row["password"]).strip()
            df = run_with_retry(p, pw)
            with lock:
                batch_results[p] = (df, pw)

        for row in batch:
            t = threading.Thread(target=_task, args=(row,), daemon=True)
            threads.append(t); t.start()
        for t in threads:
            t.join()

        # 汇总结果（保持原始顺序）
        for row in batch:
            p  = str(row["phone"]).strip()
            pw = str(row["password"]).strip()
            df, _ = batch_results.get(p, (None, pw))
            if df is not None:
                all_dfs.append(df)
                success += 1
            else:
                if not stop_flag.is_set():
                    failed_accts.append({"phone": p, "password": pw})
                fail += 1

        done_count += b_size

        # 进度 & ETA
        pct      = int(done_count / total * 95)
        elapsed  = time.time() - start_time
        if done_count > 0:
            eta_sec = elapsed / done_count * (total - done_count)
            eta_str = f"⏱ 预计剩余时间：{fmt_time(eta_sec)}"
        else:
            eta_str = ""
        msg_queue.put(("progress", (
            pct,
            f"进度 {done_count}/{total}  ·  ✅ 成功 {success}  ❌ 失败 {fail}"
        )))
        msg_queue.put(("eta", eta_str))

        # 批次间等待（最后一批不等）
        if b_idx < n_batches and not stop_flag.is_set():
            for remaining in range(int(interval_sec), 0, -1):
                if stop_flag.is_set():
                    break
                msg_queue.put(("countdown",
                               f"⏳ 下一批次将在 {remaining} 秒后开始...  "
                               f"（已完成 {done_count}/{total}）"))
                time.sleep(1)
            msg_queue.put(("countdown", ""))

    # ---- 导出成绩 ----
    if all_dfs:
        log("\n📦 正在导出考试成绩...")
        df_final = pd.concat(all_dfs, ignore_index=True)
        df_final = df_final[["账号", "学期", "课程名称", "授课老师", "考试成绩"]]
        fpath = os.path.join(save_dir, "考试成绩_全部账号.xlsx")
        df_final.to_excel(fpath, index=False)
        log(f"📁 成绩已保存：{fpath}")
    else:
        log("⚠️ 没有任何成绩数据可导出")

    # ---- 导出失败账号 ----
    if failed_accts:
        log(f"\n⚠️ 共 {len(failed_accts)} 个账号最终失败，导出失败账号列表...")
        save_failed_excel(failed_accts, save_dir)
    else:
        log("\n✅ 所有账号均查询成功，无失败账号")

    elapsed_total = time.time() - start_time
    summary = (f"全部 {total} 个账号处理完毕！\n"
               f"✅ 成功 {success} 个    ❌ 失败 {fail} 个\n"
               f"总耗时：{fmt_time(elapsed_total)}")

    if stop_flag.is_set():
        msg_queue.put(("stopped",
                       f"已停止。已处理 {done_count}/{total} 个账号\n"
                       f"✅ 成功 {success}  ❌ 失败 {fail}\n"
                       f"耗时：{fmt_time(elapsed_total)}"))
    else:
        msg_queue.put(("done", summary))

# =========================
# 点击「开始导出」
# =========================
def on_start():
    acc_file = account_path.get().strip()
    save_dir = save_path.get().strip()

    if not acc_file:
        messagebox.showwarning("提示", "请选择账号 Excel 文件"); return
    if not save_dir:
        messagebox.showwarning("提示", "请选择保存路径"); return

    try:
        interval_sec = float(rate_var.get())
        if interval_sec < 0:
            raise ValueError()
    except ValueError:
        messagebox.showwarning("提示", "查询间隔请填写正数（秒）"); return

    try:
        concur = int(concur_var.get())
        if concur < 1:
            raise ValueError()
    except ValueError:
        messagebox.showwarning("提示", "并发数量请填写 ≥ 1 的整数"); return

    try:
        df_acc = pd.read_excel(acc_file, dtype=str, engine="openpyxl")
        df_acc.columns = [c.strip().lower() for c in df_acc.columns]
        if "phone" not in df_acc.columns or "password" not in df_acc.columns:
            messagebox.showerror("格式错误",
                "Excel 须包含 phone 和 password 两列，请下载模板参考。")
            return
        accounts = df_acc[["phone", "password"]].dropna().to_dict("records")
        if not accounts:
            messagebox.showwarning("提示", "账号列表为空"); return
    except Exception as e:
        messagebox.showerror("读取失败", f"无法读取账号文件：{e}"); return

    # 估算总时长（批次数 × 间隔）
    n_batches   = math.ceil(len(accounts) / concur)
    est_sec     = (n_batches - 1) * interval_sec   # 最后批次不等待
    est_str     = fmt_time(est_sec) if est_sec > 0 else "< 1 秒"

    confirm = messagebox.askyesno(
        "确认开始",
        f"共 {len(accounts)} 个账号\n"
        f"并发数：{concur}  →  共 {n_batches} 个批次\n"
        f"批次间隔：{interval_sec} 秒\n"
        f"预计等待时间（不含请求耗时）：{est_str}\n\n"
        f"确认开始？"
    )
    if not confirm:
        return

    log_box.delete("1.0", tk.END)
    progress_var.set(0)
    progress_label.config(text="")
    countdown_label.config(text="")
    eta_label.config(text="")
    stop_flag.clear()
    set_ui_running(True)

    _append_log(f"🚀 共 {len(accounts)} 个账号 | 并发 {concur} | 间隔 {interval_sec}s | "
                f"共 {n_batches} 批次\n")

    threading.Thread(
        target=worker,
        args=(accounts, interval_sec, concur, save_dir),
        daemon=True
    ).start()

# =========================
# 点击「停止」
# =========================
def on_stop():
    if messagebox.askyesno("确认停止", "确定要停止当前查询吗？\n已完成的数据仍会导出。"):
        stop_flag.set()
        countdown_label.config(text="⏹ 正在停止，等待当前批次完成...")

# =========================
# 按钮区
# =========================
btn_frame = tk.Frame(root, bg="#f5f5f5")
btn_frame.pack(pady=10)

start_btn = tk.Button(btn_frame, text="▶  开始导出", command=on_start,
                      bg="#4CAF50", fg="white", height=2, width=16)
start_btn.pack(side="left", padx=8)

stop_btn = tk.Button(btn_frame, text="⏹  停止", command=on_stop,
                     bg="#f44336", fg="white", height=2, width=12,
                     state="disabled")
stop_btn.pack(side="left", padx=8)

root.after(50, poll_queue)
root.mainloop()