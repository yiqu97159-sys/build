import os
import sys
import re
import math
import traceback
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import numpy as np
import warnings

warnings.filterwarnings("ignore")

def get_app_dir():
    """Return the directory where the .exe or .py script resides."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))

def clean_name(val):
    if pd.isna(val):
        return ""
    s = str(val).strip()
    s = re.sub(r"[\(（][^\)）]*离职[^\)）]*[\)）]", "", s)
    s = re.sub(r"\s*[-_—]*\s*离职\s*$", "", s)
    return s.strip()

def parse_shift(shift_str):
    if not shift_str or pd.isna(shift_str):
        return None, None
    s = str(shift_str).strip()
    m = re.search(r"(\d{1,2}):(\d{2})-(次日)?(\d{1,2}):(\d{2})", s)
    if not m:
        return None, None
    in_m = int(m.group(1)) * 60 + int(m.group(2))
    out_m = int(m.group(4)) * 60 + int(m.group(5))
    if m.group(3) or out_m < in_m:
        out_m += 1440
    return in_m, out_m

def parse_clock(t_str, base_in_m=None):
    if not t_str or pd.isna(t_str):
        return None
    s = str(t_str).strip()
    if s in ["", "-", "—", "缺卡", "未打卡", "nan", "NaN"]:
        return None
    is_nd = "次日" in s
    m = re.search(r"(\d{1,2}):(\d{2})", s)
    if not m:
        return None
    mins = int(m.group(1)) * 60 + int(m.group(2))
    if is_nd:
        mins += 1440
    elif base_in_m is not None and base_in_m >= 900 and mins < 480:
        mins += 1440
    return mins

def adjust_late_in_mins(in_m, sched_in_m):
    if in_m is None or sched_in_m is None:
        return in_m
    diff = in_m - sched_in_m
    if diff <= 0:
        return in_m
    elif diff <= 30:
        return sched_in_m
    else:
        return math.ceil(in_m / 60.0) * 60

def run_calculation(daily_path, leave_path, ot_path, patch_path, eff_path, include_pending=True):
    if not daily_path or not os.path.exists(daily_path):
        raise FileNotFoundError("请选择有效的《考勤报表》Excel 文件！")

    raw_daily = pd.read_excel(daily_path, sheet_name="每日统计", header=None)
    cols, last_p = [], ""
    for c in range(raw_daily.shape[1]):
        r2, r3 = raw_daily.iloc[2, c], raw_daily.iloc[3, c]
        if pd.notna(r2):
            last_p = str(r2).strip()
        cols.append(f"{last_p}_{str(r3).strip()}" if pd.notna(r3) else last_p)

    seen, dedup_cols = {}, []
    for col in cols:
        seen[col] = seen.get(col, -1) + 1
        dedup_cols.append(f"{col}_{seen[col]}" if seen[col] > 0 else col)

    df = raw_daily.iloc[4:].copy()
    df.columns = dedup_cols
    df["姓名"] = df["姓名"].apply(clean_name)
    df = df[df["姓名"] != ""].copy()
    df["日期_dt"] = pd.to_datetime("20" + df["日期"].astype(str).str[:8], errors="coerce")
    df["日期_str"] = df["日期_dt"].dt.strftime("%Y-%m-%d")

    eff_map, night_users = {}, set()
    if eff_path and os.path.exists(eff_path):
        raw_eff = pd.read_excel(eff_path, header=None)
        eff_df = raw_eff.iloc[3:, :3].copy()
        eff_df.columns = ["组别", "业务组长", "坐席姓名"]
        eff_df["坐席姓名"] = eff_df["坐席姓名"].apply(clean_name)
        eff_df = eff_df[eff_df["坐席姓名"] != ""].drop_duplicates(subset=["坐席姓名"])
        eff_map = eff_df.set_index("坐席姓名")["组别"].to_dict()
        night_users = set(eff_df[eff_df["组别"].astype(str).str.contains("大夜", na=False)]["坐席姓名"])

    patch_map = {}
    if patch_path and os.path.exists(patch_path):
        df_patch = pd.read_excel(patch_path)
        df_patch["发起人姓名"] = df_patch["发起人姓名"].apply(clean_name)
        if include_pending:
            vp = df_patch[(df_patch["审批状态"] != "已撤销") & (df_patch["审批结果"] != "拒绝")]
        else:
            vp = df_patch[(df_patch["审批状态"] == "完成") & (df_patch["审批结果"] == "同意")]
        for _, r in vp.iterrows():
            t = pd.to_datetime(r["补卡时间"], errors="coerce")
            if pd.notna(t):
                d_str = t.strftime("%Y-%m-%d")
                is_off = ("下班" in str(r.get("补卡班次", ""))) or ("下班" in str(r.get("补卡时间", "")))
                patch_map[(r["发起人姓名"], d_str, "下班" if is_off else "上班")] = t.strftime("%H:%M")

    leave_dict = {}
    if leave_path and os.path.exists(leave_path):
        df_leave = pd.read_excel(leave_path)
        df_leave["发起人姓名"] = df_leave["发起人姓名"].apply(clean_name)
        if include_pending:
            vl = df_leave[(df_leave["审批状态"] != "已撤销") & (df_leave["审批结果"] != "拒绝")]
        else:
            vl = df_leave[(df_leave["审批状态"] == "完成") & (df_leave["审批结果"] == "同意")]
        for _, r in vl.iterrows():
            s_t = pd.to_datetime(r["开始时间"], errors="coerce")
            e_t = pd.to_datetime(r["结束时间"], errors="coerce")
            dur_str = str(r["时长"])
            nums = re.findall(r"[\d.]+", dur_str)
            val = float(nums[0]) if nums else 0.0
            days = val if "天" in dur_str else (val / 8.0 if "小时" in dur_str else 0.0)
            if pd.notna(s_t) and pd.notna(e_t):
                cur, end_d = s_t.normalize(), e_t.normalize()
                span = max(1, (end_d - cur).days + 1)
                per_day = min(1.0, days / span) if span > 1 else min(1.0, days)
                while cur <= end_d:
                    d_s = cur.strftime("%Y-%m-%d")
                    k = (r["发起人姓名"], d_s)
                    leave_dict[k] = min(1.0, leave_dict.get(k, 0.0) + per_day)
                    cur += pd.Timedelta(days=1)

    ot_dict = {}
    if ot_path and os.path.exists(ot_path):
        df_ot = pd.read_excel(ot_path, header=1)
        df_ot["加班人"] = df_ot["加班人"].apply(clean_name)
        if include_pending:
            vo = df_ot[(~df_ot["审批状态"].isin(["已撤销", "已修改"])) & (df_ot["审批结果"] != "拒绝")]
        else:
            vo = df_ot[(df_ot["审批状态"] == "完成") & (df_ot["审批结果"] == "同意")]
        for _, r in vo.iterrows():
            s_t = pd.to_datetime(r["开始时间"], errors="coerce")
            hrs = float(r["时长"]) if pd.notna(r["时长"]) else 0.0
            if pd.notna(s_t):
                d_s = s_t.strftime("%Y-%m-%d")
                k = (r["加班人"], d_s)
                ot_dict[k] = ot_dict.get(k, 0.0) + hrs

    df = df.sort_values(["UserId", "日期_dt"]).reset_index(drop=True)
    prev_has_in = {}

    def calc_row(row):
        name = row["姓名"]
        uid = row["UserId"]
        d_str = row["日期_str"]
        shift = str(row["班次"]) if pd.notna(row["班次"]) else ""

        patched_in = False
        patched_out = False
        in_val = row["上班1打卡时间"]
        out_val = row["下班1打卡时间"]

        if (pd.isna(in_val) or str(in_val).strip() == "") and (name, d_str, "上班") in patch_map:
            in_val = patch_map[(name, d_str, "上班")]
            patched_in = True
        if (pd.isna(out_val) or str(out_val).strip() == "") and (name, d_str, "下班") in patch_map:
            out_val = patch_map[(name, d_str, "下班")]
            patched_out = True

        has_in = pd.notna(in_val) and str(in_val).strip() != ""
        has_out = pd.notna(out_val) and str(out_val).strip() != ""

        sched_in_m, sched_out_m = parse_shift(shift)
        has_schedule = (sched_in_m is not None and sched_out_m is not None)

        raw_in_m = parse_clock(in_val, sched_in_m)
        out_m = parse_clock(out_val, sched_in_m)
        if raw_in_m is not None and out_m is not None and out_m < raw_in_m:
            out_m += 1440

        eff_in_m = raw_in_m
        late_tag = ""
        if has_schedule and raw_in_m is not None and raw_in_m > sched_in_m:
            diff_m = raw_in_m - sched_in_m
            eff_in_m = adjust_late_in_mins(raw_in_m, sched_in_m)
            if diff_m <= 30:
                late_tag = f"(迟到{diff_m}分<=30分按排班算)"
            else:
                hh = (eff_in_m // 60) % 24
                mm = eff_in_m % 60
                late_tag = f"(迟到{diff_m}分>30分按{hh:02d}:{mm:02d}算)"

        if pd.notna(row["工作时长"]) and str(row["工作时长"]).strip() != "":
            work_h = float(row["工作时长"]) / 60.0
        elif raw_in_m is not None and out_m is not None:
            work_h = (out_m - raw_in_m) / 60.0
        else:
            work_h = 0.0

        leave_d = leave_dict.get((name, d_str), 0.0)
        ot_h = ot_dict.get((name, d_str), 0.0)
        ot_d = ot_h / 8.0
        is_big_night = (name in night_users) or ("大夜" in str(row.get("部门", ""))) or ("E23" in shift)
        had_prev_in = prev_has_in.get(uid, False)
        prev_has_in[uid] = has_in

        patch_tag = ""
        if patched_in and patched_out:
            patch_tag = "[补上下卡]"
        elif patched_in:
            patch_tag = "[补上班卡]"
        elif patched_out:
            patch_tag = "[补下班卡]"

        if work_h > 15:
            if is_big_night and had_prev_in:
                return pd.Series([0.0, f"异常出勤(大夜下班卡){patch_tag}"])
            elif has_in and has_out:
                return pd.Series([1.0, f"正常出勤(>15h){patch_tag}"])

        if has_schedule:
            if not has_in:
                if not has_out:
                    return pd.Series([0.0, f"未出勤/缺卡{patch_tag}"])
                elif out_m is not None and out_m > sched_out_m:
                    return pd.Series([1.0, f"缺卡{patch_tag}"])
                else:
                    return pd.Series([0.0, f"上班缺卡且早退{patch_tag}"])
            elif eff_in_m <= sched_in_m:
                if not has_out:
                    return pd.Series([0.0, f"下班缺卡{patch_tag}{late_tag}"])
                elif out_m < sched_out_m:
                    if leave_d > 0:
                        return pd.Series([max(0.0, 1.0 - leave_d), f"请假{patch_tag}{late_tag}"])
                    elif late_tag:
                        val = max(0.0, ((out_m - sched_in_m) / 60.0 - 1.0) / 8.0)
                        return pd.Series([val, f"迟到折算{patch_tag}{late_tag}"])
                    elif work_h >= 9:
                        return pd.Series([1.0, f"班次异常{patch_tag}"])
                    else:
                        return pd.Series([max(0.0, (work_h - 1.0) / 8.0), f"早退折算{patch_tag}"])
                else:
                    remark = f"迟到按排班{patch_tag}{late_tag}" if late_tag else f"正常{patch_tag}"
                    return pd.Series([1.0, remark])
            else:
                if not has_out:
                    return pd.Series([0.0, f"下班缺卡{patch_tag}{late_tag}"])
                if leave_d > 0:
                    return pd.Series([max(0.0, 1.0 - leave_d), f"请假{patch_tag}{late_tag}"])
                adj_hours = max(0.0, (out_m - eff_in_m) / 60.0)
                if adj_hours >= 9:
                    return pd.Series([1.0, f"整点起算足时{patch_tag}{late_tag}"])
                else:
                    val = max(0.0, min(1.0, adj_hours / 8.0))
                    return pd.Series([val, f"整点起算折算{adj_hours:.1f}h{patch_tag}{late_tag}"])
        else:
            if not has_in or not has_out:
                return pd.Series([0.0, f"无排班未出勤{patch_tag}"])
            if work_h >= 9:
                return pd.Series([0.0, f"无排班全天加班{patch_tag}"]) if ot_h >= 1 else pd.Series([1.0, f"无排班正常{patch_tag}"])
            else:
                if ot_h >= 1:
                    return pd.Series([1.0, f"无排班加班出勤{patch_tag}"])
                elif 0 < ot_h < 1:
                    val = ot_d if (work_h / 8.0) >= ot_d else (work_h / 8.0)
                    return pd.Series([val, f"无排班小时加班折算{patch_tag}"])
                else:
                    if leave_d > 0:
                        return pd.Series([max(0.0, 1.0 - leave_d), f"请假{patch_tag}"])
                    else:
                        return pd.Series([max(0.0, (work_h - 1.0) / 8.0), f"无排班工时折算{patch_tag}"])

    df[["实际出勤天数", "核算备注"]] = df.apply(calc_row, axis=1)
    df["人效组别"] = df["姓名"].map(eff_map).fillna("未匹配")

    summary = df.groupby(["UserId", "姓名", "人效组别", "部门"], dropna=False).agg(
        核算实际出勤天数=("实际出勤天数", "sum"),
        满勤天数=("实际出勤天数", lambda s: (s == 1.0).sum()),
        折算天数次数=("实际出勤天数", lambda s: ((s > 0) & (s < 1.0)).sum()),
        迟到处理次数=("核算备注", lambda s: s.str.contains("迟到|整点起算").sum()),
        缺卡次数=("核算备注", lambda s: s.str.contains("缺卡").sum()),
        异常明细=("核算备注", lambda s: "；".join([f"{k}({v})" for k, v in s[~s.str.startswith("正常") & ~s.str.startswith("无排班未出勤")].value_counts().items()]))
    ).reset_index()
    summary["核算实际出勤天数"] = summary["核算实际出勤天数"].round(2)
    summary = summary.sort_values(["人效组别", "核算实际出勤天数"], ascending=[True, False]).reset_index(drop=True)
    detail = df[["UserId", "姓名", "人效组别", "部门", "日期_str", "班次", "上班1打卡时间", "下班1打卡时间", "工作时长", "实际出勤天数", "核算备注"]].rename(columns={"日期_str": "日期"})
    return summary, detail

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("考勤智能计算系统（独立桌面版）")
        self.geometry("960x640")
        self.vars = {}
        self.summary_df = None
        self.detail_df = None
        self._build_ui()
        self._auto_fill_files()

    def _auto_fill_files(self):
        base = get_app_dir()
        if not os.path.exists(base):
            return
        files = [f for f in os.listdir(base) if f.endswith((".xlsx", ".xls")) and not f.startswith("~$")]
        for f in files:
            full = os.path.join(base, f)
            if "考勤报表" in f and not self.vars["daily"].get():
                self.vars["daily"].set(full)
            elif "请假" in f and not self.vars["leave"].get():
                self.vars["leave"].set(full)
            elif "加班" in f and not self.vars["ot"].get():
                self.vars["ot"].set(full)
            elif "补卡" in f and not self.vars["patch"].get():
                self.vars["patch"].set(full)
            elif "人效" in f and not self.vars["eff"].get():
                self.vars["eff"].set(full)

    def _build_ui(self):
        pad = {"padx": 10, "pady": 5}
        f_top = ttk.LabelFrame(self, text="1. 基础数据表格（自动识别同目录表格，自动清洗“离职”后缀）")
        f_top.pack(fill="x", **pad)

        items = [
            ("daily", "考勤报表 (每日统计)："),
            ("leave", "请假表："),
            ("ot", "加班表："),
            ("patch", "补卡申请表："),
            ("eff", "人效表（可选）："),
        ]
        for idx, (key, label) in enumerate(items):
            ttk.Label(f_top, text=label, width=22).grid(row=idx, column=0, sticky="w", padx=6, pady=3)
            var = tk.StringVar()
            self.vars[key] = var
            ttk.Entry(f_top, textvariable=var, width=72).grid(row=idx, column=1, padx=4, pady=3)
            ttk.Button(f_top, text="浏览...", command=lambda k=key: self._pick(k)).grid(row=idx, column=2, padx=4, pady=3)

        f_opt = ttk.Frame(self)
        f_opt.pack(fill="x", **pad)
        self.pending_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(f_opt, text="计入“审批中”单据（口径B）", variable=self.pending_var).pack(side="left", padx=6)
        ttk.Button(f_opt, text="▶ 开始按人维度计算", command=self._calc).pack(side="left", padx=12)
        ttk.Button(f_opt, text="💾 导出 Excel 汇总结果", command=self._export).pack(side="left", padx=6)

        cols = ("姓名", "人效组别", "核算实际出勤天数", "满勤天数", "折算天数次数", "迟到处理次数", "异常明细")
        frame_tree = ttk.Frame(self)
        frame_tree.pack(fill="both", expand=True, **pad)
        self.tree = ttk.Treeview(frame_tree, columns=cols, show="headings", height=16)
        vsb = ttk.Scrollbar(frame_tree, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=240 if c == "异常明细" else 110, anchor="center")
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

    def _pick(self, key):
        p = filedialog.askopenfilename(filetypes=[("Excel 文件", "*.xlsx *.xls")])
        if p:
            self.vars[key].set(p)

    def _calc(self):
        try:
            s_df, d_df = run_calculation(
                self.vars["daily"].get(),
                self.vars["leave"].get(),
                self.vars["ot"].get(),
                self.vars["patch"].get(),
                self.vars["eff"].get(),
                self.pending_var.get()
            )
            self.summary_df, self.detail_df = s_df, d_df
            for item in self.tree.get_children():
                self.tree.delete(item)
            for _, r in s_df.iterrows():
                self.tree.insert("", "end", values=[r[c] for c in self.tree["columns"]])
            messagebox.showinfo("计算完成", f"共核算 {len(s_df)} 名员工的实际出勤天数！")
        except Exception as e:
            messagebox.showerror("计算失败", f"{e}\n\n{traceback.format_exc(limit=2)}")

    def _export(self):
        if self.summary_df is None:
            messagebox.showwarning("提示", "请先点击“开始按人维度计算”！")
            return
        save_p = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialdir=get_app_dir(),
            initialfile="员工实际出勤天数汇总.xlsx",
            filetypes=[("Excel 文件", "*.xlsx")]
        )
        if save_p:
            with pd.ExcelWriter(save_p, engine="openpyxl") as writer:
                self.summary_df.to_excel(writer, sheet_name="按人维度汇总", index=False)
                self.detail_df.to_excel(writer, sheet_name="每日核算明细", index=False)
            messagebox.showinfo("导出成功", f"已成功保存至：\n{save_p}")

if __name__ == "__main__":
    app = App()
    app.mainloop()
