#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
主界面 - 通道查询、编辑、批量修改、Excel导入导出
v7.13.4 - 列头筛选面板“全选”只选中过滤后的可见值
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog
import hashlib
import requests
import threading
from datetime import datetime
import os
import json
from concurrent.futures import ThreadPoolExecutor, as_completed

# 尝试导入 openpyxl（非必需，但导出/导入需要）
try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

from progress_dialog import ProgressDialog

# Excel 导出行颜色：在线=浅绿，离线=浅红
EXCEL_ON_COLOR = "C8E6C9"
EXCEL_OFF_COLOR = "FFCDD2"


def apply_excel_row_status(ws, row_idx, ncols, is_online):
    """按在线/离线给 Excel 数据行整行填充颜色"""
    if not HAS_OPENPYXL:
        return
    color = EXCEL_ON_COLOR if is_online else EXCEL_OFF_COLOR
    fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
    for c in range(1, ncols + 1):
        ws.cell(row=row_idx, column=c).fill = fill

# ========== 导入列选择 ==========
IMPORT_COLUMNS = [
    ("name",        "通道名称",     3),
    ("gbDeviceId",  "设备国标编号",  2),
    ("gbName",      "通道国标名称",  4),
    ("civilCode",   "行政区域",     6),
    ("gbLongitude", "经度",         7),
    ("gbLatitude",  "纬度",         8),
    ("gbManufacturer","厂家",       9),
    ("gbModel",     "型号",        11),
    ("gbOwner",     "归属",        12),
    ("gbAddress",   "地址",        13),
    ("gbPassword",  "密码",        14),
]

class ImportColumnSelectDialog:
    """导入列选择弹窗 — 用户勾选需要修改的列"""
    def __init__(self, parent):
        self.result = None
        win = tk.Toplevel(parent)
        win.title("选择要修改的列")
        win.geometry("320x420")
        win.resizable(False, False)
        win.transient(parent)
        win.grab_set()
        win.focus_force()
        # 居中
        win.update_idletasks()
        x = parent.winfo_rootx() + (parent.winfo_width() - 320) // 2
        y = parent.winfo_rooty() + (parent.winfo_height() - 420) // 2
        win.geometry(f"+{x}+{y}")

        self.vars = {}
        frm = ttk.Frame(win, padding=10)
        frm.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frm, text="导入时将更新勾选的列:", font=("Microsoft YaHei", 10, "bold")
                  ).pack(anchor=tk.W, pady=(0, 5))
        ttk.Label(frm, text="未勾选的列将保持原值不变",
                  font=("Microsoft YaHei", 8), foreground="gray").pack(anchor=tk.W, pady=(0, 8))

        for key, label, _ in IMPORT_COLUMNS:
            var = tk.BooleanVar(value=True)
            self.vars[key] = var
            ttk.Checkbutton(frm, text=label, variable=var).pack(anchor=tk.W, pady=1)

        ttk.Separator(frm, orient="horizontal").pack(fill=tk.X, pady=10)

        btn_frame = ttk.Frame(frm)
        btn_frame.pack(fill=tk.X)

        def toggle_all():
            state = not self._all_checked()
            for v in self.vars.values():
                v.set(state)
            all_btn.configure(text="全选" if not state else "取消全选")

        all_btn = ttk.Button(btn_frame, text="取消全选", command=toggle_all, width=10)
        all_btn.pack(side=tk.LEFT)

        def on_ok():
            self.result = {k for k, v in self.vars.items() if v.get()}
            win.destroy()

        def on_cancel():
            self.result = None
            win.destroy()

        ttk.Button(btn_frame, text="确定", command=on_ok, width=8).pack(side=tk.RIGHT, padx=(5, 0))
        ttk.Button(btn_frame, text="取消", command=on_cancel, width=8).pack(side=tk.RIGHT)

        win.protocol("WM_DELETE_WINDOW", on_cancel)
        win.wait_window()

    def _all_checked(self):
        return all(v.get() for v in self.vars.values())


class MainApplication:
    def __init__(self, root, token, user_info, host):
        self.root = root
        self.access_token = token
        self.login_user = user_info
        self.server_host = tk.StringVar(value=host)

        self.root.title("WVP通道管理工具 v7.2 by Xiaoabiao")
        self.root.geometry("1200x800")
        self.root.minsize(1000, 650)
        self.root.resizable(True, True)

        # 设备列表相关
        self.all_devices = []           # 全部设备列表
        self.selected_device_id = None  # 当前选中的设备ID
        self.selected_device_name = ""
        self.selected_device_status = ""

        self.status_text = tk.StringVar(value=f"已登录: {user_info.get('username', '')}")
        self.page_num = 1
        self.page_size = 50000
        self.total_channels = 0
        self.all_channels = []
        self.item_to_channel = {}

        self.edit_entry = None
        self.edit_item = None
        self.edit_column = None

        self.check_vars = {}
        self.select_all_var = tk.BooleanVar(value=False)

        # 设备列表复选框
        self.dev_check_vars = {}

        self.progress = None          # 进度弹窗实例
        self.max_workers = 8          # 并发线程数（可自定义）

        # 总表相关
        self.summary_cache = []       # 缓存数据列表
        self.summary_cache_file = os.path.join(
            os.path.dirname(os.path.abspath(__file__)), "summary_cache.json")
        self.summary_win = None       # 总表窗口
        self.summary_tree_cache = None  # 缓存表 Treeview
        self.summary_tree_live = None   # 实时表 Treeview
        self.summary_notebook = None    # 选项卡
        self.summary_status_var = None
        self.summary_last_gen_time = None
        # 自动加载缓存
        self._load_summary_cache()

        self.setup_styles()
        self.build_ui()
        # 登录后自动查询设备列表
        self.root.after(500, self.do_query_devices)
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    def setup_styles(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Treeview", rowheight=26, font=("Microsoft YaHei", 9))
        style.configure("Treeview.Heading", font=("Microsoft YaHei", 10, "bold"))
        style.configure("TButton", font=("Microsoft YaHei", 9))
        style.configure("TLabel", font=("Microsoft YaHei", 9))
        style.configure("TEntry", font=("Microsoft YaHei", 9))

    def build_ui(self):
        # 顶栏
        top_bar = ttk.Frame(self.root)
        top_bar.pack(fill=tk.X, padx=10, pady=(5, 0))
        ttk.Label(top_bar, text=f"  {self.login_user.get('username', '')}",
                  font=("Microsoft YaHei", 10, "bold")).pack(side=tk.LEFT)
        self.thread_btn = ttk.Button(top_bar, text=f"并发: {self.max_workers}",
                                      command=self.set_max_workers, width=10)
        self.thread_btn.pack(side=tk.RIGHT, padx=5)
        ttk.Button(top_bar, text="退出登录", command=self.logout).pack(side=tk.RIGHT, padx=5)
        ttk.Button(top_bar, text="🔁 重复编码",
                   command=self.show_duplicate_codes).pack(side=tk.RIGHT, padx=5)
        ttk.Separator(self.root, orient='horizontal').pack(fill=tk.X, padx=10, pady=(2, 0))

        # ========== 主内容区域：左侧设备列表 + 右侧通道列表 ==========
        main_pw = ttk.PanedWindow(self.root, orient=tk.HORIZONTAL)
        main_pw.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        # ----- 左侧：设备列表 -----
        left_frame = ttk.LabelFrame(main_pw, text=" 国标设备列表 ", padding=5)
        main_pw.add(left_frame, weight=1)  # 较小的权重

        # 设备列表顶栏（按钮横排）
        dev_toolbar = ttk.Frame(left_frame)
        dev_toolbar.pack(fill=tk.X, pady=(0, 5))
        ttk.Button(dev_toolbar, text=" 刷新设备", command=self.do_query_devices, width=12).pack(side=tk.LEFT, padx=(0, 3))
        ttk.Button(dev_toolbar, text=" 导出勾选通道", command=self.export_selected_devices, width=14).pack(side=tk.LEFT, padx=3)
        ttk.Button(dev_toolbar, text=" 导入通道Excel", command=self.import_device_excel, width=14).pack(side=tk.LEFT, padx=3)
        ttk.Button(dev_toolbar, text=" 一键导入文件夹", command=self.batch_import_by_folder, width=16).pack(side=tk.LEFT, padx=3)
        ttk.Button(dev_toolbar, text=" 导入模板", command=self.download_import_template, width=10).pack(side=tk.LEFT, padx=3)
        ttk.Button(dev_toolbar, text=" 📋 生成总表", command=self.generate_summary_table, width=12).pack(side=tk.LEFT, padx=3)
        self.dev_count_var = tk.StringVar(value="设备数: -")
        ttk.Label(dev_toolbar, textvariable=self.dev_count_var, foreground="gray").pack(side=tk.RIGHT, padx=5)

        # 搜索栏：回车=按设备名过滤；按钮=按设备名开通道 / 搜通道名
        search_row = ttk.Frame(left_frame)
        search_row.pack(fill=tk.X, pady=(0, 4))
        ttk.Label(search_row, text="🔍", font=("Microsoft YaHei", 11)).pack(side=tk.LEFT)
        # 按钮先靠右打包，避免窗口变窄时被挤出可视区域
        ttk.Button(search_row, text="重复编码", width=9,
                   command=self.show_duplicate_codes).pack(side=tk.RIGHT, padx=(4, 0))
        ttk.Button(search_row, text="清除", width=6,
                   command=self._clear_search).pack(side=tk.RIGHT, padx=(4, 0))
        self.search_invert_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(search_row, text="反选", variable=self.search_invert_var,
                        command=self._on_invert_toggle).pack(side=tk.RIGHT, padx=(4, 0))
        ttk.Button(search_row, text="搜通道名/编码", width=12,
                   command=self._search_channel_names).pack(side=tk.RIGHT, padx=(4, 0))
        ttk.Button(search_row, text="按设备名开通道", width=14,
                   command=self._open_channels_for_devices).pack(side=tk.RIGHT, padx=(4, 0))
        self.search_var = tk.StringVar()
        self.search_entry = ttk.Entry(search_row, textvariable=self.search_var,
                                      font=("Microsoft YaHei", 9))
        self.search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(4, 4))
        # ① 回车：只按设备名过滤第一层设备列表
        self.search_entry.bind("<Return>", lambda e: self._search_devices_only())
        # 搜索状态
        self._search_timer = None
        self._search_seq = 0
        self._last_search_action = None
        self._dev_all_items = []
        self.search_result_win = None
        self.search_result_tree = None
        self.search_status_var = None
        self.search_result_map = {}
        self.search_col_filters = {}

        # 设备列表（带复选框 + 状态/型号/厂家）
        dev_tree_frame = ttk.Frame(left_frame)
        dev_tree_frame.pack(fill=tk.BOTH, expand=True)
        dev_tree_frame.grid_rowconfigure(0, weight=1)
        dev_tree_frame.grid_columnconfigure(0, weight=1)

        dev_columns = ("☐", "设备ID", "名称", "状态", "型号", "厂家")
        self.dev_tree = ttk.Treeview(dev_tree_frame, columns=dev_columns, show="headings",
                                      selectmode="browse", height=15)
        dev_col_widths = {"☐": 30, "设备ID": 160, "名称": 120, "状态": 55, "型号": 80, "厂家": 80}
        for col in dev_columns:
            w = dev_col_widths.get(col, 80)
            self.dev_tree.heading(col, text=col)
            self.dev_tree.column(col, width=w, anchor=tk.CENTER, minwidth=w)
        # 在线/离线状态颜色区分
        self.dev_tree.tag_configure("dev_online", background="#E8F5E9", foreground="#1B5E20")
        self.dev_tree.tag_configure("dev_offline", background="#FFEBEE", foreground="#B71C1C")
        # 点击 ☐ 表头 = 全选/取消全选
        self.dev_tree.heading("#1", command=self.toggle_dev_select_all)

        dev_vsb = ttk.Scrollbar(dev_tree_frame, orient=tk.VERTICAL, command=self.dev_tree.yview)
        self.dev_tree.configure(yscrollcommand=dev_vsb.set)
        self.dev_tree.grid(row=0, column=0, sticky="nsew")
        dev_vsb.grid(row=0, column=1, sticky="ns")

        self.dev_tree.bind("<Double-1>", self.on_device_double_click)
        self.dev_tree.bind("<Button-1>", self.on_dev_checkbox_click)

        # 底部状态栏
        self.statusbar_var = tk.StringVar(value="就绪")
        statusbar = ttk.Label(self.root, textvariable=self.statusbar_var, relief=tk.SUNKEN,
                              anchor=tk.W, font=("Microsoft YaHei", 8), padding=(5, 2))
        statusbar.pack(side=tk.BOTTOM, fill=tk.X)

        self.update_ui_state()

    # ---------- UI 状态 ----------
    def update_ui_state(self):
        # UI已精简，暂无动态控件需要更新
        pass

    def set_statusbar(self, msg):
        self.statusbar_var.set(f"{msg}  [{datetime.now().strftime('%H:%M:%S')}]")

    def _show_progress(self, title, total):
        """显示进度弹窗"""
        if self.progress:
            try:
                self.progress.close()
            except:
                pass
        self.progress = ProgressDialog(self.root, title, total)

    def _close_progress(self):
        if self.progress:
            try:
                self.progress.close()
            except:
                pass
            self.progress = None

    def set_max_workers(self):
        """弹窗修改并发线程数"""
        val = simpledialog.askinteger("并发设置",
            f"当前并发线程数: {self.max_workers}\n请输入新的数值（1-32）:",
            initialvalue=self.max_workers, minvalue=1, maxvalue=32, parent=self.root)
        if val:
            self.max_workers = val
            self.thread_btn.configure(text=f"并发: {self.max_workers}")
            self.set_statusbar(f"并发线程数已设为 {self.max_workers}")

    def show_column_select_dialog(self):
        """弹出导入列选择对话框，返回选中的字段名集合；取消返回 None"""
        dlg = ImportColumnSelectDialog(self.root)
        return dlg.result

    # ========== 搜索（①设备名过滤 ②按设备名开通道 ③搜通道名）==========

    def _clear_search(self):
        self.search_var.set("")
        self._filter_device_list("")
        self._close_search_results()
        self.set_statusbar("已清除搜索")

    def _on_invert_toggle(self):
        """反选搜索开关：切换后如有关键字则按上次搜索方式重跑"""
        on = bool(self.search_invert_var.get())
        self.set_statusbar("反选搜索：" + ("开启（显示不含关键字的）" if on else "关闭"))
        if self.search_var.get().strip() and getattr(self, "_last_search_action", None):
            try:
                self._last_search_action()
            except Exception:
                pass

    def _search_devices_only(self):
        """① 第一层：回车按设备名模糊过滤设备列表（反选=排除关键字）"""
        self._last_search_action = self._search_devices_only
        kw = self.search_var.get().strip()
        self._filter_device_list(kw)
        if kw:
            shown = len(self.dev_tree.get_children())
            verb = "不含" if self.search_invert_var.get() else "包含"
            self.set_statusbar(f"设备名{verb} “{kw}” 的共 {shown} 台")
        else:
            self.set_statusbar("已清除设备搜索")

    def _search_channel_names(self):
        """③ 按钮：搜索通道名称/编码（纯数字=编码）；反选=排除关键字"""
        self._last_search_action = self._search_channel_names
        kw = self.search_var.get().strip()
        if not kw:
            messagebox.showwarning("提示", "请先输入要搜索的通道名称/编码关键字")
            return
        invert = bool(self.search_invert_var.get())
        self._search_seq += 1
        seq = self._search_seq
        mode = "反选" if invert else "搜索"
        self.set_statusbar(f"正在{mode}: {kw} ...")
        threading.Thread(target=self._search_channels_worker,
                         args=(kw, seq, invert), daemon=True).start()

    def _open_channels_for_devices(self):
        """② 按钮：按设备名模糊匹配，打开这些设备下的全部通道（反选=排除关键字）"""
        self._last_search_action = self._open_channels_for_devices
        kw = self.search_var.get().strip()
        if not kw:
            messagebox.showwarning("提示", "请先输入设备名称关键字")
            return
        if not self.all_devices:
            messagebox.showwarning("提示", "请先刷新设备列表")
            return
        invert = bool(self.search_invert_var.get())
        kw_l = kw.lower()
        matched = []
        for d in self.all_devices:
            hit = kw_l in str(d.get("name") or "").lower()
            if ((not hit) if invert else hit):
                matched.append(d)
        if not matched:
            messagebox.showinfo("提示",
                f"没有设备名{'不含' if invert else '包含'} “{kw}” 的设备")
            return
        if len(matched) > 30:
            if not messagebox.askyesno("确认",
                    f"匹配到 {len(matched)} 台设备，加载全部通道可能较慢，是否继续？"):
                return
        self.set_statusbar(f"正在加载 {len(matched)} 台设备的通道...")
        threading.Thread(target=self._load_devices_channels_worker,
                         args=(kw, matched, invert), daemon=True).start()

    def _load_devices_channels_worker(self, kw, matched, invert=False):
        """后台：并发加载匹配设备下的全部通道"""
        rows = []
        total = len(matched)
        done = [0]

        def fetch(dev):
            try:
                chans, _ = self._concurrent_channel_query(dev.get("deviceId", ""))
            except Exception:
                chans = []
            return dev, chans

        try:
            with ThreadPoolExecutor(max_workers=min(4, max(1, self.max_workers))) as ex:
                for dev, chans in ex.map(fetch, matched):
                    for ch in chans:
                        ch["_device_id"] = dev.get("deviceId", "")
                        ch["_device_name"] = dev.get("name", "")
                        rows.append(ch)
                    done[0] += 1
                    self.root.after(0, lambda d=done[0], t=total:
                        self.set_statusbar(f"加载设备通道 {d}/{t}..."))
        except Exception as e:
            self.root.after(0, lambda e=e: messagebox.showerror("失败", f"加载通道失败: {e}"))
            return
        if not rows:
            self.root.after(0, lambda: messagebox.showinfo("提示", "匹配到的设备下没有通道"))
            return
        self._search_seq += 1
        seq = self._search_seq
        self.root.after(0, lambda: self._show_search_results(
            kw, rows, seq, source="设备名", invert=invert))

    def _filter_device_list(self, kw):
        """第一层：按设备名称模糊过滤（反选=排除关键字）；空关键字恢复全部"""
        kw_l = kw.lower()
        invert = bool(getattr(self, "search_invert_var", None) and self.search_invert_var.get())
        for item in getattr(self, "_dev_all_items", []):
            if not self.dev_tree.exists(item):
                continue
            if not kw_l:
                self.dev_tree.reattach(item, "", "end")
                continue
            vals = self.dev_tree.item(item, "values")
            # ① 第一层只按设备名称(第3列,索引2)模糊匹配
            hit = len(vals) > 2 and kw_l in str(vals[2]).lower()
            match = (not hit) if invert else hit
            if match:
                self.dev_tree.reattach(item, "", "end")
            else:
                self.dev_tree.detach(item)
        if kw_l:
            shown = len(self.dev_tree.get_children())
            self.dev_count_var.set(f"{'反选匹配' if invert else '匹配'}设备: {shown}")
        elif self.all_devices:
            self.dev_count_var.set(f"设备数: {len(self.all_devices)}")
        # 过滤后表头勾选状态只反映当前可见项
        try:
            self._update_dev_header()
        except Exception:
            pass

    def _search_channels_worker(self, kw, seq, invert=False):
        """后台拉取全部通道，按通道名/国标编码模糊过滤（invert=反选排除）"""
        host = self.server_host.get().strip().rstrip('/')
        headers = {"Accept": "*/*", "access-token": self.access_token}
        url = f"{host}/api/common/channel/list"
        rows_all = []
        try:
            first = requests.get(url, headers=headers,
                                 params={"page": 1, "count": 1000, "query": ""},
                                 timeout=30).json()
            if first.get("code") == 0:
                data = first.get("data", {}) or {}
                rows_all = list(data.get("list", []) or [])
                total = data.get("total", 0) or len(rows_all)
                pages = (total + 999) // 1000
                if pages > 1:
                    def fetch(pg):
                        try:
                            d = requests.get(url, headers=headers,
                                             params={"page": pg, "count": 1000, "query": ""},
                                             timeout=30).json()
                            if d.get("code") == 0:
                                return (d.get("data", {}) or {}).get("list", []) or []
                        except Exception:
                            pass
                        return []
                    with ThreadPoolExecutor(max_workers=min(4, max(1, self.max_workers))) as ex:
                        for lst in ex.map(fetch, range(2, pages + 1)):
                            rows_all.extend(lst)
        except Exception:
            rows_all = []
        kw_l = kw.lower()
        if kw.isdigit():
            # 纯数字：按国标编码（gbDeviceId / deviceId）模糊搜索
            def hit(r):
                return (kw_l in str(r.get("gbDeviceId") or "").lower()
                        or kw_l in str(r.get("deviceId") or "").lower())
            source, field = "国标编码", "gbDeviceId"
        else:
            # 非数字：按修改后名称(gbName)模糊搜索
            def hit(r):
                return kw_l in str(r.get("gbName") or "").lower()
            source, field = "通道名", "gbName"
        rows = [r for r in rows_all if ((not hit(r)) if invert else hit(r))]
        self.root.after(0, lambda: self._show_search_results(
            kw, rows, seq, source=source, match_field=field, invert=invert))

    def _device_of_channel(self, ch):
        """根据通道的 dataDeviceId 找到所属国标设备"""
        # 本地缓存兜底行自带设备信息
        if ch.get("_device_id") or ch.get("_device_name"):
            return {"deviceId": ch.get("_device_id", ""),
                    "name": ch.get("_device_name", "")}
        did = ch.get("dataDeviceId")
        if did in (None, "", 0):
            return None
        for dev in self.all_devices:
            if str(dev.get("id", "")) == str(did):
                return dev
        return None

    def _search_local_cache(self, kw, match_field=None, invert=False):
        """服务端没搜到时，退回本地缓存的通道（invert=反选排除）"""
        kw_l = kw.lower()
        out = []
        for row in getattr(self, "summary_cache", []) or []:
            if match_field == "gbName":
                hay = str(row.get("gbName") or "")
            elif match_field == "gbDeviceId":
                hay = " ".join(str(row.get(k) or "") for k in ("gbDeviceId", "device_id"))
            else:
                hay = " ".join(str(row.get(k, "")) for k in (
                    "device_name", "device_id", "gbDeviceId", "name", "gbName", "civilCode"))
            hit = kw_l in hay.lower()
            if ((not hit) if invert else hit):
                out.append({
                    "gbId": row.get("id", ""),
                    "gbDeviceId": row.get("gbDeviceId", "") or row.get("device_id", ""),
                    "gbName": row.get("gbName", "") or row.get("name", ""),
                    "gbCivilCode": row.get("civilCode", ""),
                    "gbManufacturer": row.get("gbManufacturer", ""),
                    "_device_name": row.get("device_name", ""),
                    "_device_id": row.get("device_id", ""),
                })
        return out

    def _show_search_results(self, kw, rows, seq, source="", match_field=None, invert=False):
        if seq != self._search_seq:
            return  # 已有更新的搜索，丢弃过期结果
        from_cache = False
        if not rows:
            rows = self._search_local_cache(kw, match_field, invert)
            from_cache = bool(rows)
        if not rows:
            self._close_search_results()
            self.set_statusbar(f"未找到与 '{kw}' 匹配的通道")
            return
        if self.search_result_win is None or not self.search_result_win.winfo_exists():
            self._create_search_result_window()
        suffix = "（本地缓存）" if from_cache else ""
        if invert:
            suffix += "（反选）"
        src = f"{source} " if source else ""
        self.search_result_win.title(
            f"搜索结果 - {src}“{kw}”  (匹配 {len(rows)} 条通道{suffix})")
        tree = self.search_result_tree
        tree.delete(*tree.get_children())
        self.search_result_map.clear()
        self.search_col_filters = {}
        for ch in rows:
            dev = self._device_of_channel(ch)
            dev_name = dev.get("name", "") if dev else ""
            dev_id = dev.get("deviceId", "") if dev else ""
            # 兼容两种数据源：全局通道(gb前缀) / 设备通道(短字段)
            ch_code = ch.get("gbDeviceId") or ch.get("deviceId") or dev_id or ""
            ch_name = ch.get("gbName") or ch.get("name") or ""
            ch_civil = ch.get("gbCivilCode") or ch.get("civilCode") or ""
            ch_mfr = ch.get("gbManufacturer") or ch.get("manufacturer") or ""
            item = tree.insert("", tk.END, values=(
                dev_name, dev_id,
                ch_name,
                ch_code,
                ch_civil,
                ch_mfr,
                ch.get("gbId") or ch.get("id") or "",
            ))
            self.search_result_map[item] = (dev_id, dev_name, ch_code)
        self.search_result_win.deiconify()
        self.search_result_win.lift()
        if self.search_status_var:
            self.search_status_var.set(
                f"匹配 {len(rows)} 条通道{suffix} · 双击查看该设备的完整通道列表")
        self.set_statusbar(f"搜索 {src}'{kw}': {len(rows)} 条通道匹配{suffix}")
        # 新结果默认无列筛选，刷新列头
        try:
            self._apply_column_filters()
        except Exception:
            pass

    def _open_column_filter(self, col):
        """打开某列的 Excel 式值筛选：勾选值 + 计数 + 关键字过滤"""
        tree = getattr(self, "search_result_tree", None)
        if not tree:
            return
        cols = list(tree["columns"])
        if col not in cols:
            return
        idx = cols.index(col)
        items = list(getattr(self, "search_result_map", {}).keys())

        from collections import Counter
        counter = Counter()
        for it in items:
            vals = tree.item(it, "values")
            v = str(vals[idx]) if idx < len(vals) else ""
            counter[v] += 1
        all_values = list(counter.keys())
        cur = getattr(self, "search_col_filters", {}).get(col)
        selected = set(cur) if cur is not None else set(all_values)

        win = tk.Toplevel(self.root)
        win.title(f"筛选 - {col}")
        win.geometry("420x560")
        try:
            win.transient(self.search_result_win or self.root)
        except Exception:
            pass
        # 居中于结果窗口并限制在屏幕内，避免底部被挤出屏幕
        try:
            par = self.search_result_win or self.root
            win.update_idletasks()
            sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
            w = 420
            h = min(560, max(320, sh - 80))
            px = par.winfo_rootx() + max(0, (par.winfo_width() - w) // 2)
            py = par.winfo_rooty() + 40
            px = max(0, min(px, sw - w))
            py = max(0, min(py, sh - h - 60))
            win.geometry(f"{w}x{h}+{px}+{py}")
        except Exception:
            pass
        win.grab_set()

        ttk.Label(win, text=f"{col}：共 {len(all_values)} 个不同值",
                  font=("Microsoft YaHei", 9, "bold")).pack(anchor="w", padx=10, pady=(8, 2))
        search_var = tk.StringVar()
        se = ttk.Entry(win, textvariable=search_var)
        se.pack(fill=tk.X, padx=10, pady=(2, 2))
        ttk.Label(win, text="输入关键字过滤下方值（空格分隔=任一）；点 ☐ 勾选/取消",
                  foreground="gray", font=("Microsoft YaHei", 8)).pack(anchor="w", padx=10)

        btnrow = ttk.Frame(win)
        btnrow.pack(fill=tk.X, padx=10, pady=4)

        body = ttk.Frame(win)
        body.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 4))
        body.grid_rowconfigure(0, weight=1)
        body.grid_columnconfigure(0, weight=1)
        vtree = ttk.Treeview(body, columns=("chk", "val", "cnt"),
                             show="headings", height=18)
        vtree.heading("chk", text="选")
        vtree.heading("val", text="值")
        vtree.heading("cnt", text="数量")
        vtree.column("chk", width=40, anchor=tk.CENTER, minwidth=40, stretch=False)
        vtree.column("val", width=260, anchor=tk.W, minwidth=120)
        vtree.column("cnt", width=60, anchor=tk.CENTER, minwidth=50, stretch=False)
        vsb = ttk.Scrollbar(body, orient=tk.VERTICAL, command=vtree.yview)
        vtree.configure(yscrollcommand=vsb.set)
        vtree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")

        checked = set(selected)
        row_value = {}
        sel_var = tk.StringVar(value=f"已选 {len(checked)}/{len(all_values)}")

        def update_sel():
            sel_var.set(f"已选 {len(checked)}/{len(all_values)}")

        def visible_values():
            """按搜索框关键字过滤后当前可见的值；无关键字=全部值"""
            kws = [k.lower() for k in search_var.get().split() if k]
            if not kws:
                return list(all_values)
            return [v for v in all_values if any(k in v.lower() for k in kws)]

        def render(*_):
            for it in vtree.get_children():
                vtree.delete(it)
            row_value.clear()
            for v in visible_values():
                label = v if v != "" else "(空白)"
                mark = "☑" if v in checked else "☐"
                it = vtree.insert("", tk.END, values=(mark, label, counter[v]))
                row_value[it] = v
            update_sel()

        def on_click(event):
            if vtree.identify_column(event.x) != "#1":
                return
            it = vtree.identify_row(event.y)
            v = row_value.get(it)
            if v is None:
                return
            if v in checked:
                checked.discard(v)
                vtree.set(it, "chk", "☐")
            else:
                checked.add(v)
                vtree.set(it, "chk", "☑")
            update_sel()

        vtree.bind("<Button-1>", on_click)

        def set_all(val):
            """全选/清空：有关键字时只作用于当前可见值
            - 全选：有过滤关键字时，选中结果只保留当前可见值（其余取消）
            - 清空：有过滤关键字时，只取消当前可见值
            """
            vals = visible_values()
            has_kw = bool(search_var.get().strip())
            if val:
                if has_kw:
                    checked.clear()
                    checked.update(vals)
                else:
                    checked.update(vals)
            else:
                if has_kw:
                    checked.difference_update(vals)
                else:
                    checked.clear()
            render()

        def invert():
            """反选：只对当前可见（关键字过滤后）的值取反"""
            for v in visible_values():
                if v in checked:
                    checked.discard(v)
                else:
                    checked.add(v)
            render()

        ttk.Button(btnrow, text="全选", command=lambda: set_all(True)).pack(side=tk.LEFT)
        ttk.Button(btnrow, text="反选", command=invert).pack(side=tk.LEFT, padx=3)
        ttk.Button(btnrow, text="清空", command=lambda: set_all(False)).pack(side=tk.LEFT)
        ttk.Label(btnrow, textvariable=sel_var, foreground="gray").pack(side=tk.LEFT, padx=(8, 0))

        def on_ok():
            chosen = set(checked)
            if len(chosen) == len(all_values):
                self.search_col_filters.pop(col, None)
            else:
                self.search_col_filters[col] = chosen
            win.destroy()
            self._apply_column_filters()

        def on_cancel():
            win.destroy()

        # 确定/取消放在顶部按钮行，任何屏幕高度都能看到
        ttk.Button(btnrow, text="确定", command=on_ok).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(btnrow, text="取消", command=on_cancel).pack(side=tk.RIGHT)

        # 关键字过滤（防抖）
        timer = [None]
        def schedule(*_):
            if timer[0]:
                try:
                    win.after_cancel(timer[0])
                except Exception:
                    pass
            timer[0] = win.after(250, render)
        search_var.trace_add("write", schedule)

        def on_wheel(e):
            vtree.yview_scroll(int(-e.delta / 120), "units")
            return "break"
        vtree.bind("<MouseWheel>", on_wheel)

        render()
        se.focus_set()

    def _apply_column_filters(self):
        """按各列勾选的值筛选结果（多列 AND）"""
        tree = getattr(self, "search_result_tree", None)
        if not tree:
            return
        cols = list(tree["columns"])
        items = list(getattr(self, "search_result_map", {}).keys())
        filters = getattr(self, "search_col_filters", {})
        shown = 0
        for it in items:
            if not tree.exists(it):
                continue
            vals = tree.item(it, "values")
            ok = True
            for col, allowed in filters.items():
                if col not in cols:
                    continue
                vi = cols.index(col)
                v = str(vals[vi]) if vi < len(vals) else ""
                if v not in allowed:
                    ok = False
                    break
            if ok:
                tree.reattach(it, "", "end")
                shown += 1
            else:
                tree.detach(it)
        for c in cols:
            tree.heading(c, text=(c + " ▼") if c in filters else c)
        if self.search_status_var:
            self.search_status_var.set(f"显示 {shown}/{len(items)} 条 · 点击列头筛选")

    def _clear_column_filters(self):
        self.search_col_filters = {}
        self._apply_column_filters()

    def _create_search_result_window(self):
        win = tk.Toplevel(self.root)
        win.title("搜索结果")
        win.geometry("1000x520")
        win.minsize(800, 360)
        self.search_result_win = win

        def on_close():
            win.withdraw()  # 保留实例，便于复用
        win.protocol("WM_DELETE_WINDOW", on_close)

        top = ttk.Frame(win)
        top.pack(fill=tk.X, padx=10, pady=(8, 0))
        ttk.Label(top, text="通道搜索结果", font=("Microsoft YaHei", 11, "bold")).pack(side=tk.LEFT)
        ttk.Button(top, text="导出Excel", command=self._export_search_results).pack(side=tk.RIGHT, padx=(8, 0))
        self.search_status_var = tk.StringVar(value="")
        ttk.Label(top, textvariable=self.search_status_var,
                  foreground="gray").pack(side=tk.RIGHT)

        # Excel 式：点击列头弹出值筛选（勾选）
        fbar = ttk.Frame(win)
        fbar.pack(fill=tk.X, padx=10, pady=(6, 0))
        ttk.Label(fbar, text="点击列头可筛选该列的值", foreground="gray",
                  font=("Microsoft YaHei", 9)).pack(side=tk.LEFT)
        ttk.Button(fbar, text="清除筛选", command=self._clear_column_filters).pack(side=tk.RIGHT)

        frame = ttk.Frame(win)
        frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        frame.grid_rowconfigure(0, weight=1)
        frame.grid_columnconfigure(0, weight=1)
        columns = ("设备名称", "设备ID", "治理后名称", "国标编码",
                   "区域编码", "厂家", "数据库ID")
        widths = [150, 180, 220, 180, 100, 120, 80]
        tree = ttk.Treeview(frame, columns=columns, show="headings", height=18)
        for c, w in zip(columns, widths):
            tree.heading(c, text=c, command=lambda c=c: self._open_column_filter(c))
            tree.column(c, width=w, anchor=tk.CENTER, minwidth=w)
        vsb = ttk.Scrollbar(frame, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        self.search_result_tree = tree

        def on_dbl(event):
            it = tree.identify_row(event.y)
            if not it or it not in self.search_result_map:
                return
            dev_id, dev_name, gb_device_id = self.search_result_map[it]
            if not dev_id:
                messagebox.showinfo("提示",
                    "该通道未关联到国标设备（可能是推流/拉流代理通道）", parent=win)
                return
            self.set_statusbar(f"正在加载设备 {dev_name} 的通道...")
            threading.Thread(target=self._open_device_window,
                             args=(dev_id, dev_name, gb_device_id),
                             daemon=True).start()

        tree.bind("<Double-1>", on_dbl)

    def _export_search_results(self):
        """导出搜索结果（有选中则导出选中，否则导出全部）"""
        tree = getattr(self, "search_result_tree", None)
        if not tree:
            return
        all_items = tree.get_children()
        if not all_items:
            messagebox.showwarning("提示", "当前没有搜索结果可导出")
            return
        if not HAS_OPENPYXL:
            messagebox.showerror("缺少库", "请安装 openpyxl: pip install openpyxl")
            return
        sel = tree.selection()
        items = sel if sel else all_items
        f = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            title="导出搜索结果",
            initialfile="搜索结果.xlsx")
        if not f:
            return
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "搜索结果"
            cols = tree["columns"]
            for i, h in enumerate(cols, 1):
                cell = ws.cell(row=1, column=i, value=h)
                cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
                cell.font = Font(color="FFFFFF", bold=True)
                cell.alignment = Alignment(horizontal="center")
            for r, it in enumerate(items, 2):
                vals = tree.item(it, "values")
                for c, v in enumerate(vals, 1):
                    ws.cell(row=r, column=c, value=v)
            widths = [20, 20, 26, 20, 12, 14, 10]
            for i, w in enumerate(widths[:len(cols)], 1):
                ws.column_dimensions[ws.cell(1, i).column_letter].width = w
            wb.save(f)
            scope = "选中" if sel else "全部"
            if self.search_status_var:
                self.search_status_var.set(f"已导出{scope} {len(items)} 条 → {os.path.basename(f)}")
            self.set_statusbar(f"搜索结果已导出（{scope} {len(items)} 条）: {os.path.basename(f)}")
            messagebox.showinfo("成功", f"已导出{scope} {len(items)} 条通道\n{f}")
        except Exception as e:
            messagebox.showerror("导出失败", str(e))

    def _close_search_results(self):
        if (self.search_result_win is not None
                and self.search_result_win.winfo_exists()):
            self.search_result_win.withdraw()

    # ========== 重复国标编码筛选 / 数据治理 ==========

    def show_duplicate_codes(self):
        """拉取全部通道，检测并列出重复的国标编码（gbDeviceId）"""
        if not self.access_token:
            messagebox.showwarning("警告", "请先登录")
            return
        self.set_statusbar("正在拉取全部通道，检测重复国标编码...")
        threading.Thread(target=self._dup_fetch_worker, daemon=True).start()

    def _fetch_all_common_channels(self, progress=None):
        """并发分页拉取全部全局通道"""
        host = self.server_host.get().strip().rstrip('/')
        headers = {"Accept": "*/*", "access-token": self.access_token}
        url = f"{host}/api/common/channel/list"
        count = 1000
        first = requests.get(url, headers=headers,
                             params={"page": 1, "count": count, "query": ""},
                             timeout=30).json()
        if first.get("code") != 0:
            raise RuntimeError(first.get("msg", "查询失败"))
        data = first.get("data", {}) or {}
        first_batch = data.get("list", []) or []
        total = data.get("total", 0) or len(first_batch)
        if total <= count:
            return first_batch
        pages = (total + count - 1) // count
        result = {1: first_batch}

        def fetch(p):
            try:
                d = requests.get(url, headers=headers,
                                 params={"page": p, "count": count, "query": ""},
                                 timeout=30).json()
                if d.get("code") == 0:
                    return p, (d.get("data", {}) or {}).get("list", []) or []
            except Exception:
                pass
            return p, []

        with ThreadPoolExecutor(max_workers=self.max_workers) as ex:
            futs = {ex.submit(fetch, p): p for p in range(2, pages + 1)}
            for fut in as_completed(futs):
                p, lst = fut.result()
                result[p] = lst
                if progress:
                    progress(len(result), pages)
        out = []
        for p in sorted(result):
            out.extend(result[p])
        return out

    def _dup_fetch_worker(self):
        try:
            def prog(c, t):
                self.root.after(0, lambda c=c, t=t:
                    self.set_statusbar(f"拉取通道 {c}/{t} 页..."))
            rows = self._fetch_all_common_channels(progress=prog)
        except Exception as e:
            self.root.after(0, lambda e=e: messagebox.showerror("失败", f"拉取通道失败: {e}"))
            return
        self.root.after(0, lambda: self._show_duplicate_window(rows))

    def _show_duplicate_window(self, rows):
        devmap = {}
        for d in self.all_devices:
            if d.get("id") is not None:
                devmap[str(d.get("id"))] = d
        groups = {}
        for ch in rows:
            code = str(ch.get("gbDeviceId") or "").strip()
            if code:
                groups.setdefault(code, []).append(ch)
        dups = [(code, lst) for code, lst in groups.items() if len(lst) > 1]
        if not dups:
            messagebox.showinfo("提示", "未发现重复的国标编码")
            self.set_statusbar("未发现重复国标编码")
            return
        dups.sort(key=lambda x: (-len(x[1]), x[0]))
        recs = []
        for gi, (code, lst) in enumerate(dups):
            for ch in lst:
                dev = devmap.get(str(ch.get("dataDeviceId")))
                is_on = str(ch.get("gbStatus") or ch.get("status") or "").upper() == "ON"
                recs.append({
                    "group": gi,
                    "ch": ch,
                    "code": code,
                    "count": len(lst),
                    "dev_name": dev.get("name", "") if dev else "",
                    "dev_id": dev.get("deviceId", "") if dev else "",
                    "name": ch.get("name", "") or ch.get("gbName", ""),
                    "gb_name": ch.get("gbName", ""),
                    "gateway": ch.get("gatewayDeviceId", ""),
                    "civil": ch.get("gbCivilCode", ""),
                    "mfr": ch.get("gbManufacturer", ""),
                    "status": "在线" if is_on else "离线",
                    "gb_id": ch.get("gbId", ""),
                })
        self._dup_rows = recs
        self._dup_groups = len(dups)

        old = getattr(self, "dup_win", None)
        if old is not None:
            try:
                if old.winfo_exists():
                    old.destroy()
            except Exception:
                pass
        win = tk.Toplevel(self.root)
        self.dup_win = win
        win.title(f"重复国标编码 - {len(dups)} 组 / {len(recs)} 个通道")
        win.geometry("1180x650")
        win.minsize(950, 450)

        top = ttk.Frame(win)
        top.pack(fill=tk.X, padx=10, pady=(8, 0))
        ttk.Label(top, text=f"重复国标编码：{len(dups)} 组，共 {len(recs)} 个通道",
                  font=("Microsoft YaHei", 11, "bold")).pack(side=tk.LEFT)
        self.dup_status_var = tk.StringVar(value="导出后修改「国标编码」再导入即可治理")
        ttk.Label(top, textvariable=self.dup_status_var,
                  foreground="gray").pack(side=tk.RIGHT)

        btn = ttk.Frame(win)
        btn.pack(fill=tk.X, padx=10, pady=(5, 0))
        ttk.Button(btn, text="导出Excel", command=self._dup_export).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(btn, text="导入Excel(治理)", command=self._dup_import).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn, text="批量修改(选中)", command=self._dup_batch_modify).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn, text="刷新", command=self.show_duplicate_codes).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn, text="关闭", command=win.destroy).pack(side=tk.RIGHT)
        ttk.Label(btn, text="Ctrl/Shift 可多选；双击可打开所属设备通道",
                  foreground="gray").pack(side=tk.RIGHT, padx=8)

        frame = ttk.Frame(win)
        frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        frame.grid_rowconfigure(0, weight=1)
        frame.grid_columnconfigure(0, weight=1)
        columns = ("序号", "国标编码", "重复数", "设备名称", "设备ID", "通道名称",
                   "治理后名称", "网关编码", "区域编码", "厂家", "状态", "数据库ID")
        widths = [50, 180, 55, 160, 180, 200, 200, 180, 90, 100, 55, 80]
        tree = ttk.Treeview(frame, columns=columns, show="headings", height=20)
        for c, w in zip(columns, widths):
            tree.heading(c, text=c)
            tree.column(c, width=w, anchor=tk.CENTER, minwidth=w)
        tree.tag_configure("dup_a", background="#FFF3E0")
        tree.tag_configure("dup_b", background="#E8EAF6")
        vsb = ttk.Scrollbar(frame, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        self.dup_tree = tree
        self._dup_item_map = {}
        for i, r in enumerate(recs, 1):
            tag = "dup_a" if r["group"] % 2 == 0 else "dup_b"
            it = tree.insert("", tk.END, values=(
                i, r["code"], r["count"], r["dev_name"], r["dev_id"], r["name"],
                r["gb_name"], r["gateway"], r["civil"], r["mfr"], r["status"],
                r["gb_id"]), tags=(tag,))
            self._dup_item_map[it] = r

        def on_dbl(event):
            it = tree.identify_row(event.y)
            r = self._dup_item_map.get(it)
            if not r or not r.get("dev_id"):
                return
            self.set_statusbar(f"正在加载设备 {r['dev_name']} 的通道...")
            threading.Thread(target=self._open_device_window,
                             args=(r["dev_id"], r["dev_name"], r["code"]),
                             daemon=True).start()
        tree.bind("<Double-1>", on_dbl)

        self.set_statusbar(f"重复国标编码：{len(dups)} 组 / {len(recs)} 个通道")

    def _dup_export(self):
        rows = getattr(self, "_dup_rows", None)
        if not rows:
            messagebox.showwarning("提示", "没有可导出的重复数据")
            return
        if not HAS_OPENPYXL:
            messagebox.showerror("缺少库", "请安装 openpyxl: pip install openpyxl")
            return
        f = filedialog.asksaveasfilename(defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")], title="导出重复国标编码",
            initialfile="重复国标编码.xlsx")
        if not f:
            return
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "重复国标编码"
            headers = ["序号", "国标编码", "重复数", "设备名称", "设备ID", "通道名称",
                       "治理后名称", "网关编码", "区域编码", "厂家", "状态", "数据库ID"]
            for c, h in enumerate(headers, 1):
                cell = ws.cell(row=1, column=c, value=h)
                cell.fill = PatternFill(start_color="C62828", end_color="C62828", fill_type="solid")
                cell.font = Font(color="FFFFFF", bold=True)
                cell.alignment = Alignment(horizontal="center")
            for i, r in enumerate(rows, 1):
                vals = [i, r["code"], r["count"], r["dev_name"], r["dev_id"], r["name"],
                        r["gb_name"], r["gateway"], r["civil"], r["mfr"], r["status"],
                        r["gb_id"]]
                for j, v in enumerate(vals, 1):
                    ws.cell(row=i + 1, column=j, value=v)
                color = "FFF3E0" if r["group"] % 2 == 0 else "E8EAF6"
                fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
                for j in range(1, len(vals) + 1):
                    ws.cell(row=i + 1, column=j).fill = fill
            for i, w in enumerate([6, 20, 7, 20, 22, 24, 24, 22, 12, 14, 7, 10], 1):
                ws.column_dimensions[ws.cell(1, i).column_letter].width = w
            wb.save(f)
            if getattr(self, "dup_status_var", None):
                self.dup_status_var.set(f"已导出: {os.path.basename(f)}")
            self.set_statusbar(f"已导出重复国标编码: {os.path.basename(f)}")
        except Exception as e:
            messagebox.showerror("导出失败", str(e))

    def _dup_import(self):
        if not HAS_OPENPYXL:
            messagebox.showerror("缺少库", "请安装 openpyxl: pip install openpyxl")
            return
        f = filedialog.askopenfilename(title="选择修改后的重复编码Excel",
            filetypes=[("Excel", "*.xlsx")])
        if not f:
            return
        try:
            wb = load_workbook(f)
            ws = wb.active
        except Exception as e:
            messagebox.showerror("读取失败", str(e))
            return
        header = [str(c.value).strip() if c.value is not None else "" for c in ws[1]]
        if "国标编码" not in header or "数据库ID" not in header:
            messagebox.showerror("格式错误", "Excel 需包含「国标编码」和「数据库ID」两列（请使用本窗口导出模板）")
            return
        i_code = header.index("国标编码")
        i_id = header.index("数据库ID")
        updates = {}
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or len(row) <= max(i_code, i_id):
                continue
            gid = row[i_id]
            code = str(row[i_code] or "").strip()
            if gid in (None, "") or not code:
                continue
            try:
                gid = int(float(gid))
            except Exception:
                continue
            updates[gid] = code
        if not updates:
            messagebox.showwarning("无数据", "未读取到有效数据")
            return
        if not messagebox.askyesno("确认",
                f"将按「数据库ID」匹配，更新 {len(updates)} 个通道的国标编码，\n是否继续？"):
            return
        self.set_statusbar(f"正在治理 {len(updates)} 条国标编码...")
        threading.Thread(target=self._dup_import_worker, args=(updates,), daemon=True).start()

    def _dup_import_worker(self, updates):
        host = self.server_host.get().strip().rstrip('/')
        headers = {"Accept": "*/*", "access-token": self.access_token,
                   "Content-Type": "application/json"}
        total = len(updates)
        done = [0]
        ok = [0]
        fail = [0]
        skipped = [0]

        def one(item):
            gid, code = item
            try:
                j = requests.get(f"{host}/api/common/channel/one", headers=headers,
                                 params={"id": gid}, timeout=15).json()
                if j.get("code") != 0:
                    return "fail"
                ch = j.get("data")
                if not ch or not isinstance(ch, dict):
                    return "fail"
                old = str(ch.get("gbDeviceId") or "").strip()
                if code == old:
                    return "skip"
                body = self.build_channel_body(ch, {"gbDeviceId": code})
                r = requests.post(f"{host}/api/common/channel/update",
                                  headers=headers, json=body, timeout=15)
                if r.status_code == 200 and r.json().get("code") == 0:
                    return "ok"
            except Exception:
                pass
            return "fail"

        with ThreadPoolExecutor(max_workers=self.max_workers) as ex:
            futs = {ex.submit(one, it): it for it in updates.items()}
            for fut in as_completed(futs):
                res = fut.result()
                if res == "ok":
                    ok[0] += 1
                elif res == "skip":
                    skipped[0] += 1
                else:
                    fail[0] += 1
                done[0] += 1
                if done[0] % 10 == 0 or done[0] == total:
                    self.root.after(0, lambda d=done[0], t=total:
                        self.set_statusbar(f"治理中 {d}/{t}..."))
        msg = f"成功 {ok[0]} 条\n未变 {skipped[0]} 条\n失败 {fail[0]} 条"
        self.root.after(0, lambda m=msg: messagebox.showinfo("治理结果", m))
        self.root.after(0, lambda: self.set_statusbar(
            f"治理完成: 成功 {ok[0]}, 失败 {fail[0]}"))
        if ok[0] > 0:
            self.root.after(300, self.show_duplicate_codes)

    # ========== 批量分配国标编码（前17位 + 3位序号）==========

    def _batch_assign_gb_codes(self, parent, channels, on_done=None):
        """为一批通道按「前17位 + 001~999 序号」批量分配国标编码"""
        channels = [c for c in channels if isinstance(c, dict)]
        if not channels:
            messagebox.showwarning("提示", "请先勾选/选择要修改的通道", parent=parent)
            return
        if len(channels) > 999:
            messagebox.showerror("错误", f"一次最多分配 999 个通道（当前 {len(channels)} 个）",
                                 parent=parent)
            return
        prefix = simpledialog.askstring("批量修改国标编码",
            f"已选择 {len(channels)} 个通道\n请输入国标编码前 17 位（数字）:",
            parent=parent)
        if prefix is None:
            return
        prefix = prefix.strip()
        if len(prefix) != 17 or not prefix.isdigit():
            messagebox.showerror("错误", "前 17 位必须是 17 个数字", parent=parent)
            return
        start = simpledialog.askinteger("起始序号",
            "请输入起始序号（1-999，默认 1）:", initialvalue=1,
            minvalue=1, maxvalue=999, parent=parent)
        if start is None:
            return
        if start + len(channels) - 1 > 999:
            messagebox.showerror("错误",
                f"起始 {start} + {len(channels)} 个已超过 999", parent=parent)
            return
        plan = []
        for i, ch in enumerate(channels):
            new_code = prefix + f"{start + i:03d}"
            plan.append((ch, new_code))
        lines = [f"{ch.get('gbDeviceId') or ch.get('deviceId') or '(空)'}  →  {nc}"
                 for ch, nc in plan[:6]]
        more = f"\n... 共 {len(plan)} 条" if len(plan) > 6 else ""
        if not messagebox.askyesno("确认",
                f"将为 {len(plan)} 个通道分配国标编码：\n" + "\n".join(lines) + more
                + "\n\n是否提交？", parent=parent):
            return
        self.set_statusbar(f"正在批量分配国标编码 {len(plan)} 条...")
        threading.Thread(target=self._batch_assign_gb_worker,
                         args=(plan, on_done), daemon=True).start()

    def _batch_assign_gb_worker(self, plan, on_done=None):
        host = self.server_host.get().strip().rstrip('/')
        headers = {"Accept": "*/*", "access-token": self.access_token,
                   "Content-Type": "application/json"}
        total = len(plan)
        done = [0]
        ok = [0]
        fail = [0]
        fail_codes = []

        def one(item):
            ch, new_code = item
            try:
                body = self.build_channel_body(ch, {"gbDeviceId": new_code})
                r = requests.post(f"{host}/api/common/channel/update",
                                  headers=headers, json=body, timeout=15)
                if r.status_code == 200 and r.json().get("code") == 0:
                    self._sync_after_update(ch, {"gbDeviceId": new_code})
                    return True
            except Exception:
                pass
            return False

        with ThreadPoolExecutor(max_workers=self.max_workers) as ex:
            futs = {ex.submit(one, it): it for it in plan}
            for fut in as_completed(futs):
                ch, new_code = futs[fut]
                if fut.result():
                    ok[0] += 1
                else:
                    fail[0] += 1
                    if len(fail_codes) < 20:
                        fail_codes.append(f"{ch.get('gbDeviceId') or ch.get('deviceId')} → {new_code}")
                done[0] += 1
                if done[0] % 10 == 0 or done[0] == total:
                    self.root.after(0, lambda d=done[0], t=total:
                        self.set_statusbar(f"分配国标编码中 {d}/{t}..."))
        msg = f"成功 {ok[0]} 条，失败 {fail[0]} 条"
        if fail_codes:
            msg += "\n\n失败示例（前20）:\n" + "\n".join(fail_codes)
        self.root.after(0, lambda m=msg: messagebox.showinfo("批量改编码结果", m))
        self.root.after(0, lambda: self.set_statusbar(
            f"批量改编码完成: 成功 {ok[0]}, 失败 {fail[0]}"))
        if ok[0] > 0 and on_done:
            self.root.after(300, on_done)

    def _win_batch_gb_code(self, win, tree, check_vars, item_to_ch):
        """设备通道窗口：对勾选的通道批量分配国标编码"""
        channels = [item_to_ch[it] for it, var in check_vars.items()
                    if var.get() and it in item_to_ch]
        self._batch_assign_gb_codes(win, channels,
            on_done=lambda: self._refresh_win_tree(tree, None, item_to_ch))

    def _dup_batch_assign(self):
        """重复编码窗口：对选中的行批量分配国标编码"""
        tree = getattr(self, "dup_tree", None)
        if not tree:
            return
        chans = []
        for it in tree.selection():
            r = self._dup_item_map.get(it)
            if r and r.get("ch"):
                chans.append(r["ch"])
        self._batch_assign_gb_codes(getattr(self, "dup_win", None), chans,
                                    on_done=self.show_duplicate_codes)

    # ========== 批量修改（名称/编码 + 坐标/行政区划）==========

    def _win_batch_modify(self, win, tree, check_vars, item_to_ch):
        """设备通道窗口：对勾选的通道打开统一批量修改窗口"""
        channels = [item_to_ch[it] for it, var in check_vars.items()
                    if var.get() and it in item_to_ch]
        self._open_batch_modify_dialog(
            win, channels,
            on_done=lambda: self._refresh_win_tree(tree, None, item_to_ch))

    def _dup_batch_modify(self):
        """重复编码窗口：对选中的行打开统一批量修改窗口"""
        tree = getattr(self, "dup_tree", None)
        if not tree:
            return
        chans = []
        for it in tree.selection():
            r = self._dup_item_map.get(it)
            if r and r.get("ch"):
                chans.append(r["ch"])
        self._open_batch_modify_dialog(
            getattr(self, "dup_win", None), chans,
            on_done=self.show_duplicate_codes)

    def _open_batch_modify_dialog(self, parent, channels, on_done=None):
        """统一批量修改窗口：
        ① 名称 / 国标编码：固定前缀 + 001~999 自动序号
        ② 坐标 / 行政区划：统一值
        留空的项不修改。
        """
        channels = [c for c in channels if isinstance(c, dict)]
        if not channels:
            messagebox.showwarning("提示", "请先勾选/选择要修改的通道", parent=parent)
            return
        if len(channels) > 999:
            messagebox.showerror("错误",
                f"一次最多处理 999 个通道（当前 {len(channels)} 个）", parent=parent)
            return

        win = tk.Toplevel(parent or self.root)
        win.title("批量修改")
        win.geometry("560x460")
        win.resizable(False, False)
        try:
            win.transient(parent or self.root)
        except Exception:
            pass
        win.grab_set()
        win.focus_force()

        frm = ttk.Frame(win, padding=12)
        frm.pack(fill=tk.BOTH, expand=True)
        ttk.Label(frm, text=f"已选择 {len(channels)} 个通道；只修改填写了内容的项，留空保持不变",
                  font=("Microsoft YaHei", 9), foreground="gray").pack(anchor=tk.W, pady=(0, 8))

        # 组1：名称 + 国标编码（前缀 + 序号）
        g1 = ttk.LabelFrame(frm, text=" 名称 / 国标编码（固定前缀 + 001~999 自动序号） ", padding=8)
        g1.pack(fill=tk.X, pady=(0, 8))
        name_var = tk.StringVar()
        code_var = tk.StringVar()
        start_var = tk.StringVar(value="1")
        ttk.Label(g1, text="名称前缀:").grid(row=0, column=0, sticky="w", pady=3)
        ttk.Entry(g1, textvariable=name_var, width=36).grid(row=0, column=1, columnspan=3, sticky="we", pady=3)
        ttk.Label(g1, text="国标编码前17位:").grid(row=1, column=0, sticky="w", pady=3)
        ttk.Entry(g1, textvariable=code_var, width=24).grid(row=1, column=1, sticky="we", pady=3)
        ttk.Label(g1, text="起始序号:").grid(row=2, column=0, sticky="w", pady=3)
        ttk.Entry(g1, textvariable=start_var, width=8).grid(row=2, column=1, sticky="w", pady=3)
        ttk.Label(g1, text="例：名称前缀 abc → abc001、abc002 …；编码前17位同理",
                  foreground="gray", font=("Microsoft YaHei", 8)).grid(
                      row=3, column=0, columnspan=4, sticky="w")
        g1.columnconfigure(1, weight=1)

        # 组2：坐标 + 行政区划（统一值）
        g2 = ttk.LabelFrame(frm, text=" 坐标 / 行政区划（统一值） ", padding=8)
        g2.pack(fill=tk.X, pady=(0, 8))
        lon_var = tk.StringVar()
        lat_var = tk.StringVar()
        civil_var = tk.StringVar()
        ttk.Label(g2, text="经度:").grid(row=0, column=0, sticky="w", pady=3)
        ttk.Entry(g2, textvariable=lon_var, width=14).grid(row=0, column=1, sticky="w", pady=3)
        ttk.Label(g2, text="纬度:").grid(row=0, column=2, sticky="w", pady=3, padx=(12, 0))
        ttk.Entry(g2, textvariable=lat_var, width=14).grid(row=0, column=3, sticky="w", pady=3)
        ttk.Label(g2, text="行政区划编码:").grid(row=1, column=0, sticky="w", pady=3)
        ttk.Entry(g2, textvariable=civil_var, width=14).grid(row=1, column=1, sticky="w", pady=3)
        ttk.Label(g2, text="例：44132214", foreground="gray",
                  font=("Microsoft YaHei", 8)).grid(row=2, column=0, columnspan=4, sticky="w")

        def do_submit():
            name_prefix = name_var.get().strip()
            code_prefix = code_var.get().strip()
            try:
                start = int(start_var.get().strip() or "1")
            except ValueError:
                messagebox.showerror("错误", "起始序号必须是整数", parent=win)
                return
            if start < 1 or start > 999:
                messagebox.showerror("错误", "起始序号必须在 1-999 之间", parent=win)
                return
            if code_prefix and (len(code_prefix) != 17 or not code_prefix.isdigit()):
                messagebox.showerror("错误", "国标编码前 17 位必须是 17 个数字", parent=win)
                return
            n = len(channels)
            if (name_prefix or code_prefix) and start + n - 1 > 999:
                messagebox.showerror("错误",
                    f"起始 {start} + {n} 个已超过 999，请调小起始序号", parent=win)
                return
            lon_s = lon_var.get().strip()
            lat_s = lat_var.get().strip()
            civil = civil_var.get().strip()
            try:
                lon_v = float(lon_s) if lon_s else None
                lat_v = float(lat_s) if lat_s else None
            except ValueError:
                messagebox.showerror("错误", "经度/纬度必须是数字", parent=win)
                return
            if not (name_prefix or code_prefix or lon_v is not None
                    or lat_v is not None or civil):
                messagebox.showwarning("提示", "没有填写任何要修改的内容", parent=win)
                return

            plan = []
            for i, ch in enumerate(channels):
                seq = start + i
                upd = {}
                if name_prefix:
                    nn = f"{name_prefix}{seq:03d}"
                    upd["gbName"] = nn
                    upd["name"] = nn
                if code_prefix:
                    upd["gbDeviceId"] = f"{code_prefix}{seq:03d}"
                if lon_v is not None:
                    upd["gbLongitude"] = lon_v
                if lat_v is not None:
                    upd["gbLatitude"] = lat_v
                if civil:
                    upd["gbCivilCode"] = civil
                plan.append((ch, upd))

            def preview(ch, upd):
                parts = []
                if "gbDeviceId" in upd:
                    parts.append("编码=" + upd["gbDeviceId"])
                if "gbName" in upd:
                    parts.append("名称=" + upd["gbName"])
                if "gbLongitude" in upd:
                    parts.append(f"经度={upd['gbLongitude']}")
                if "gbLatitude" in upd:
                    parts.append(f"纬度={upd['gbLatitude']}")
                if "gbCivilCode" in upd:
                    parts.append("区划=" + upd["gbCivilCode"])
                return " | ".join(parts)

            lines = [preview(ch, upd) for ch, upd in plan[:5]]
            more = f"\n... 共 {len(plan)} 条" if len(plan) > 5 else ""
            if not messagebox.askyesno("确认",
                    f"将修改 {len(plan)} 个通道：\n" + "\n".join(lines) + more
                    + "\n\n是否提交？", parent=win):
                return
            win.destroy()
            self.set_statusbar(f"正在批量修改 {len(plan)} 个通道...")
            threading.Thread(target=self._batch_modify_worker,
                             args=(plan, on_done), daemon=True).start()

        btns = ttk.Frame(frm)
        btns.pack(fill=tk.X, pady=(4, 0))
        ttk.Button(btns, text="提交", command=do_submit).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(btns, text="取消", command=win.destroy).pack(side=tk.RIGHT)

    def _batch_modify_worker(self, plan, on_done=None):
        """执行统一批量修改（并发）"""
        host = self.server_host.get().strip().rstrip('/')
        headers = {"Accept": "*/*", "access-token": self.access_token,
                   "Content-Type": "application/json"}
        total = len(plan)
        done = [0]
        ok = [0]
        fail = [0]
        fail_list = []

        def one(item):
            ch, upd = item
            try:
                body = self.build_channel_body(ch, upd)
                r = requests.post(f"{host}/api/common/channel/update",
                                  headers=headers, json=body, timeout=15)
                if r.status_code == 200 and r.json().get("code") == 0:
                    for k, v in upd.items():
                        ch[k] = v
                    self._sync_after_update(ch, upd)
                    return True
            except Exception:
                pass
            return False

        with ThreadPoolExecutor(max_workers=self.max_workers) as ex:
            futs = {ex.submit(one, it): it for it in plan}
            for fut in as_completed(futs):
                ch, upd = futs[fut]
                if fut.result():
                    ok[0] += 1
                else:
                    fail[0] += 1
                    key = (ch.get("gbDeviceId") or ch.get("deviceId")
                           or ch.get("gbId") or ch.get("id") or "")
                    if len(fail_list) < 20:
                        fail_list.append(str(key))
                done[0] += 1
                if done[0] % 10 == 0 or done[0] == total:
                    self.root.after(0, lambda d=done[0], t=total:
                        self.set_statusbar(f"批量修改中 {d}/{t}..."))
        msg = f"成功 {ok[0]} 条，失败 {fail[0]} 条"
        if fail_list:
            msg += "\n\n失败通道（前20）:\n" + ", ".join(fail_list)
        self.root.after(0, lambda m=msg: messagebox.showinfo("批量修改结果", m))
        self.root.after(0, lambda: self.set_statusbar(
            f"批量修改完成: 成功 {ok[0]}, 失败 {fail[0]}"))
        if ok[0] > 0 and on_done:
            self.root.after(300, on_done)

    # ========== 缓存文件读写 ==========

    def _load_summary_cache(self):
        """加载缓存文件"""
        try:
            if os.path.exists(self.summary_cache_file):
                with open(self.summary_cache_file, "r", encoding="utf-8") as f:
                    self.summary_cache = json.load(f)
        except Exception:
            self.summary_cache = []

    def _save_summary_cache(self):
        """保存缓存文件"""
        try:
            with open(self.summary_cache_file, "w", encoding="utf-8") as f:
                json.dump(self.summary_cache, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    # ========== 总表功能 ==========

    def generate_summary_table(self):
        """打开总表窗口（双Tab：缓存表 + 实时修改表）"""
        selected_devices = self._get_checked_devices()

        if self.summary_win is not None:
            try:
                self.summary_win.lift()
                return
            except tk.TclError:
                self.summary_win = None

        # 创建窗口
        self.summary_win = tk.Toplevel(self.root)
        self.summary_win.title("通道总表")
        self.summary_win.geometry("1200x700")
        self.summary_win.minsize(900, 500)

        def on_close():
            self.summary_win.destroy()
            self.summary_win = None
            self.summary_tree_cache = None
            self.summary_tree_live = None
            self.summary_notebook = None
        self.summary_win.protocol("WM_DELETE_WINDOW", on_close)

        # Notebook 双Tab
        self.summary_notebook = ttk.Notebook(self.summary_win)
        self.summary_notebook.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        # === Tab 1: 缓存总表 ===
        cache_frame = ttk.Frame(self.summary_notebook)
        self.summary_notebook.add(cache_frame, text="📋 缓存总表")
        self._build_summary_tab(cache_frame, is_cache=True)

        # === Tab 2: 实时修改表 ===
        live_frame = ttk.Frame(self.summary_notebook)
        self.summary_notebook.add(live_frame, text="🔄 实时修改表")
        self._build_summary_tab(live_frame, is_cache=False)

        # 如果勾选了设备，启动实时查询
        if selected_devices:
            self._start_live_query(selected_devices)

    def _build_summary_tab(self, parent, is_cache):
        """构建单个总表 Tab（含搜索栏）"""
        columns = ("设备名称", "设备ID", "国标编码", "通道名称", "治理后名称",
                   "通道类型", "区域编码", "经度", "纬度", "厂家",
                   "设备型号", "设备归属", "地址", "密码",
                   "数据库ID", "更新时间")
        col_widths = [100, 140, 100, 160, 150, 60, 80, 60, 60, 100, 80, 80, 120, 60, 60, 140]

        # 搜索栏
        search_frame = ttk.Frame(parent)
        search_frame.grid(row=0, column=0, sticky="ew", pady=(0, 2))
        ttk.Label(search_frame, text="🔍 搜索:",
                  font=("Microsoft YaHei", 9)).pack(side=tk.LEFT, padx=(0, 3))
        sv = tk.StringVar()
        se = ttk.Entry(search_frame, textvariable=sv, width=28)
        se.pack(side=tk.LEFT, padx=(0, 3))

        match_items = []
        match_idx = [-1]
        match_var = tk.StringVar(value="")

        def do_search():
            kw = sv.get().strip().lower()
            nonlocal match_items, match_idx
            match_items = []
            match_idx[0] = -1
            # 清除旧高亮
            for it in tree.get_children():
                tree.item(it, tags=())
            items = tree.get_children()
            total = len(items)
            if not kw:
                for it in items:
                    if not tree.parent(it):
                        tree.reattach(it, "", "end")
                match_var.set(f"共 {total} 条")
                return
            search_cols = (0, 1, 2, 3, 4, 6, 7, 9, 10, 11, 12, 13)
            matched = 0
            for it in items:
                vals = tree.item(it, "values")
                found = any(ci < len(vals) and kw in str(vals[ci]).lower() for ci in search_cols)
                if found:
                    if not tree.parent(it):
                        tree.reattach(it, "", "end")
                    match_items.append(it)
                    matched += 1
                else:
                    if tree.parent(it):
                        tree.detach(it)
            if matched > 0:
                match_idx[0] = 0
                self._highlight_summary_item(tree, match_items[0])
                match_var.set(f"匹配: {matched}/{total} 条  (第 1/{matched} 条)")
            else:
                match_var.set(f"无匹配结果  共 {total} 条")

        def schedule_search(*_):
            if hasattr(schedule_search, "timer"):
                try:
                    parent.after_cancel(schedule_search.timer)
                except:
                    pass
            schedule_search.timer = parent.after(300, do_search)

        sv.trace_add("write", schedule_search)
        se.bind("<Return>", lambda e: do_search())

        def go_next():
            n = len(match_items)
            if n == 0:
                return
            match_idx[0] = (match_idx[0] + 1) % n
            self._highlight_summary_item(tree, match_items[match_idx[0]])
            match_var.set(
                f"匹配: {n}/{len(tree.get_children())} 条  "
                f"(第 {match_idx[0]+1}/{n} 条)")

        def go_prev():
            n = len(match_items)
            if n == 0:
                return
            match_idx[0] = (match_idx[0] - 1) % n
            self._highlight_summary_item(tree, match_items[match_idx[0]])
            match_var.set(
                f"匹配: {n}/{len(tree.get_children())} 条  "
                f"(第 {match_idx[0]+1}/{n} 条)")

        ttk.Button(search_frame, text="↑ 上一个",
                   command=go_prev, width=9).pack(side=tk.LEFT, padx=1)
        ttk.Button(search_frame, text="↓ 下一个",
                   command=go_next, width=9).pack(side=tk.LEFT, padx=1)
        ttk.Button(search_frame, text="清除",
                   command=lambda: sv.set("")).pack(side=tk.LEFT, padx=(5, 3))
        ttk.Label(search_frame, textvariable=match_var,
                  foreground="gray").pack(side=tk.LEFT)

        # Treeview
        tree = ttk.Treeview(parent, columns=columns, show="headings", height=20)
        for col, w in zip(columns, col_widths):
            tree.heading(col, text=col)
            tree.column(col, width=w, anchor=tk.CENTER, minwidth=w)

        vsb = ttk.Scrollbar(parent, orient=tk.VERTICAL, command=tree.yview)
        hsb = ttk.Scrollbar(parent, orient=tk.HORIZONTAL, command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tree.grid(row=1, column=0, sticky="nsew")
        vsb.grid(row=1, column=1, sticky="ns")
        hsb.grid(row=2, column=0, sticky="ew")
        parent.grid_rowconfigure(1, weight=1)
        parent.grid_columnconfigure(0, weight=1)

        if is_cache:
            self.summary_tree_cache = tree
            self._fill_tree_from_list(tree, self.summary_cache)
            match_var.set(f"共 {len(self.summary_cache)} 条")
        else:
            self.summary_tree_live = tree
            ttk.Button(parent, text="🔄 查询实时数据",
                       command=lambda: self._start_live_query(self._get_checked_devices())
                       ).grid(row=3, column=0, pady=5)

    def _highlight_summary_item(self, tree, item):
        """高亮匹配行：黄底 + 闪烁 + 滚动"""
        for it in tree.get_children():
            tree.item(it, tags=())
        tree.item(item, tags=("sh",))
        tree.tag_configure("sh", background="#FFF176", foreground="#000000")
        tree.see(item)
        tree.selection_set(item)
        tree.focus(item)
        for i in range(3):
            def on(cnt=i*2, it=item):
                tree.item(it, tags=("sf",))
                tree.tag_configure("sf", background="#FFD600", foreground="#000000")
            def off(cnt=i*2+1, it=item):
                tree.item(it, tags=("sh",))
                tree.tag_configure("sh", background="#FFF176", foreground="#000000")
            try:
                parent = tree.winfo_toplevel()
                parent.after(i*300, on)
                parent.after(i*300+150, off)
            except:
                pass

    def _get_checked_devices(self):
        """获取勾选的设备列表（只取当前可见/搜索结果）"""
        result = []
        for item in self.dev_tree.get_children():
            var = self.dev_check_vars.get(item)
            if var and var.get():
                values = self.dev_tree.item(item, "values")
                if values:
                    result.append((values[1], values[2]))
        return result

    def _fill_tree_from_list(self, tree, data_list):
        """用数据列表填充 Treeview"""
        for item in tree.get_children():
            tree.delete(item)
        for row in data_list:
            tree.insert("", tk.END, values=(
                row.get("device_name", ""),
                row.get("device_id", ""),
                row.get("gbDeviceId", ""),
                row.get("name", ""),
                row.get("gbName", ""),
                "子目录" if row.get("channelType") else "设备通道",
                row.get("civilCode", ""),
                row.get("gbLongitude", 0),
                row.get("gbLatitude", 0),
                row.get("gbManufacturer", ""),
                row.get("gbModel", ""),
                row.get("gbOwner", ""),
                row.get("gbAddress", ""),
                row.get("gbPassword", ""),
                row.get("id", ""),
                row.get("update_time", ""),
            ))

    def _start_live_query(self, selected_devices):
        """启动实时查询"""
        if not selected_devices:
            messagebox.showwarning("提示", "请先勾选需要汇总的设备")
            return
        self.set_statusbar(f"正在查询 {len(selected_devices)} 个设备的实时数据...")
        threading.Thread(target=self._do_live_query,
                         args=(selected_devices,), daemon=True).start()

    def _do_live_query(self, selected_devices):
        """后台查询实时数据"""
        host = self.server_host.get().strip().rstrip('/')
        headers = {"Accept": "*/*", "access-token": self.access_token}
        all_channels = []
        total_devices = len(selected_devices)
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        self.root.after(0, lambda: self._show_progress(
            f"查询实时数据: {total_devices} 个设备...", total_devices))
        def on_progress(c, t, text):
            self.root.after(0, lambda: self.progress.update(c, t, text))

        for idx, (device_id, device_name) in enumerate(selected_devices, 1):
            on_progress(idx, total_devices, f"查询 {device_name}...")
            channels, _ = self._concurrent_channel_query(device_id)
            if not channels:
                continue
            def merge_one(dc):
                dc_id = dc.get("id") or dc.get("gbId")
                if not dc_id:
                    return dc
                try:
                    one = requests.get(f"{host}/api/common/channel/one",
                                       headers=headers,
                                       params={"id": dc_id}, timeout=15)
                    if one.status_code == 200:
                        od = one.json()
                        if od.get("code") == 0:
                            gc = od.get("data")
                            if gc and isinstance(gc, dict):
                                for fld in ("gbManufacturer", "gbLongitude", "gbLatitude",
                                            "gbName", "gbCivilCode",
                                            "gbModel", "gbOwner", "gbAddress", "gbPassword", "gbDeviceId"):
                                    if fld in gc and gc[fld] is not None:
                                        dc[fld] = gc[fld]
                except Exception:
                    pass
                return dc
            try:
                with ThreadPoolExecutor(max_workers=self.max_workers) as ex:
                    list(ex.map(merge_one, channels))
            except Exception:
                pass
            for ch in channels:
                ch["_device_id"] = device_id
                ch["_device_name"] = device_name
                all_channels.append(ch)

        self.root.after(0, lambda: self._close_progress())

        # 构建数据列表
        new_cache = []
        for ch in all_channels:
            ch_id = ch.get("id")
            old_row = next((r for r in self.summary_cache
                          if str(r.get("id", "")) == str(ch_id)), None)
            if old_row is None:
                update_time = now_str
            elif any(str(old_row.get(k, "")) != str(ch.get(k, ""))
                     for k in ("name", "gbName", "civilCode", "gbManufacturer",
                               "gbModel", "gbLongitude", "gbLatitude", "gbAddress", "gbPassword")):
                update_time = now_str
            else:
                update_time = old_row.get("update_time", now_str)

            new_cache.append({
                "device_name": ch.get("_device_name", ""),
                "device_id": ch.get("_device_id", ""),
                "gbDeviceId": ch.get("gbDeviceId", ""),
                "name": ch.get("name", ""),
                "gbName": ch.get("gbName", ""),
                "channelType": ch.get("channelType", 0),
                "civilCode": ch.get("civilCode", ""),
                "gbLongitude": ch.get("gbLongitude", 0),
                "gbLatitude": ch.get("gbLatitude", 0),
                "gbManufacturer": ch.get("gbManufacturer", ""),
                "gbModel": ch.get("gbModel", ""),
                "gbOwner": ch.get("gbOwner", ""),
                "gbAddress": ch.get("gbAddress", ""),
                "gbPassword": ch.get("gbPassword", ""),
                "id": ch.get("id", ""),
                "update_time": update_time,
            })

        # 同步到缓存
        self.summary_cache = new_cache
        self._save_summary_cache()

        # 更新 UI
        self.root.after(0, lambda: self._fill_tree_from_list(self.summary_tree_live, new_cache))
        self.root.after(0, lambda: self._fill_tree_from_list(self.summary_tree_cache, new_cache))
        self.root.after(0, lambda: self.summary_win.title(
            f"通道总表 - 实时: {len(new_cache)} 个通道 ({now_str})"))
        self.root.after(0, lambda: self.set_statusbar(
            f"实时查询完成: {len(new_cache)} 个通道, 已同步到缓存"))

    # 保留旧方法引用避免报错
    _do_summary_query = _do_live_query

    def _show_summary_window(self, gen_time):
        """显示或刷新总表窗口"""
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        total = len(self.summary_data)

        if self.summary_win is not None:
            try:
                self.summary_win.title(f"通道总表 - 共 {total} 个通道（最后汇总: {gen_time}）")
                for item in self.summary_tree.get_children():
                    self.summary_tree.delete(item)
                self._populate_summary_tree()
                if self.summary_status_var:
                    self.summary_status_var.set(
                        f"共 {total} 个通道  |  最后汇总: {gen_time}  |  双击编辑")
                # 刷新后重新应用搜索
                if hasattr(self, "summary_search_var") and self.summary_search_var.get().strip():
                    kw = self.summary_search_var.get().strip().lower()
                    items = self.summary_tree.get_children()
                    total_items = len(items)
                    match = 0
                    search_cols = (0, 3, 4, 6, 9, 11, 12, 13)
                    for item in items:
                        vals = self.summary_tree.item(item, "values")
                        found = any(ci < len(vals) and kw in str(vals[ci]).lower() for ci in search_cols)
                        if found:
                            match += 1
                        else:
                            self.summary_tree.detach(item)
                    if hasattr(self, "summary_match_var"):
                        self.summary_match_var.set(f"匹配: {match}/{total_items} 条")
                return
            except tk.TclError:
                self.summary_win = None
                self.summary_tree = None

        # 创建新窗口
        self.summary_win = tk.Toplevel(self.root)
        self.summary_win.title(f"通道总表 - 共 {total} 个通道（最后汇总: {gen_time}）")
        self.summary_win.geometry("1200x700")
        self.summary_win.minsize(900, 500)

        def on_close():
            self.summary_win.destroy()
            self.summary_win = None
            self.summary_tree = None
            self.summary_status_var = None
        self.summary_win.protocol("WM_DELETE_WINDOW", on_close)

        toolbar = ttk.Frame(self.summary_win)
        toolbar.pack(fill=tk.X, padx=10, pady=(8, 0))
        ttk.Label(toolbar, text="通道总表",
                  font=("Microsoft YaHei", 11, "bold")).pack(side=tk.LEFT)
        ttk.Button(toolbar, text=" 刷新总表",
                   command=self.generate_summary_table).pack(side=tk.LEFT, padx=(10, 0))
        ttk.Label(toolbar, text=f"共 {total} 个通道",
                  foreground="gray").pack(side=tk.RIGHT)

        # 搜索栏
        search_frame = ttk.Frame(self.summary_win)
        search_frame.pack(fill=tk.X, padx=10, pady=(4, 0))
        ttk.Label(search_frame, text="🔍 搜索:",
                  font=("Microsoft YaHei", 9)).pack(side=tk.LEFT, padx=(0, 5))
        self.summary_search_var = tk.StringVar()
        search_timer = [None]
        self.summary_match_var = tk.StringVar(value=f"匹配: {total}/{total} 条")
        self.summary_match_items = []  # 当前匹配的 item 列表
        self.summary_match_idx = -1    # 当前定位到第几个匹配
        search_entry = ttk.Entry(search_frame, textvariable=self.summary_search_var, width=30)
        search_entry.pack(side=tk.LEFT, padx=(0, 5))
        search_entry.focus_set()

        # 可搜索列: 设备名称(0), 设备ID(1), 通道名称(3), 治理后名称(4),
        # 通道类型(5), 区域编码(6), 厂家(9), 设备型号(11), 设备归属(12), 地址(13), 国标编码(2)
        search_cols = (0, 1, 2, 3, 4, 5, 6, 9, 11, 12, 13)

        def _clear_highlight():
            for item in self.summary_tree.get_children():
                self.summary_tree.item(item, tags=())

        def _highlight_item(item):
            _clear_highlight()
            self.summary_tree.item(item, tags=("search_hit",))
            self.summary_tree.tag_configure("search_hit",
                background="#FFF176", foreground="#000000")
            self.summary_tree.see(item)
            self.summary_tree.selection_set(item)
            self.summary_tree.focus(item)
            # 闪烁 3 次
            for i in range(3):
                def flash_on(cnt=i*2, it=item):
                    self.summary_tree.item(it, tags=("search_flash",))
                    self.summary_tree.tag_configure("search_flash",
                        background="#FFD600", foreground="#000000")
                def flash_off(cnt=i*2+1, it=item):
                    self.summary_tree.item(it, tags=("search_hit",))
                    self.summary_tree.tag_configure("search_hit",
                        background="#FFF176", foreground="#000000")
                self.summary_win.after(i * 300, flash_on)
                self.summary_win.after(i * 300 + 150, flash_off)

        def do_search():
            kw = self.summary_search_var.get().strip().lower()
            self.summary_match_items = []
            self.summary_match_idx = -1
            _clear_highlight()
            if not kw:
                for item in self.summary_tree.get_children():
                    self.summary_tree.reattach(item, "", "end")
                total = len(self.summary_tree.get_children())
                self.summary_match_var.set(f"匹配: {total}/{total} 条")
                return
            items = self.summary_tree.get_children()
            total_items = len(items)
            match = 0
            for item in items:
                vals = self.summary_tree.item(item, "values")
                found = False
                for ci in search_cols:
                    if ci < len(vals) and kw in str(vals[ci]).lower():
                        found = True
                        break
                if found:
                    if not self.summary_tree.parent(item):
                        self.summary_tree.reattach(item, "", "end")
                    self.summary_match_items.append(item)
                    match += 1
                else:
                    if self.summary_tree.parent(item):
                        self.summary_tree.detach(item)
            if match > 0:
                self.summary_match_idx = 0
                _highlight_item(self.summary_match_items[0])
                self.summary_match_var.set(
                    f"匹配: {match}/{total_items} 条  (第 1/{match} 条)")
            else:
                self.summary_match_var.set(f"无匹配结果  共 {total_items} 条")

        def go_next():
            n = len(self.summary_match_items)
            if n == 0:
                return
            self.summary_match_idx = (self.summary_match_idx + 1) % n
            _highlight_item(self.summary_match_items[self.summary_match_idx])
            self.summary_match_var.set(
                f"匹配: {n}/{len(self.summary_tree.get_children())} 条  "
                f"(第 {self.summary_match_idx+1}/{n} 条)")

        def go_prev():
            n = len(self.summary_match_items)
            if n == 0:
                return
            self.summary_match_idx = (self.summary_match_idx - 1) % n
            _highlight_item(self.summary_match_items[self.summary_match_idx])
            self.summary_match_var.set(
                f"匹配: {n}/{len(self.summary_tree.get_children())} 条  "
                f"(第 {self.summary_match_idx+1}/{n} 条)")

        def schedule_search(*args):
            if search_timer[0]:
                self.summary_win.after_cancel(search_timer[0])
            search_timer[0] = self.summary_win.after(300, do_search)

        self.summary_search_var.trace_add("write", schedule_search)
        search_entry.bind("<Return>", lambda e: do_search())

        ttk.Button(search_frame, text="↑ 上一个",
                   command=go_prev, width=10).pack(side=tk.LEFT, padx=(0, 3))
        ttk.Button(search_frame, text="↓ 下一个",
                   command=go_next, width=10).pack(side=tk.LEFT, padx=(0, 3))
        ttk.Button(search_frame, text="清除",
                   command=lambda: self.summary_search_var.set("")).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Label(search_frame, textvariable=self.summary_match_var,
                  foreground="gray").pack(side=tk.LEFT)

        frame = ttk.Frame(self.summary_win)
        frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        frame.grid_rowconfigure(0, weight=1)
        frame.grid_columnconfigure(0, weight=1)

        columns = ("设备名称", "设备ID", "国标编码", "通道名称", "治理后名称", "通道类型",
                   "区域编码", "经度", "纬度", "厂家", "数据库ID",
                   "设备型号", "设备归属", "地址", "密码", "更新时间")
        self.summary_tree = ttk.Treeview(frame, columns=columns, show="headings", height=20)
        col_widths = [100, 140, 100, 160, 150, 60, 80, 60, 60, 100, 60, 80, 80, 120, 60, 140]
        for col, w in zip(columns, col_widths):
            self.summary_tree.heading(col, text=col)
            self.summary_tree.column(col, width=w, anchor=tk.CENTER, minwidth=w)

        vsb = ttk.Scrollbar(frame, orient=tk.VERTICAL, command=self.summary_tree.yview)
        hsb = ttk.Scrollbar(frame, orient=tk.HORIZONTAL, command=self.summary_tree.xview)
        self.summary_tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.summary_tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        self._populate_summary_tree()

        # 双击编辑
        edit_entry_ref = [None]
        edit_item_ref = [None]
        edit_col_ref = [None]

        def cancel_edit():
            if edit_entry_ref[0]:
                edit_entry_ref[0].destroy()
                edit_entry_ref[0] = None
                edit_item_ref[0] = None
                edit_col_ref[0] = None

        def save_edit():
            if not edit_entry_ref[0]:
                return
            new_val = edit_entry_ref[0].get().strip()
            it, col = edit_item_ref[0], edit_col_ref[0]
            cancel_edit()
            if not it or not new_val:
                return
            vals = self.summary_tree.item(it, "values")
            if not vals:
                return
            db_id_in_tree = vals[10]
            ch_id = None
            ch_info = None
            for cid, entry in self.summary_data.items():
                if str(entry["ch"].get("id", "")) == db_id_in_tree:
                    ch_id = cid
                    ch_info = entry["ch"]
                    break
            if ch_info is None:
                return

            col_map = {
                "#3": ("gbDeviceId", "国标编码"),
                "#4": ("name", "通道名称"),
                "#5": ("gbName", "治理后名称"),
                "#7": ("civilCode", "区域编码"),
                "#8": ("gbLongitude", "经度"),
                "#9": ("gbLatitude", "纬度"),
                "#10": ("gbManufacturer", "厂家"),
                "#12": ("gbModel", "设备型号"),
                "#13": ("gbOwner", "设备归属"),
                "#14": ("gbAddress", "地址"),
                "#15": ("gbPassword", "密码"),
            }
            if col not in col_map:
                return
            field, fld_name = col_map[col]

            if col in ("#8", "#9"):
                try:
                    float(new_val)
                except ValueError:
                    messagebox.showerror("错误", f"{fld_name} 必须是数字", parent=self.summary_win)
                    return

            if not messagebox.askyesno("确认",
                    f"将 {fld_name} 改为 '{new_val}'？", parent=self.summary_win):
                return

            host = self.server_host.get().strip().rstrip('/')
            req_headers = {"Accept": "*/*", "access-token": self.access_token,
                           "Content-Type": "application/json"}
            if field == "name":
                upd = {"gbName": new_val}
            elif field == "gbName":
                upd = {"gbName": new_val}
            elif field == "civilCode":
                upd = {"gbCivilCode": new_val}
            elif field == "gbLongitude":
                upd = {"gbLongitude": float(new_val)}
            elif field == "gbLatitude":
                upd = {"gbLatitude": float(new_val)}
            elif field in ("gbManufacturer", "gbModel", "gbOwner", "gbAddress", "gbPassword", "gbDeviceId"):
                upd = {field: new_val}
            else:
                return

            try:
                body = self.build_channel_body(ch_info, upd)
                resp = requests.post(f"{host}/api/common/channel/update",
                                     headers=req_headers, json=body, timeout=15)
                if resp.status_code == 200 and resp.json().get("code") == 0:
                    self.summary_tree.set(it, col, new_val)
                    for k, v in upd.items():
                        ch_info[k] = v
                    self._sync_after_update(ch_info, upd)
                    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    self.summary_tree.set(it, "#16", now)
                    if ch_id:
                        self.summary_data[ch_id]["update_time"] = now
                    self.set_statusbar(f"修改成功: {fld_name}")
                else:
                    msg = resp.json().get("msg", "修改失败")
                    messagebox.showerror("失败", msg, parent=self.summary_win)
            except Exception as e:
                messagebox.showerror("异常", str(e), parent=self.summary_win)

        def on_dblclick(event):
            col = self.summary_tree.identify_column(event.x)
            if col in ("#1", "#2", "#6", "#11", "#16"):
                return
            cancel_edit()
            it = self.summary_tree.identify_row(event.y)
            if not it:
                return
            val = self.summary_tree.set(it, col)
            bbox = self.summary_tree.bbox(it, col)
            if not bbox:
                return
            x, y, w, h = bbox
            entry = tk.Entry(self.summary_tree, font=("Microsoft YaHei", 9))
            entry.place(x=x, y=y, width=w, height=h)
            entry.insert(0, val)
            entry.select_range(0, tk.END)
            entry.focus_set()
            entry.bind("<Return>", lambda e: save_edit())
            entry.bind("<FocusOut>", lambda e: self.summary_win.after(200, save_edit))
            edit_entry_ref[0] = entry
            edit_item_ref[0] = it
            edit_col_ref[0] = col

        self.summary_tree.bind("<Double-1>", on_dblclick)

        self.summary_status_var = tk.StringVar(
            value=f"共 {total} 个通道  |  最后汇总: {gen_time}  |  双击编辑")
        status_bar = ttk.Label(self.summary_win, textvariable=self.summary_status_var,
                                relief=tk.SUNKEN, anchor=tk.W,
                                font=("Microsoft YaHei", 8), padding=(5, 2))
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)

        self.set_statusbar(f"总表已生成: {total} 个通道，汇总时间: {gen_time}")

    def _populate_summary_tree(self):
        """填充总表树形数据"""
        if not self.summary_tree:
            return
        for item in self.summary_tree.get_children():
            self.summary_tree.delete(item)
        for ch_id, entry in self.summary_data.items():
            ch = entry["ch"]
            update_time = entry.get("update_time", "")
            ch_type = "子目录" if ch.get("channelType") else "设备通道"
            self.summary_tree.insert("", tk.END, values=(
                ch.get("_device_name", ""),
                ch.get("_device_id", ""),
                ch.get("gbDeviceId", ""),
                ch.get("name", ""),
                ch.get("gbName", ""),
                ch_type,
                ch.get("civilCode", ""),
                ch.get("gbLongitude", 0),
                ch.get("gbLatitude", 0),
                ch.get("gbManufacturer", ""),
                ch.get("id", ""),
                ch.get("gbModel", ""),
                ch.get("gbOwner", ""),
                ch.get("gbAddress", ""),
                ch.get("gbPassword", ""),
                update_time,
            ))

    # ---------- 并发分页查询通道 ----------
    def _concurrent_channel_query(self, device_id, page_size=100, progress=None):
        """并发分页查询设备通道，返回 (channels, total)
           progress: 可选回调 (current, total, text)
        """
        host = self.server_host.get().strip().rstrip('/')
        token = self.access_token
        headers = {"Accept": "*/*", "access-token": token}
        url = f"{host}/api/device/query/devices/{device_id}/channels"
        base_params = {"query": "", "cameraQuery": "", "nvrQuery": ""}

        if progress:
            progress(0, 1, "正在获取总页数...")

        # 先查第一页获取总数
        try:
            r = requests.get(url, headers=headers, params={
                **base_params, "page": 1, "count": page_size}, timeout=30)
            if r.status_code != 200:
                return [], 0
            data = r.json()
            if data.get("code") != 0:
                return [], 0
            inner = data.get("data", {})
            first_batch = inner.get("list", [])
            total = inner.get("total", 0) or len(first_batch)
        except Exception:
            return [], 0

        if total <= page_size:
            if progress:
                progress(1, 1, f"查询完成，共 {total} 个通道")
            return first_batch, total

        total_pages = (total + page_size - 1) // page_size
        pages_list = {1: first_batch}
        page_range = range(2, total_pages + 1)

        if progress:
            progress(0, total_pages, f"共 {total_pages} 页，正在并发查询...")

        def fetch_page(pg):
            try:
                resp = requests.get(url, headers=headers, params={
                    **base_params, "page": pg, "count": page_size}, timeout=30)
                if resp.status_code == 200:
                    d = resp.json()
                    if d.get("code") == 0:
                        return pg, d.get("data", {}).get("list", [])
            except Exception:
                pass
            return pg, []

        fetched = [len(first_batch)]
        done = [1]
        with ThreadPoolExecutor(max_workers=self.max_workers) as ex:
            fut_map = {ex.submit(fetch_page, p): p for p in page_range}
            for fut in as_completed(fut_map):
                pg, lst = fut.result()
                pages_list[pg] = lst
                fetched[0] += len(lst)
                done[0] += 1
                if progress:
                    progress(fetched[0], total,
                        f"正在查询 ({fetched[0]}/{total} 个通道)...")

        all_channels = []
        for pg in sorted(pages_list):
            all_channels.extend(pages_list[pg])

        if progress:
            progress(total, total, f"查询完成，共 {total} 个通道")
        return all_channels, total

    # ========== 设备列表相关 ==========

    def do_query_devices(self):
        """查询全部国标设备（并发分页）"""
        if not self.access_token:
            messagebox.showwarning("警告", "请先登录")
            return
        self.set_statusbar("正在查询全部国标设备...")
        self.dev_count_var.set("查询中...")
        host = self.server_host.get().strip().rstrip('/')
        token = self.access_token

        def task():
            nonlocal host, token
            try:
                url = f"{host}/api/device/query/devices"
                headers = {
                    "Accept": "*/*",
                    "access-token": token,
                    "Content-Type": "application/x-www-form-urlencoded"
                }
                params = {"query": "", "status": ""}
                count = 100

                # 先查第1页获取总数
                try:
                    r = requests.get(url, headers=headers, params={
                        **params, "page": 1, "count": count}, timeout=30)
                    if r.status_code != 200:
                        self.root.after(0, lambda: self._devices_fail(f"HTTP {r.status_code}"))
                        return
                    data = r.json()
                    if data.get("code") != 0:
                        self.root.after(0, lambda m=data.get("msg", "未知错误"): self._devices_fail(m))
                        return
                    inner = data.get("data", {})
                    first_batch = inner.get("list", [])
                    total = inner.get("total", 0) or len(first_batch)
                except Exception as e:
                    self.root.after(0, lambda e=e: self._devices_fail(str(e)))
                    return

                if total <= count:
                    self.all_devices = first_batch
                    self.root.after(0, lambda: self._devices_success(first_batch, total))
                    return

                # 并发查询剩余页
                total_pages = (total + count - 1) // count
                pages_dict = {1: first_batch}
                page_range = range(2, total_pages + 1)
                fetched_count = [len(first_batch)]

                def fetch_page(pg):
                    try:
                        resp = requests.get(url, headers=headers, params={
                            **params, "page": pg, "count": count}, timeout=30)
                        if resp.status_code == 200:
                            d = resp.json()
                            if d.get("code") == 0:
                                lst = d.get("data", {}).get("list", [])
                                fetched_count[0] += len(lst)
                                self.root.after(0, lambda c=fetched_count[0], t=total:
                                    self.set_statusbar(f"正在查询设备 ({c}/{t})..."))
                                return pg, lst
                    except Exception:
                        pass
                    return pg, []

                with ThreadPoolExecutor(max_workers=self.max_workers) as ex:
                    fut_map = {ex.submit(fetch_page, p): p for p in page_range}
                    for fut in as_completed(fut_map):
                        pg, lst = fut.result()
                        pages_dict[pg] = lst

                all_devices = []
                for pg in sorted(pages_dict):
                    all_devices.extend(pages_dict[pg])

                self.all_devices = all_devices
                self.root.after(0, lambda: self._devices_success(all_devices, total))

            except Exception as e:
                self.root.after(0, lambda e=e: self._devices_fail(str(e)))

        threading.Thread(target=task, daemon=True).start()

    def _devices_success(self, devices, total):
        self.dev_tree.delete(*self.dev_tree.get_children())
        self.dev_check_vars.clear()
        self._dev_all_items = []
        self.dev_count_var.set(f"设备数: {total}")

        # 分批插入UI，每批500条避免卡死
        batch_size = 500
        total_devs = len(devices)
        inserted = [0]
        stats = [0, 0]

        def insert_batch():
            start = inserted[0]
            end = min(start + batch_size, total_devs)
            for dev in devices[start:end]:
                device_id = dev.get("deviceId", "")
                name = dev.get("name", "")
                raw_online = dev.get("onLine")
                is_online = (raw_online is True) or (
                    str(raw_online).strip().lower() in ("true", "1", "on", "online", "yes"))
                online = "在线" if is_online else "离线"
                tag = "dev_online" if is_online else "dev_offline"
                stats[0 if is_online else 1] += 1
                model = dev.get("model", dev.get("gbModel", ""))
                mfr = dev.get("manufacturer", dev.get("gbManufacturer", ""))
                var = tk.BooleanVar(value=False)
                values = ("☐", device_id, name, online, model, mfr)
                item = self.dev_tree.insert("", tk.END, values=values, tags=(tag,))
                self.dev_check_vars[item] = var
                self._dev_all_items.append(item)
            inserted[0] = end
            if inserted[0] < total_devs:
                pct = int(inserted[0] / total_devs * 100)
                self.set_statusbar(f"正在渲染设备列表 ({inserted[0]}/{total_devs} {pct}%)...")
                self.root.after(10, insert_batch)
            else:
                self.dev_count_var.set(
                    f"设备数: {total}（在线 {stats[0]} / 离线 {stats[1]}）")
                self.set_statusbar(
                    f"查询成功 - 共 {total} 个国标设备（在线 {stats[0]} / 离线 {stats[1]}）")
                self.update_ui_state()
                # 若当前有搜索关键字，刷新后重新应用过滤
                kw_now = self.search_var.get().strip() if getattr(self, "search_var", None) else ""
                if kw_now:
                    self._filter_device_list(kw_now)

        insert_batch()

    def _update_dev_header(self):
        """更新设备列表 ☐ 表头状态（只统计当前可见/搜索结果）"""
        visible = [it for it in self.dev_tree.get_children()
                   if it in self.dev_check_vars]
        if not visible:
            self.dev_tree.heading("#1", text="☐")
            return
        all_checked = all(self.dev_check_vars[it].get() for it in visible)
        any_checked = any(self.dev_check_vars[it].get() for it in visible)
        if all_checked:
            self.dev_tree.heading("#1", text="☑")
        elif any_checked:
            self.dev_tree.heading("#1", text="☐")
        else:
            self.dev_tree.heading("#1", text="☐")

    def toggle_dev_select_all(self):
        """点击 ☐ 表头 = 全选/取消全选（只作用于当前可见/搜索结果）"""
        visible = [it for it in self.dev_tree.get_children()
                   if it in self.dev_check_vars]
        if not visible:
            return
        # 当前可见项是否已全部勾选：是则取消，否则全选
        all_checked = all(self.dev_check_vars[it].get() for it in visible)
        new_state = not all_checked
        for item in visible:
            self.dev_check_vars[item].set(new_state)
            self.dev_tree.set(item, "#1", "☑" if new_state else "☐")
        self._update_dev_header()

    def on_dev_checkbox_click(self, event):
        """设备列表复选框点击（仅处理数据行的点击，表头点击由 toggle_dev_select_all 处理）"""
        region = self.dev_tree.identify_region(event.x, event.y)
        if region != "cell":
            return
        col = self.dev_tree.identify_column(event.x)
        if col != "#1":
            return
        item = self.dev_tree.identify_row(event.y)
        if not item:
            return
        var = self.dev_check_vars.get(item)
        if var:
            var.set(not var.get())
            self.dev_tree.set(item, "#1", "☑" if var.get() else "☐")
            self._update_dev_header()
        return "break"

    def _devices_fail(self, msg):
        self.dev_count_var.set("查询失败")
        self.set_statusbar(f"设备列表查询失败: {msg}")
        messagebox.showerror("查询失败", msg)

    def on_device_double_click(self, event):
        """设备列表双击 - 弹出新窗口显示通道"""
        item = self.dev_tree.identify_row(event.y)
        if not item:
            return
        values = self.dev_tree.item(item, "values")
        if not values:
            return
        device_id = values[1]
        device_name = values[2]
        self.set_statusbar(f"正在加载设备 {device_name} 的通道...")
        threading.Thread(target=self._open_device_window,
                         args=(device_id, device_name), daemon=True).start()

    def _open_device_window(self, device_id, device_name, focus_gbid=None):
        """后台查询通道并在新窗口展示（并发分页+进度条）"""
        host = self.server_host.get().strip().rstrip('/')
        token = self.access_token
        try:
            headers = {"Accept": "*/*", "access-token": token}
            self.root.after(0, lambda: self._show_progress(
                f"正在查询 {device_name}", 1))

            def on_progress(c, t, text):
                self.root.after(0, lambda: self.progress.update(c, t, text))

            channels, total = self._concurrent_channel_query(
                device_id, progress=on_progress)
            # 进度条继续显示合并全局通道数据
            merge_done = [0]
            merge_total = len(channels)

            def merge_one(dc):
                dc_id = dc.get("id") or dc.get("gbId")
                if not dc_id:
                    return dc
                try:
                    one_resp = requests.get(f"{host}/api/common/channel/one",
                                            headers=headers,
                                            params={"id": dc_id}, timeout=15)
                    if one_resp.status_code == 200:
                        od = one_resp.json()
                        if od.get("code") == 0:
                            gc = od.get("data")
                            if gc and isinstance(gc, dict):
                                for fld in ("gbManufacturer", "gbLongitude", "gbLatitude",
                                            "gbName", "gbCivilCode",
                                            "gbModel", "gbOwner", "gbAddress", "gbPassword", "gbDeviceId"):
                                    if fld in gc and gc[fld] is not None:
                                        dc[fld] = gc[fld]
                except Exception:
                    pass
                return dc

            def merge_with_progress(dc):
                result = merge_one(dc)
                merge_done[0] += 1
                if merge_done[0] % 50 == 0:
                    on_progress(merge_done[0], merge_total,
                        f"合并通道数据 ({merge_done[0]}/{merge_total})...")
                return result

            with ThreadPoolExecutor(max_workers=self.max_workers) as ex:
                list(ex.map(merge_with_progress, channels))
            self.root.after(0, lambda: self._close_progress())
        except Exception as e:
            self.root.after(0, lambda e=e:
                messagebox.showerror("查询失败", str(e)))
            return
        # 在新窗口中显示
        self.root.after(0, lambda: self._show_device_window(
            device_id, device_name, channels, focus_gbid))

    def _show_device_window(self, device_id, device_name, channels, focus_gbid=None):
        """创建新窗口展示设备通道列表（含编辑、导入导出）"""
        win = tk.Toplevel(self.root)
        win.title(f"通道列表 - {device_name} ({device_id})")
        win.geometry("1000x680")
        win.minsize(850, 500)

        # ---- 顶部工具栏 ----
        toolbar = ttk.Frame(win)
        toolbar.pack(fill=tk.X, padx=10, pady=(8, 0))
        ttk.Label(toolbar, text=f"设备: {device_name}    ID: {device_id}",
                  font=("Microsoft YaHei", 11, "bold")).pack(side=tk.LEFT)
        ttk.Label(toolbar, text=f"共 {len(channels)} 个通道",
                  foreground="gray").pack(side=tk.RIGHT)

        # 按钮行
        btn_row = ttk.Frame(win)
        btn_row.pack(fill=tk.X, padx=10, pady=(5, 0))
        ttk.Button(btn_row, text=" 刷新",
                   command=lambda: self._win_refresh(win, device_id, device_name,
                                                     tree, item_to_ch, check_vars, set_st)).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(btn_row, text="导出Excel",
                   command=lambda: self._win_export(win, channels, device_name)).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(btn_row, text="导入Excel",
                   command=lambda: self._win_import(win, channels, device_id, device_name)).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_row, text="批量修改(名称/编码/坐标/区划)",
                   command=lambda: self._win_batch_modify(win, tree, check_vars, item_to_ch)).pack(side=tk.LEFT, padx=5)
        ttk.Label(btn_row, text="双击单元格修改", foreground="gray",
                  font=("Microsoft YaHei", 9)).pack(side=tk.RIGHT)

        # ---- 通道表格（带复选框）----
        frame = ttk.Frame(win)
        frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        frame.grid_rowconfigure(0, weight=1)
        frame.grid_columnconfigure(0, weight=1)

        columns = ("☐", "序号", "通道名称", "治理后名称", "国标编码", "通道类型", "区域编码", "经度", "纬度", "厂家", "数据库ID", "状态")
        tree = ttk.Treeview(frame, columns=columns, show="headings", height=20)
        col_widths = [30, 40, 200, 150, 140, 80, 100, 80, 80, 120, 80, 55]
        for col, w in zip(columns, col_widths):
            tree.heading(col, text=col)
            tree.column(col, width=w, anchor=tk.CENTER, minwidth=w)
        # 通道在线/离线状态颜色区分
        tree.tag_configure("ch_online", background="#E8F5E9", foreground="#1B5E20")
        tree.tag_configure("ch_offline", background="#FFEBEE", foreground="#B71C1C")

        # 表头 ☐ 点击 = 全选/取消全选
        def update_ch_header():
            if not check_vars:
                return
            all_checked = all(v.get() for v in check_vars.values())
            tree.heading("#1", text="☑" if all_checked else "☐")

        def toggle_all_ch():
            if not check_vars:
                return
            all_checked = all(v.get() for v in check_vars.values())
            new_state = not all_checked
            for item, v in check_vars.items():
                v.set(new_state)
                tree.set(item, "#1", "☑" if new_state else "☐")
            update_ch_header()
        tree.heading("#1", command=toggle_all_ch)

        vsb = ttk.Scrollbar(frame, orient=tk.VERTICAL, command=tree.yview)
        hsb = ttk.Scrollbar(frame, orient=tk.HORIZONTAL, command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        # 存储数据
        item_to_ch = {}
        check_vars = {}
        for i, ch in enumerate(channels, 1):
            var = tk.BooleanVar(value=False)
            ch_online = str(ch.get("status", "")).strip().upper() == "ON"
            item = tree.insert("", tk.END, values=(
                "☐", i,
                ch.get("name", ""),
                ch.get("gbName", ""),
                ch.get("gbDeviceId", ""),
                "子目录" if ch.get("channelType") else "设备通道",
                ch.get("civilCode", ""),
                ch.get("gbLongitude", 0),
                ch.get("gbLatitude", 0),
                ch.get("gbManufacturer", ""),
                ch.get("id", ""),
                "在线" if ch_online else "离线",
            ), tags=("ch_online" if ch_online else "ch_offline",))
            item_to_ch[item] = ch
            check_vars[item] = var

        # 若由搜索结果打开，定位并高亮匹配的通道
        if focus_gbid:
            for _it, _ch in item_to_ch.items():
                if (str(_ch.get("gbDeviceId", "")) == str(focus_gbid)
                        or str(_ch.get("id", "")) == str(focus_gbid)):
                    tree.selection_set(_it)
                    tree.focus(_it)
                    tree.see(_it)
                    tree.item(_it, tags=("hit",))
                    tree.tag_configure("hit", background="#FFF176", foreground="#000000")
                    break

        # 复选框点击
        def on_chk_click(event):
            region = tree.identify_region(event.x, event.y)
            if region != "cell":
                return
            col = tree.identify_column(event.x)
            if col != "#1":
                return
            it = tree.identify_row(event.y)
            if it and it in check_vars:
                v = check_vars[it]
                v.set(not v.get())
                tree.set(it, "#1", "☑" if v.get() else "☐")
                update_ch_header()
            return "break"

        tree.bind("<Button-1>", on_chk_click)

        # 双击编辑
        edit_entry_ref = [None]
        edit_item_ref = [None]
        edit_col_ref = [None]

        def cancel_edit():
            if edit_entry_ref[0]:
                edit_entry_ref[0].destroy()
                edit_entry_ref[0] = None
                edit_item_ref[0] = None
                edit_col_ref[0] = None

        def save_edit():
            if not edit_entry_ref[0]:
                return
            new_val = edit_entry_ref[0].get().strip()
            it, col = edit_item_ref[0], edit_col_ref[0]
            cancel_edit()
            if not it or not new_val:
                return
            ch = item_to_ch.get(it)
            if not ch:
                return
            # 判断是哪一列
            if col == "#3":  # 通道名称
                if new_val == ch.get("name", ""):
                    return
                upd = {"gbName": new_val}
                fld = "名称"
            elif col == "#4":  # 治理后名称
                if new_val == ch.get("gbName", ""):
                    return
                upd = {"gbName": new_val}
                fld = "治理后名称"
            elif col == "#5":  # 国标编码
                if new_val == ch.get("gbDeviceId", ""):
                    return
                upd = {"gbDeviceId": new_val}
                fld = "国标编码"
            elif col == "#7":  # 区域编码
                if new_val == ch.get("civilCode", ""):
                    return
                upd = {"gbCivilCode": new_val}
                fld = "区域编码"
            elif col == "#8":  # 经度
                try:
                    nv = float(new_val)
                except ValueError:
                    messagebox.showerror("错误", "经度必须是数字", parent=win)
                    return
                old = float(ch.get("gbLongitude", 0) or 0)
                if abs(nv - old) < 0.000001:
                    return
                upd = {"gbLongitude": nv}
                fld = "经度"
            elif col == "#9":  # 纬度
                try:
                    nv = float(new_val)
                except ValueError:
                    messagebox.showerror("错误", "纬度必须是数字", parent=win)
                    return
                old = float(ch.get("gbLatitude", 0) or 0)
                if abs(nv - old) < 0.000001:
                    return
                upd = {"gbLatitude": nv}
                fld = "纬度"
            elif col == "#10":  # 厂家
                if new_val == ch.get("gbManufacturer", ""):
                    return
                upd = {"gbManufacturer": new_val}
                fld = "厂家"
            else:
                return
            if not messagebox.askyesno("确认",
                    f"将 {fld} 改为 '{new_val}'？", parent=win):
                return
            # 发请求
            host = self.server_host.get().strip().rstrip('/')
            headers = {"Accept": "*/*", "access-token": self.access_token,
                       "Content-Type": "application/json"}
            body = self.build_channel_body(ch, upd)
            try:
                resp = requests.post(f"{host}/api/common/channel/update",
                                     headers=headers, json=body, timeout=15)
                if resp.status_code == 200 and resp.json().get("code") == 0:
                    tree.set(it, col, new_val)
                    for k, v in upd.items():
                        ch[k] = v
                    self._sync_after_update(ch, upd)
                    self.set_statusbar(f"修改成功: {fld}")
                else:
                    msg = resp.json().get("msg", "修改失败")
                    messagebox.showerror("失败", msg, parent=win)
            except Exception as e:
                messagebox.showerror("异常", str(e), parent=win)

        def on_dblclick(event):
            col = tree.identify_column(event.x)
            if col in ("#1", "#2", "#6", "#11", "#12"):
                return
            cancel_edit()
            it = tree.identify_row(event.y)
            if not it:
                return
            val = tree.set(it, col)
            bbox = tree.bbox(it, col)
            if not bbox:
                return
            x, y, w, h = bbox
            entry = tk.Entry(tree, font=("Microsoft YaHei", 9))
            entry.place(x=x, y=y, width=w, height=h)
            entry.insert(0, val)
            entry.select_range(0, tk.END)
            entry.focus_set()
            entry.bind("<Return>", lambda e: save_edit())
            entry.bind("<FocusOut>", lambda e: win.after(200, save_edit))
            edit_entry_ref[0] = entry
            edit_item_ref[0] = it
            edit_col_ref[0] = col

        tree.bind("<Double-1>", on_dblclick)

        # 底部状态
        status_var = tk.StringVar(value="就绪")
        status_bar = ttk.Label(win, textvariable=status_var, relief=tk.SUNKEN,
                               anchor=tk.W, font=("Microsoft YaHei", 8), padding=(5, 2))
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)

        def set_st(msg):
            status_var.set(msg)

        # ---- 窗口内的导入导出 ----
        def do_win_export():
            if not channels:
                messagebox.showwarning("提示", "通道列表为空", parent=win)
                return
            f = filedialog.asksaveasfilename(defaultextension=".xlsx",
                filetypes=[("Excel", "*.xlsx")], title="导出通道",
                initialfile=f"{device_name}.xlsx")
            if not f:
                return
            wb = Workbook()
            ws = wb.active
            ws.title = "通道列表"
            hdrs = ["设备名称", "设备ID", "国标编码", "通道名称", "治理后名称",
                    "通道类型", "区域编码", "经度", "纬度", "厂家", "数据库ID",
                    "设备型号", "设备归属", "地址", "密码", "状态"]
            for c, h in enumerate(hdrs, 1):
                cell = ws.cell(row=1, column=c, value=h)
                cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
                cell.font = Font(color="FFFFFF", bold=True)
                cell.alignment = Alignment(horizontal="center")
            for i, ch in enumerate(channels, 1):
                is_online = str(ch.get("status", "")).strip().upper() == "ON"
                row = [device_name, device_id,
                       ch.get("gbDeviceId", ""),
                       ch.get("name", ""),
                       ch.get("gbName", ""),
                       "子目录" if ch.get("channelType") else "设备通道",
                       ch.get("civilCode", ""),
                       ch.get("gbLongitude", 0), ch.get("gbLatitude", 0),
                       ch.get("gbManufacturer", ""), ch.get("id", ""),
                       ch.get("gbModel", ""), ch.get("gbOwner", ""),
                       ch.get("gbAddress", ""), ch.get("gbPassword", ""),
                       "在线" if is_online else "离线"]
                for j, v in enumerate(row, 1):
                    ws.cell(row=i + 1, column=j, value=v)
                apply_excel_row_status(ws, i + 1, len(row), is_online)
            for i, w in enumerate([18, 24, 10, 25, 20, 10, 15, 10, 10, 15, 10, 10, 12, 18, 10, 8], 1):
                ws.column_dimensions[ws.cell(1, i).column_letter].width = w
            wb.save(f)
            set_st(f"导出成功: {os.path.basename(f)}")

        def do_win_import():
            f = filedialog.askopenfilename(title="选择修改后的Excel",
                filetypes=[("Excel", "*.xlsx")])
            if not f:
                return
            try:
                wb = load_workbook(f)
                ws = wb.active
            except Exception as e:
                messagebox.showerror("读取失败", str(e), parent=win)
                return
            excel_data = {}
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row or len(row) < 11:
                    continue
                did = row[10]
                if not did:
                    continue
                try:
                    did = int(did)
                except:
                    continue
                excel_data[did] = {
                    "name": str(row[3] or "").strip(),
                    "gbDeviceId": str(row[2] if len(row) > 2 else "" or "").strip(),
                    "gbName": str(row[4] if len(row) > 4 else "" or "").strip(),
                    "civilCode": str(row[6] or "").strip(),
                    "gbLongitude": str(row[7] or "").strip(),
                    "gbLatitude": str(row[8] or "").strip(),
                    "gbManufacturer": str(row[9] or "").strip(),
                    "gbModel": str(row[11] if len(row) > 11 else "" or "").strip(),
                    "gbOwner": str(row[12] if len(row) > 12 else "" or "").strip(),
                    "gbAddress": str(row[13] if len(row) > 13 else "" or "").strip(),
                    "gbPassword": str(row[14] if len(row) > 14 else "" or "").strip(),
                }
            if not excel_data:
                messagebox.showwarning("无数据", "Excel无有效数据", parent=win)
                return
            # 列选择对话框
            selected = self.show_column_select_dialog()
            if selected is None:
                return
            tasks = []
            for ch in channels:
                cid = ch.get("id")
                if cid in excel_data:
                    d = excel_data[cid]
                    n = d["name"]
                    gn = d.get("gbName", "")
                    gd = d.get("gbDeviceId", "")
                    c = d["civilCode"]
                    lo = d["gbLongitude"]
                    la = d["gbLatitude"]
                    mf = d["gbManufacturer"]
                    md = d.get("gbModel", "")
                    ow = d.get("gbOwner", "")
                    ad = d.get("gbAddress", "")
                    pw = d.get("gbPassword", "")
                    if (("name" in selected and n and n != ch.get("name", "")) or ("gbName" in selected and gn and gn != ch.get("gbName", "")) or ("gbDeviceId" in selected and gd and gd != ch.get("gbDeviceId", ch.get("deviceId", ""))) or ("civilCode" in selected and c and c != ch.get("civilCode", "")) or
                        ("gbLongitude" in selected and lo and str(lo) != str(ch.get("gbLongitude", 0))) or
                        ("gbLatitude" in selected and la and str(la) != str(ch.get("gbLatitude", 0))) or
                        ("gbManufacturer" in selected and mf != ch.get("gbManufacturer", "")) or
                        ("gbModel" in selected and md and md != ch.get("gbModel", "")) or
                        ("gbOwner" in selected and ow and ow != ch.get("gbOwner", "")) or
                        ("gbAddress" in selected and ad and ad != ch.get("gbAddress", "")) or
                        ("gbPassword" in selected and pw and pw != ch.get("gbPassword", ""))):
                        tasks.append((ch, n, gn, gd, c, lo, la, mf, md, ow, ad, pw))
            if not tasks:
                messagebox.showinfo("提示", "没有需要修改的数据", parent=win)
                return
            if not messagebox.askyesno("确认",
                    f"检测到 {len(tasks)} 条修改，是否提交？", parent=win):
                return
            set_st("正在导入...")
            threading.Thread(target=self._win_batch_update,
                args=(win, tasks, tree, item_to_ch, set_st, selected), daemon=True).start()

        # 绑定按钮
        for child in btn_row.winfo_children():
            if isinstance(child, ttk.Button):
                txt = child.cget("text")
                if "导出" in txt:
                    child.configure(command=do_win_export)
                elif "导入" in txt:
                    child.configure(command=do_win_import)

        # 关闭按钮
        ttk.Button(win, text="关闭", command=win.destroy).pack(pady=(0, 8))

    def _win_batch_update(self, win, tasks, tree, item_to_ch, set_st, selected):
        """窗口内批量提交导入的修改（并发8线程）"""
        host = self.server_host.get().strip().rstrip('/')
        headers = {"Accept": "*/*", "access-token": self.access_token,
                   "Content-Type": "application/json"}
        total = len(tasks)
        done_count = [0]
        success = [0]
        fail = [0]
        updated_channels = []

        def do_update(task):
            ch, nn, gnn, gd, nc, lo, la, mf, md, ow, ad, pw = task
            upd = {}
            # 对比时优先用 gb 前缀字段（合并后的值）
            if "gbDeviceId" in selected and gd and gd != ch.get("gbDeviceId", ch.get("deviceId", "")):
                upd["gbDeviceId"] = gd
            if "gbName" in selected and gnn and gnn != ch.get("gbName", ""):
                upd["gbName"] = gnn
            elif "name" in selected and nn and nn != ch.get("name", ""):
                upd["gbName"] = nn
            if "civilCode" in selected and nc and nc != ch.get("gbCivilCode", ch.get("civilCode", "")):
                upd["gbCivilCode"] = nc
            if "gbLongitude" in selected and lo:
                try:
                    val = float(lo)
                    if abs(val - float(ch.get("gbLongitude", 0) or 0)) > 0.000001:
                        upd["gbLongitude"] = val
                except ValueError:
                    pass
            if "gbLatitude" in selected and la:
                try:
                    val = float(la)
                    if abs(val - float(ch.get("gbLatitude", 0) or 0)) > 0.000001:
                        upd["gbLatitude"] = val
                except ValueError:
                    pass
            if "gbManufacturer" in selected and mf and mf != ch.get("gbManufacturer", ""):
                upd["gbManufacturer"] = mf
            if "gbModel" in selected and md and md != ch.get("gbModel", ""):
                upd["gbModel"] = md
            if "gbOwner" in selected and ow and ow != ch.get("gbOwner", ""):
                upd["gbOwner"] = ow
            if "gbAddress" in selected and ad and ad != ch.get("gbAddress", ""):
                upd["gbAddress"] = ad
            if "gbPassword" in selected and pw and pw != ch.get("gbPassword", ""):
                upd["gbPassword"] = pw
            if not upd:
                return True, ch, None
            try:
                body = self.build_channel_body(ch, upd)
                resp = requests.post(f"{host}/api/common/channel/update",
                                     headers=headers, json=body, timeout=15)
                if resp.status_code == 200 and resp.json().get("code") == 0:
                    for k, v in upd.items():
                        ch[k] = v
                    self._sync_after_update(ch, upd)
                    return True, ch, None
            except Exception:
                pass
            return False, None, upd

        with ThreadPoolExecutor(max_workers=self.max_workers) as executor:
            futures = {executor.submit(do_update, task): task for task in tasks}
            for future in as_completed(futures):
                ok, ch, upd = future.result()
                if ok:
                    success[0] += 1
                    if ch:
                        updated_channels.append(ch)
                else:
                    fail[0] += 1
                done_count[0] += 1
                self.root.after(0, lambda c=done_count[0], t=total:
                    set_st(f"导入中 ({c}/{t})..."))
        self.root.after(0, lambda: set_st(f"导入完成: 成功 {success[0]}, 失败 {fail[0]}"))
        self.root.after(0, lambda: messagebox.showinfo("结果",
            f"成功: {success[0]} 条\n失败: {fail[0]} 条", parent=win))
        if success[0] > 0:
            self.root.after(0, lambda: self._refresh_win_tree(tree, [t[0] for t in tasks], item_to_ch))

    def _win_batch_region(self, win, tree, check_vars, item_to_ch):
        """弹窗内批量修改区域编码"""
        checked = [it for it, var in check_vars.items() if var.get()]
        if not checked:
            messagebox.showwarning("提示", "请先勾选要修改的通道", parent=win)
            return
        new_region = simpledialog.askstring("批量修改区域编码",
                                            f"已选中 {len(checked)} 个通道\n请输入新的区域编码:",
                                            parent=win)
        if not new_region or not new_region.strip():
            return
        new_region = new_region.strip()
        if not messagebox.askyesno("确认",
                f"将为选中的 {len(checked)} 个通道设置区域编码为:\n'{new_region}'?\n\n确认修改?",
                parent=win):
            return
        threading.Thread(target=self._win_do_batch_region,
                         args=(win, checked, tree, new_region, item_to_ch), daemon=True).start()

    def _win_do_batch_region(self, win, checked_items, tree, new_region, item_to_ch):
        """实际执行批量修改（并发8线程）"""
        host = self.server_host.get().strip().rstrip('/')
        headers = {"Accept": "*/*", "access-token": self.access_token,
                   "Content-Type": "application/json"}
        total = len(checked_items)
        done_count = [0]
        success = [0]
        fail = [0]

        def do_update(it):
            ch = item_to_ch.get(it)
            if not ch:
                return False, None, None
            updates = {"gbCivilCode": new_region}
            try:
                body = self.build_channel_body(ch, updates)
                resp = requests.post(f"{host}/api/common/channel/update",
                                     headers=headers, json=body, timeout=15)
                if resp.status_code == 200 and resp.json().get("code") == 0:
                    return True, ch, it
            except Exception:
                pass
            return False, None, None

        with ThreadPoolExecutor(max_workers=self.max_workers) as executor:
            futures = {executor.submit(do_update, it): it for it in checked_items}
            for future in as_completed(futures):
                ok, ch, it = future.result()
                if ok:
                    success[0] += 1
                    if ch and it:
                        self._sync_after_update(ch, {"gbCivilCode": new_region})
                        self.root.after(0, lambda i=it: tree.set(i, "#7", new_region))
                else:
                    fail[0] += 1
                done_count[0] += 1
                self.root.after(0, lambda c=done_count[0], t=total:
                    self.set_statusbar(f"批量修改中 ({c}/{t})..."))
        self.root.after(0, lambda: self.set_statusbar(
            f"批量修改完成: 成功 {success[0]}, 失败 {fail[0]}"))
        self.root.after(0, lambda: messagebox.showinfo("结果",
            f"成功: {success[0]} 条\n失败: {fail[0]} 条", parent=win))

    def _win_refresh(self, win, device_id, device_name,
                     tree, item_to_ch, check_vars, set_st):
        """重新查询设备通道并刷新窗口表格"""
        set_st("刷新中...")
        threading.Thread(target=self._do_win_refresh,
            args=(win, device_id, device_name,
                  tree, item_to_ch, check_vars, set_st), daemon=True).start()

    def _do_win_refresh(self, win, device_id, device_name,
                        tree, item_to_ch, check_vars, set_st):
        """后台重新查询并刷新表格（并发分页）"""
        host = self.server_host.get().strip().rstrip('/')
        token = self.access_token
        try:
            headers = {"Accept": "*/*", "access-token": token}
            new_channels, total = self._concurrent_channel_query(device_id)
            # 并发合并全局通道数据
            merge_done = [0]
            merge_total = len(new_channels)

            def merge_one(dc):
                dc_id = dc.get("id") or dc.get("gbId")
                if not dc_id:
                    return dc
                try:
                    one_resp = requests.get(f"{host}/api/common/channel/one",
                                            headers=headers,
                                            params={"id": dc_id}, timeout=15)
                    if one_resp.status_code == 200:
                        od = one_resp.json()
                        if od.get("code") == 0:
                            gc = od.get("data")
                            if gc and isinstance(gc, dict):
                                for fld in ("gbManufacturer", "gbLongitude", "gbLatitude",
                                            "gbName", "gbCivilCode",
                                            "gbModel", "gbOwner", "gbAddress", "gbPassword", "gbDeviceId"):
                                    if fld in gc and gc[fld] is not None:
                                        dc[fld] = gc[fld]
                except Exception:
                    pass
                return dc

            def merge_with_progress(dc):
                result = merge_one(dc)
                merge_done[0] += 1
                if merge_done[0] % 100 == 0:
                    self.root.after(0, lambda c=merge_done[0], t=merge_total:
                        set_st(f"合并通道数据 ({c}/{t})..."))
                return result

            with ThreadPoolExecutor(max_workers=self.max_workers) as ex:
                list(ex.map(merge_with_progress, new_channels))
        except Exception as e:
            self.root.after(0, lambda e=e: set_st(f"刷新失败: {e}"))
            return
        # 在主线程更新表格
        self.root.after(0, lambda: self._rebuild_win_tree(
            win, tree, new_channels, item_to_ch, check_vars, set_st))

    def _rebuild_win_tree(self, win, tree, new_channels, item_to_ch, check_vars, set_st):
        """重建窗口表格数据"""
        # 清除旧数据
        for item in tree.get_children():
            tree.delete(item)
        item_to_ch.clear()
        check_vars.clear()
        # 填入新数据
        for i, ch in enumerate(new_channels, 1):
            var = tk.BooleanVar(value=False)
            ch_online = str(ch.get("status", "")).strip().upper() == "ON"
            item = tree.insert("", tk.END, values=(
                "☐", i,
                ch.get("name", ""),
                ch.get("gbName", ""),
                ch.get("gbDeviceId", ""),
                "子目录" if ch.get("channelType") else "设备通道",
                ch.get("civilCode", ""),
                ch.get("gbLongitude", 0),
                ch.get("gbLatitude", 0),
                ch.get("gbManufacturer", ""),
                ch.get("id", ""),
                "在线" if ch_online else "离线",
            ), tags=("ch_online" if ch_online else "ch_offline",))
            item_to_ch[item] = ch
            check_vars[item] = var
        # 更新标题栏的通道数
        for child in win.winfo_children():
            if isinstance(child, ttk.Frame):
                for sub in child.winfo_children():
                    if isinstance(sub, ttk.Label) and "共" in sub.cget("text"):
                        sub.configure(text=f"共 {len(new_channels)} 个通道")
                        break
        set_st(f"已刷新，共 {len(new_channels)} 个通道")

    @staticmethod
    def _refresh_win_tree(tree, channels, item_to_ch):
        """刷新窗口内表格显示"""
        for item in tree.get_children():
            ch = item_to_ch.get(item)
            if ch:
                tree.set(item, "#3", ch.get("name", ""))
                tree.set(item, "#4", ch.get("gbName", ""))
                tree.set(item, "#5", ch.get("gbDeviceId", ""))
                tree.set(item, "#7", ch.get("civilCode", ""))
                tree.set(item, "#8", ch.get("gbLongitude", 0))
                tree.set(item, "#9", ch.get("gbLatitude", 0))
                tree.set(item, "#10", ch.get("gbManufacturer", ""))
                ch_online = str(ch.get("status", "")).strip().upper() == "ON"
                tree.set(item, "#12", "在线" if ch_online else "离线")
                tree.item(item, tags=("ch_online" if ch_online else "ch_offline",))

    # ========== 通道查询 ==========

    def do_query_channels(self):
        if not self.access_token:
            messagebox.showwarning("警告", "请先登录")
            return
        if not self.selected_device_id:
            messagebox.showwarning("提示", "请先从左侧设备列表中选择一个设备")
            return
        device_id = self.selected_device_id
        self.set_statusbar(f"正在查询设备 {device_id} 的全部通道...")
        self.query_btn.configure(state=tk.DISABLED, text="查询中...")
        self.cancel_edit()

        def task():
            try:
                host = self.server_host.get().strip().rstrip('/')
                headers = {
                    "Accept": "*/*",
                    "access-token": self.access_token,
                    "Content-Type": "application/x-www-form-urlencoded"
                }
                all_channels, total = self._concurrent_channel_query(device_id)

                if not all_channels and total == 0:
                    self.root.after(0, lambda: self._query_fail("未查询到通道数据"))
                    return

                # 并发查询全局通道，合并厂家/经纬度等字段
                try:
                    def merge_one(dc):
                        dc_id = dc.get("id") or dc.get("gbId")
                        if not dc_id:
                            return dc
                        try:
                            one_resp = requests.get(f"{host}/api/common/channel/one",
                                                    headers=headers,
                                                    params={"id": dc_id}, timeout=15)
                            if one_resp.status_code == 200:
                                od = one_resp.json()
                                if od.get("code") == 0:
                                    gc = od.get("data")
                                    if gc and isinstance(gc, dict):
                                        for fld in ("gbManufacturer", "gbLongitude", "gbLatitude",
                                                    "gbName", "gbCivilCode",
                                                    "gbModel", "gbOwner", "gbAddress", "gbPassword", "gbDeviceId"):
                                            if fld in gc and gc[fld] is not None:
                                                dc[fld] = gc[fld]
                        except Exception:
                            pass
                        return dc

                    with ThreadPoolExecutor(max_workers=self.max_workers) as ex:
                        list(ex.map(merge_one, all_channels))
                except Exception as e:
                    import traceback
                    print(f"查询全局通道异常: {e}")
                    traceback.print_exc()

                self.all_channels = all_channels
                self.total_channels = total
                self.root.after(0, lambda: self._query_success(all_channels, total, device_id))

            except Exception as e:
                self.root.after(0, lambda e=e: self._query_fail(str(e)))

        threading.Thread(target=task, daemon=True).start()

    def _query_success(self, channels, total, device_id):
        self.query_btn.configure(state=tk.NORMAL, text=" 查询通道")
        self.tree.delete(*self.tree.get_children())
        self.item_to_channel.clear()
        self.check_vars.clear()
        self.select_all_var.set(False)

        for i, ch in enumerate(channels, 1):
            db_id = ch.get("id")
            ch_type = ch.get("channelType", 0)
            type_text = "子目录" if ch_type else "设备通道"
            var = tk.BooleanVar(value=False)
            values = ("☐", i, ch.get("deviceId", ""), ch.get("name", ""), type_text, ch.get("civilCode", ""), ch.get("gbLongitude", 0), ch.get("gbLatitude", 0), ch.get("gbManufacturer", ""), ch.get("id", ""))
            item = self.tree.insert("", tk.END, values=values)
            self.item_to_channel[item] = ch
            self.check_vars[item] = var
            var.trace_add("write", lambda *args, it=item: self.update_check_display(it))

        self.page_info_var.set(f"共 {total} 条")
        self.set_statusbar(f"查询成功 - 设备 {device_id} 下共 {total} 个通道")
        self.update_ui_state()

    def _query_fail(self, msg):
        self.query_btn.configure(state=tk.NORMAL, text=" 查询通道")
        self.set_statusbar(f"查询失败: {msg}")
        messagebox.showerror("查询失败", msg)

    # ---------- 复选框 ----------
    def update_check_display(self, item):
        var = self.check_vars.get(item)
        if var:
            self.tree.set(item, "#1", "☑" if var.get() else "☐")

    def on_checkbox_click(self, event):
        if self.tree.identify_column(event.x) != "#1":
            return
        item = self.tree.identify_row(event.y)
        if not item:
            return
        var = self.check_vars.get(item)
        if var:
            var.set(not var.get())
            self.update_select_all_state()

    def toggle_select_all(self):
        state = self.select_all_var.get()
        for var in self.check_vars.values():
            var.set(state)

    def update_select_all_state(self):
        if not self.check_vars:
            self.select_all_var.set(False)
            return
        all_checked = all(v.get() for v in self.check_vars.values())
        self.select_all_var.set(all_checked)

    def get_selected_channels(self):
        return [self.item_to_channel[it] for it, var in self.check_vars.items()
                if var.get() and it in self.item_to_channel]

    # ---------- 批量修改区域编码 ----------
    def batch_modify_region(self):
        selected = self.get_selected_channels()
        if not selected:
            messagebox.showwarning("提示", "请至少勾选一个通道")
            return
        new_region = simpledialog.askstring("批量修改区域编码",
                                            f"已选中 {len(selected)} 个通道\n请输入新的区域编码:",
                                            parent=self.root)
        if not new_region or not new_region.strip():
            return
        new_region = new_region.strip()
        if not messagebox.askyesno("确认", f"将为选中的 {len(selected)} 个通道设置区域编码为:\n'{new_region}'?\n\n确认修改?"):
            return
        self.batch_region_btn.configure(state=tk.DISABLED)
        self.set_statusbar("正在批量修改区域编码...")
        threading.Thread(target=self._batch_update_region, args=(selected, new_region), daemon=True).start()

    def _batch_update_region(self, channels, new_region):
        host = self.server_host.get().strip().rstrip('/')
        headers = {"Accept": "*/*", "access-token": self.access_token, "Content-Type": "application/json"}
        total = len(channels)
        done_count = [0]

        def do_update(ch):
            updates = {"gbCivilCode": new_region}
            try:
                body = self.build_channel_body(ch, updates)
                resp = requests.post(f"{host}/api/common/channel/update", headers=headers, json=body, timeout=15)
                if resp.status_code == 200 and resp.json().get("code") == 0:
                    return True
            except:
                pass
            return False

        success = 0
        fail = 0
        with ThreadPoolExecutor(max_workers=self.max_workers) as executor:
            futures = {executor.submit(do_update, ch): ch for ch in channels}
            for future in as_completed(futures):
                if future.result():
                    success += 1
                else:
                    fail += 1
                done_count[0] += 1
                self.root.after(0, lambda c=done_count[0], t=total:
                    self.set_statusbar(f"批量修改中: {c}/{t}"))
        self.root.after(0, lambda: self._batch_finished(success, fail))

    @staticmethod
    def _val(v, default=""):
        """取非None的值，None转默认值"""
        return v if v is not None else default

    @staticmethod
    def _num(v, default=0):
        """取非None的数值"""
        if v is None:
            return default
        try:
            return float(v)
        except (ValueError, TypeError):
            return default

    @staticmethod
    def _sync_after_update(ch, updates):
        """更新成功后，把 gb 前缀字段回写到短字段，保证两套字段一致"""
        if "gbName" in updates:
            ch["name"] = updates["gbName"]
            ch["gbName"] = updates["gbName"]
        if "gbDeviceId" in updates:
            ch["deviceId"] = updates["gbDeviceId"]
            ch["gbDeviceId"] = updates["gbDeviceId"]
        if "gbCivilCode" in updates:
            ch["civilCode"] = updates["gbCivilCode"]
            ch["gbCivilCode"] = updates["gbCivilCode"]

    def build_channel_body(self, channel, updates):
        """构建 body：gbId + 有值的已有字段 + 要更新的字段
        注意：设备通道查询返回短名称(id, deviceId, name, civilCode)，
        但全局通道 API 需要 gb 前缀(gbId, gbDeviceId, gbName, gbCivilCode)，
        这里做字段映射。
        """
        # gbId：兼容设备通道(id)和全局通道(gbId)两种字段名
        gb_id_val = channel.get("id") or channel.get("gbId") or 0
        body = {"gbId": gb_id_val}
        # 字段映射：(body里的key, channel里的key, 默认值)
        field_map = [
            # 修复: gbDeviceId(合并/编辑后的最新国标编码)优先，deviceId(短字段)仅兜底
            ("gbDeviceId", "deviceId", ""),
            ("gatewayDeviceId", "gatewayDeviceId", ""),
            ("gbManufacturer", "gbManufacturer", ""),
            ("gbModel", "gbModel", ""),
            ("gbOwner", "gbOwner", ""),
            ("gbCivilCode", "civilCode", ""),
            ("gbBlock", "gbBlock", ""),
            ("gbAddress", "gbAddress", ""),
            ("gbParental", "gbParental", 0),
            ("gbParentId", "gbParentId", ""),
            ("gbSafetyWay", "gbSafetyWay", 0),
            ("gbRegisterWay", "gbRegisterWay", 0),
            ("gbCertNum", "gbCertNum", ""),
            ("gbCertifiable", "gbCertifiable", 0),
            ("gbErrCode", "gbErrCode", 0),
            ("gbEndTime", "gbEndTime", ""),
            ("gbSecrecy", "gbSecrecy", 0),
            ("gbIpAddress", "gbIpAddress", ""),
            ("gbPort", "gbPort", 0),
            ("gbPassword", "gbPassword", ""),
            ("gbStatus", "gbStatus", ""),
            ("gbLongitude", "gbLongitude", 0),
            ("gbLatitude", "gbLatitude", 0),
            ("gpsAltitude", "gpsAltitude", 0),
            ("gpsSpeed", "gpsSpeed", 0),
            ("gpsDirection", "gpsDirection", 0),
            ("gpsTime", "gpsTime", ""),
            ("gbBusinessGroupId", "gbBusinessGroupId", ""),
            ("gbPtzType", "gbPtzType", 0),
            ("gbPositionType", "gbPositionType", 0),
            ("gbRoomType", "gbRoomType", 0),
            ("gbUseType", "gbUseType", 0),
            ("gbSupplyLightType", "gbSupplyLightType", 0),
            ("gbDirectionType", "gbDirectionType", 0),
            ("gbResolution", "gbResolution", ""),
            ("gbDownloadSpeed", "gbDownloadSpeed", ""),
            ("gbSvcSpaceSupportMod", "gbSvcSpaceSupportMod", 0),
            ("gbSvcTimeSupportMode", "gbSvcTimeSupportMode", 0),
            ("recordPLan", "recordPLan", 0),
            ("dataType", "dataType", 0),
            ("dataDeviceId", "dataDeviceId", 0),
            ("createTime", "createTime", ""),
            ("updateTime", "updateTime", ""),
        ]
        for body_key, ch_key, dflt in field_map:
            # 兼容短名称(id/name)和gb前缀(gbId/gbName)
            # 修复: gb前缀字段(合并/编辑后的最新值)优先，短字段仅兜底，避免旧值覆盖国标编码
            val = channel.get(body_key) or channel.get(ch_key) or dflt
            if val not in (None, "", 0, 0.0):
                body[body_key] = val
        body.update(updates)
        return body

    def do_update(self, channel, updates, new_value, item, column):
        try:
            host = self.server_host.get().strip().rstrip('/')
            headers = {"Accept": "*/*", "access-token": self.access_token, "Content-Type": "application/json"}
            body = self.build_channel_body(channel, updates)
            url = f"{host}/api/common/channel/update"
            resp = requests.post(url, headers=headers, json=body, timeout=15)
            
            if resp.status_code == 200:
                resp_data = resp.json()
                if resp_data.get("code") == 0:
                    # 更新树显示
                    self.root.after(0, lambda: self.tree.set(item, column, new_value))
                    # 更新本地 channel dict
                    dc = self.item_to_channel.get(item)
                    if dc:
                        for k, v in updates.items():
                            dc[k] = v
                        self._sync_after_update(dc, updates)
                    self.root.after(0, lambda: self.set_statusbar("修改成功"))
                else:
                    msg = resp_data.get("msg", f"code={resp_data.get('code')}")
                    self.root.after(0, lambda m=msg: messagebox.showerror("修改失败", m))
            else:
                msg = f"HTTP {resp.status_code}"
                try:
                    msg = resp.json().get("msg", msg)
                except:
                    pass
                self.root.after(0, lambda m=msg: messagebox.showerror("修改失败", m))
        except Exception as e:
            import traceback
            traceback.print_exc()
            self.root.after(0, lambda e=e: messagebox.showerror("修改异常", str(e)))

    def _batch_finished(self, success, fail):
        self.batch_region_btn.configure(state=tk.NORMAL)
        self.set_statusbar(f"批量修改完成: 成功 {success}, 失败 {fail}")
        messagebox.showinfo("结果", f"成功: {success}\n失败: {fail}")
        if success > 0:
            self.do_query_channels()

    # ---------- 双击编辑 ----------
    def on_double_click(self, event):
        col = self.tree.identify_column(event.x)
        if col == "#1":
            return
        if self.edit_entry:
            self.save_edit()
        item = self.tree.identify_row(event.y)
        if not item or col not in ("#4", "#6", "#7", "#8", "#9"):
            return
        self.edit_item = item
        self.edit_column = col
        value = self.tree.set(item, col)
        bbox = self.tree.bbox(item, col)
        if not bbox:
            return
        x, y, w, h = bbox
        self.edit_entry = tk.Entry(self.tree, font=("Microsoft YaHei", 9))
        self.edit_entry.place(x=x, y=y, width=w, height=h)
        self.edit_entry.insert(0, value)
        self.edit_entry.select_range(0, tk.END)
        self.edit_entry.focus_set()
        self.edit_entry.bind("<Return>", lambda e: self.save_edit())
        self.edit_entry.bind("<FocusOut>", self.on_focus_out)

    def on_focus_out(self, event):
        if self.edit_entry:
            self.root.after(100, self.save_edit)

    def save_edit(self):
        if not self.edit_entry:
            return
        new_value = self.edit_entry.get().strip()
        item, col = self.edit_item, self.edit_column
        self.cancel_edit()
        if not item or not new_value:
            return
        channel = self.item_to_channel.get(item)
        if not channel:
            return
        if col == "#4":
            old = channel.get("name", "")
            if new_value == old:
                return
            updates = {"gbName": new_value}
            field = "名称"
        elif col == "#6":
            old = channel.get("civilCode", "")
            if new_value == old:
                return
            updates = {"gbCivilCode": new_value}
            field = "区域编码"
        elif col == "#7":
            try:
                new_val = float(new_value)
            except ValueError:
                self.root.after(0, lambda: messagebox.showerror("错误", "经度必须是数字"))
                return
            old = channel.get("gbLongitude", 0)
            if old == "" or old is None:
                old = 0
            try:
                old = float(old)
            except (ValueError, TypeError):
                old = 0.0
            if abs(new_val - old) < 0.000001:
                return
            updates = {"gbLongitude": new_val}
            field = "经度"
        elif col == "#8":
            try:
                new_val = float(new_value)
            except ValueError:
                self.root.after(0, lambda: messagebox.showerror("错误", "纬度必须是数字"))
                return
            old = channel.get("gbLatitude", 0)
            if old == "" or old is None:
                old = 0
            try:
                old = float(old)
            except (ValueError, TypeError):
                old = 0.0
            if abs(new_val - old) < 0.000001:
                return
            updates = {"gbLatitude": new_val}
            field = "纬度"
        else:
            old = channel.get("gbManufacturer", "")
            if old is None:
                old = ""
            if new_value == old:
                return
            updates = {"gbManufacturer": new_value}
            field = "厂家"
        if not messagebox.askyesno("确认", f"将 {field} 从 '{old}' 改为 '{new_value}'?"):
            return
        threading.Thread(target=self.do_update, args=(channel, updates, new_value, item, col), daemon=True).start()

    def cancel_edit(self):
        if self.edit_entry:
            self.edit_entry.destroy()
            self.edit_entry = None
            self.edit_item = None
            self.edit_column = None



    # ---------- 导出选中设备的所有通道 ----------
    def export_selected_devices(self):
        """导出左侧勾选的设备下的全部通道"""
        if not self.access_token:
            messagebox.showwarning("警告", "请先登录")
            return
        if not HAS_OPENPYXL:
            messagebox.showerror("缺少库", "请安装 openpyxl: pip install openpyxl")
            return
        # 获取勾选的设备（只取当前可见/搜索结果）
        checked_items = [it for it in self.dev_tree.get_children()
                         if self.dev_check_vars.get(it) and self.dev_check_vars[it].get()]
        if not checked_items:
            messagebox.showwarning("提示", "请先在左侧设备列表中勾选要导出的设备（点击 ☐ 框）")
            return
        selected_devices = []
        for item in checked_items:
            values = self.dev_tree.item(item, "values")
            if values:
                dev_id = values[1]  # 设备ID在第2列（索引1）
                for dev in self.all_devices:
                    if dev.get("deviceId", "") == dev_id:
                        selected_devices.append(dev)
                        break
        if not selected_devices:
            messagebox.showwarning("提示", "未找到选中的设备数据")
            return
        if not messagebox.askyesno("确认", f"将导出 {len(selected_devices)} 个选中设备的全部通道，\n是否继续?"):
            return
        # 默认文件名 = 设备名称
        name_list = [d.get("name", f"设备{i+1}") for i, d in enumerate(selected_devices)]
        default_name = "、".join(name_list[:3])
        if len(name_list) > 3:
            default_name += f"等{len(name_list)}个设备"
        default_name += ".xlsx"
        file = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                             filetypes=[("Excel", "*.xlsx")],
                                             title="导出选中通道",
                                             initialfile=default_name)
        if not file:
            return
        self.set_statusbar("正在导出选中设备通道...")
        threading.Thread(target=self._do_export_selected,
                         args=(file, selected_devices), daemon=True).start()

    def _do_export_selected(self, file, devices):
        try:
            host = self.server_host.get().strip().rstrip('/')
            token = self.access_token
            headers = {"Accept": "*/*", "access-token": token}
            all_rows = []
            total = len(devices)
            for idx, dev in enumerate(devices, 1):
                device_id = dev.get("deviceId", "")
                device_name = dev.get("name", "")
                self.root.after(0, lambda c=idx, d=device_name:
                    self.set_statusbar(f"导出中 ({c}/{total}): {d}"))
                try:
                    channels, _ = self._concurrent_channel_query(device_id)
                    # 并发合并全局通道数据
                    def merge_one(dc):
                        dc_id = dc.get("id") or dc.get("gbId")
                        if not dc_id:
                            return dc
                        try:
                            one = requests.get(f"{host}/api/common/channel/one",
                                               headers=headers,
                                               params={"id": dc_id}, timeout=15)
                            if one.status_code == 200:
                                od = one.json()
                                if od.get("code") == 0:
                                    gc = od.get("data")
                                    if gc and isinstance(gc, dict):
                                        for f in ("gbManufacturer", "gbLongitude", "gbLatitude",
                                                  "gbName", "gbCivilCode",
                                                  "gbModel", "gbOwner", "gbAddress", "gbPassword", "gbDeviceId"):
                                            if f in gc and gc[f] is not None:
                                                dc[f] = gc[f]
                        except Exception:
                            pass
                        return dc
                    with ThreadPoolExecutor(max_workers=self.max_workers) as ex:
                        list(ex.map(merge_one, channels))
                    for ch in channels:
                        all_rows.append((
                            device_name,
                            device_id,
                            ch.get("gbDeviceId", ""),
                            ch.get("name", ""),
                            ch.get("gbName", ""),
                            "子目录" if ch.get("channelType") else "设备通道",
                            ch.get("civilCode", ""),
                            ch.get("gbLongitude", 0),
                            ch.get("gbLatitude", 0),
                            ch.get("gbManufacturer", ""),
                            ch.get("id", ""),
                            ch.get("gbModel", ""),
                            ch.get("gbOwner", ""),
                            ch.get("gbAddress", ""),
                            ch.get("gbPassword", ""),
                            "在线" if str(ch.get("status", "")).strip().upper() == "ON" else "离线",
                        ))
                except Exception:
                    pass
            # 写入 Excel
            wb = Workbook()
            ws = wb.active
            ws.title = "通道列表"
            headers_row = ["设备名称", "设备ID", "国标编码", "通道名称", "治理后名称",
                           "通道类型", "区域编码", "经度", "纬度", "厂家", "数据库ID",
                           "设备型号", "设备归属", "地址", "密码", "状态"]
            for c, h in enumerate(headers_row, 1):
                cell = ws.cell(row=1, column=c, value=h)
                cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
                cell.font = Font(color="FFFFFF", bold=True)
                cell.alignment = Alignment(horizontal="center")
            for i, row_data in enumerate(all_rows, 1):
                for j, v in enumerate(row_data, 1):
                    ws.cell(row=i + 1, column=j, value=v)
                apply_excel_row_status(ws, i + 1, len(row_data),
                                       str(row_data[-1]) == "在线")
            col_widths = [18, 24, 10, 25, 20, 10, 15, 10, 10, 15, 10, 10, 12, 18, 10, 8]
            for i, w in enumerate(col_widths, 1):
                ws.column_dimensions[ws.cell(1, i).column_letter].width = w
            wb.save(file)
            self.root.after(0, lambda: self.set_statusbar(
                f"导出完成: {len(all_rows)} 条通道 → {os.path.basename(file)}"))
            self.root.after(0, lambda: messagebox.showinfo(
                "成功", f"共导出 {len(all_rows)} 条通道\n保存到: {file}"))
        except Exception as e:
            import traceback
            traceback.print_exc()
            self.root.after(0, lambda e=e: messagebox.showerror("导出失败", str(e)))

    # ---------- 导入（从"导出勾选通道"生成的Excel）----------
    def import_device_excel(self):
        """导入修改后的通道Excel（支持多设备）"""
        if not self.access_token:
            messagebox.showwarning("警告", "请先登录")
            return
        if not HAS_OPENPYXL:
            messagebox.showerror("缺少库", "请安装 openpyxl: pip install openpyxl")
            return
        file = filedialog.askopenfilename(title="选择修改后的Excel",
                                           filetypes=[("Excel", "*.xlsx")])
        if not file:
            return
        try:
            wb = load_workbook(file)
            ws = wb.active
        except Exception as e:
            messagebox.showerror("读取失败", str(e))
            return
        # 读取每一行
        updates_by_id = {}  # db_id → {field: new_value}
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or len(row) < 11:
                continue
            db_id = row[10]  # 数据库ID
            if not db_id:
                continue
            try:
                db_id = int(db_id)
            except (ValueError, TypeError):
                continue
            new_name = str(row[3] or "").strip()
            new_gbName = str(row[4] if len(row) > 4 else "" or "").strip()
            new_gbDeviceId = str(row[2] if len(row) > 2 else "" or "").strip()
            new_civil = str(row[6] or "").strip()
            new_lon = str(row[7] or "").strip()
            new_lat = str(row[8] or "").strip()
            new_mfr = str(row[9] or "").strip()
            new_model = str(row[11] if len(row) > 11 else "" or "").strip()
            new_owner = str(row[12] if len(row) > 12 else "" or "").strip()
            new_addr = str(row[13] if len(row) > 13 else "" or "").strip()
            new_pwd = str(row[14] if len(row) > 14 else "" or "").strip()
            updates_by_id[db_id] = (new_name, new_gbName, new_gbDeviceId, new_civil, new_lon, new_lat, new_mfr,
                                     new_model, new_owner, new_addr, new_pwd)
        if not updates_by_id:
            messagebox.showwarning("无数据", "Excel中未找到有效数据")
            return
        # 确认
        if not messagebox.askyesno("确认", f"检测到 {len(updates_by_id)} 条修改，是否提交?"):
            return
        selected = self.show_column_select_dialog()
        if selected is None:
            return
        self.set_statusbar("正在导入修改...")
        threading.Thread(target=self._do_import_device,
                         args=(file, updates_by_id, selected), daemon=True).start()

    def _do_import_device(self, file, updates_by_id, selected):
        """批量提交导入的修改（并发8线程）"""
        host = self.server_host.get().strip().rstrip('/')
        token = self.access_token
        headers = {"Accept": "*/*", "access-token": token,
                   "Content-Type": "application/json"}
        total = len(updates_by_id)
        done_count = [0]
        success = [0]
        fail = [0]

        def process_one(args):
            db_id, (new_name, new_gbName, new_gbDeviceId, new_civil, new_lon, new_lat, new_mfr,
                    new_model, new_owner, new_addr, new_pwd) = args
            try:
                one = requests.get(f"{host}/api/common/channel/one",
                                   headers=headers,
                                   params={"id": db_id}, timeout=15)
                if one.status_code != 200:
                    return False
                od = one.json()
                if od.get("code") != 0:
                    return False
                ch = od.get("data")
                if not ch or not isinstance(ch, dict):
                    return False
            except Exception:
                return False
            updates = {}
            if "gbDeviceId" in selected and new_gbDeviceId and new_gbDeviceId != ch.get("gbDeviceId", ch.get("deviceId", "")):
                updates["gbDeviceId"] = new_gbDeviceId
            if "gbName" in selected and new_gbName and new_gbName != ch.get("gbName", ""):
                updates["gbName"] = new_gbName
            elif "name" in selected and new_name and new_name != ch.get("name", ""):
                updates["gbName"] = new_name
            if "civilCode" in selected and new_civil and new_civil != ch.get("gbCivilCode", ch.get("civilCode", "")):
                updates["gbCivilCode"] = new_civil
            if "gbLongitude" in selected and new_lon:
                try:
                    val = float(new_lon)
                    old = float(ch.get("gbLongitude", 0) or 0)
                    if abs(val - old) > 0.000001:
                        updates["gbLongitude"] = val
                except ValueError:
                    pass
            if "gbLatitude" in selected and new_lat:
                try:
                    val = float(new_lat)
                    old = float(ch.get("gbLatitude", 0) or 0)
                    if abs(val - old) > 0.000001:
                        updates["gbLatitude"] = val
                except ValueError:
                    pass
            if "gbManufacturer" in selected and new_mfr and new_mfr != ch.get("gbManufacturer", ""):
                updates["gbManufacturer"] = new_mfr
            if "gbModel" in selected and new_model and new_model != ch.get("gbModel", ""):
                updates["gbModel"] = new_model
            if "gbOwner" in selected and new_owner and new_owner != ch.get("gbOwner", ""):
                updates["gbOwner"] = new_owner
            if "gbAddress" in selected and new_addr and new_addr != ch.get("gbAddress", ""):
                updates["gbAddress"] = new_addr
            if "gbPassword" in selected and new_pwd and new_pwd != ch.get("gbPassword", ""):
                updates["gbPassword"] = new_pwd
            if not updates:
                return True
            try:
                body = self.build_channel_body(ch, updates)
                resp = requests.post(f"{host}/api/common/channel/update",
                                     headers=headers, json=body, timeout=15)
                if resp.status_code == 200 and resp.json().get("code") == 0:
                    return True
            except Exception:
                pass
            return False

        with ThreadPoolExecutor(max_workers=self.max_workers) as executor:
            futures = {executor.submit(process_one, item): item
                       for item in updates_by_id.items()}
            for future in as_completed(futures):
                if future.result():
                    success[0] += 1
                else:
                    fail[0] += 1
                done_count[0] += 1
                self.root.after(0, lambda c=done_count[0], t=total:
                    self.set_statusbar(f"导入中 ({c}/{t})..."))

        self.root.after(0, lambda: messagebox.showinfo(
            "结果", f"成功: {success[0]} 条\n失败: {fail[0]} 条"))
        self.root.after(0, lambda: self.set_statusbar(
            f"导入完成: 成功 {success[0]}, 失败 {fail[0]}"))

    # ---------- 批量导入文件夹（文件名匹配设备名）----------
    def batch_import_by_folder(self):
        """一键导入：选文件夹，自动匹配文件名与设备名，逐设备导入通道"""
        if not self.access_token:
            messagebox.showwarning("警告", "请先登录")
            return
        if not HAS_OPENPYXL:
            messagebox.showerror("缺少库", "请安装 openpyxl: pip install openpyxl")
            return
        if not self.all_devices:
            messagebox.showwarning("提示", "请先刷新设备列表")
            return

        folder = filedialog.askdirectory(title="选择包含 Excel 文件的文件夹")
        if not folder:
            return

        # 扫描 xlsx 文件
        xlsx_files = [os.path.join(folder, f) for f in os.listdir(folder)
                      if f.lower().endswith(".xlsx")]
        if not xlsx_files:
            messagebox.showwarning("无文件", f"文件夹中未找到 .xlsx 文件:\n{folder}")
            return

        # 构建文件名→设备的映射：先用精确名称匹配，再回退到 deviceId 匹配
        matched = []  # [(filepath, device_dict), ...]
        unmatched_files = []

        # 建立快速查找表
        name_to_dev = {}
        id_to_dev = {}
        for dev in self.all_devices:
            dn = dev.get("name", "").strip()
            di = dev.get("deviceId", "").strip()
            if dn:
                name_to_dev[dn] = dev
            if di:
                id_to_dev[di] = dev

        for fpath in xlsx_files:
            fname = os.path.splitext(os.path.basename(fpath))[0].strip()
            if fname in name_to_dev:
                matched.append((fpath, name_to_dev[fname]))
            elif fname in id_to_dev:
                matched.append((fpath, id_to_dev[fname]))
            else:
                unmatched_files.append(os.path.basename(fpath))

        if not matched:
            msg = "未找到文件名与设备名称匹配的 Excel 文件。"
            if unmatched_files:
                msg += f"\n\n文件夹中的文件:\n" + "\n".join(unmatched_files[:15])
            messagebox.showwarning("无匹配", msg)
            return

        # 确认对话框
        msg_lines = [f"找到 {len(matched)} 个匹配，共 {sum(1 for _ in xlsx_files)} 个文件："]
        for fpath, dev in matched:
            msg_lines.append(f"  📄 {os.path.basename(fpath)} → {dev.get('name', '')} ({dev.get('deviceId', '')})")
        if unmatched_files:
            msg_lines.append(f"\n⚠️ {len(unmatched_files)} 个文件未匹配（将被跳过）")
            for fn in unmatched_files[:8]:
                msg_lines.append(f"   - {fn}")
        msg_lines.append("\n确认开始逐设备导入？")

        if not messagebox.askyesno("批量导入确认", "\n".join(msg_lines)):
            return

        self.set_statusbar(f"正在批量导入 {len(matched)} 个设备...")
        selected = self.show_column_select_dialog()
        if selected is None:
            return
        threading.Thread(target=self._do_batch_import_by_folder,
                         args=(matched, selected), daemon=True).start()

    def _do_batch_import_by_folder(self, matched, selected):
        """后台执行：逐设备查通道 → 读 Excel → 匹配 → 提交更新"""
        host = self.server_host.get().strip().rstrip('/')
        token = self.access_token
        token_headers = {"Accept": "*/*", "access-token": token}
        post_headers = {"Accept": "*/*", "access-token": token,
                        "Content-Type": "application/json"}

        total_devices = len(matched)
        total_success = 0
        total_fail = 0
        device_results = []  # [(dev_name, ok_count, fail_count), ...]

        for idx, (fpath, dev) in enumerate(matched, 1):
            dev_name = dev.get("name", "").strip() or dev.get("deviceId", "")
            device_id = dev.get("deviceId", "")
            self.root.after(0, lambda c=idx, t=total_devices, d=dev_name:
                self.set_statusbar(f"批量导入 ({c}/{t}): {d}"))

            # 1. 查询该设备的全部通道
            try:
                channels, total_ch = self._concurrent_channel_query(device_id)
                if not channels:
                    self.root.after(0, lambda d=dev_name:
                        messagebox.showwarning("跳过", f"设备 [{d}] 无通道数据"))
                    continue
            except Exception as e:
                self.root.after(0, lambda d=dev_name, e=e:
                    messagebox.showerror("查询失败", f"设备 [{d}] 通道查询失败:\n{e}"))
                total_fail += 1
                continue

            # 2. 合并全局通道数据（厂家/经纬度/型号等）
            try:
                def merge_one(dc):
                    dc_id = dc.get("id") or dc.get("gbId")
                    if not dc_id:
                        return dc
                    try:
                        one = requests.get(f"{host}/api/common/channel/one",
                                           headers=token_headers,
                                           params={"id": dc_id}, timeout=15)
                        if one.status_code == 200:
                            od = one.json()
                            if od.get("code") == 0:
                                gc = od.get("data")
                                if gc and isinstance(gc, dict):
                                    for fld in ("gbManufacturer", "gbLongitude", "gbLatitude",
                                                "gbName", "gbCivilCode",
                                                "gbModel", "gbOwner", "gbAddress", "gbPassword", "gbDeviceId"):
                                        if fld in gc and gc[fld] is not None:
                                            dc[fld] = gc[fld]
                    except Exception:
                        pass
                    return dc
                with ThreadPoolExecutor(max_workers=self.max_workers) as ex:
                    list(ex.map(merge_one, channels))
            except Exception:
                pass  # 合并失败不影响主流程

            # 3. 读取 Excel 文件
            try:
                wb = load_workbook(fpath)
                ws = wb.active
            except Exception as e:
                self.root.after(0, lambda d=dev_name, f=fpath, e=e:
                    messagebox.showerror("读取失败", f"设备 [{d}] 文件:\n{os.path.basename(f)}\n{e}"))
                total_fail += 1
                continue

            # 4. 解析 Excel → 按数据库ID索引
            excel_data = {}
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row or len(row) < 11:
                    continue
                db_id = row[10]
                if not db_id:
                    continue
                try:
                    db_id = int(db_id)
                except (ValueError, TypeError):
                    continue
                excel_data[db_id] = {
                    "name": str(row[3] or "").strip(),
                    "gbDeviceId": str(row[2] if len(row) > 2 else "" or "").strip(),
                    "gbName": str(row[4] if len(row) > 4 else "" or "").strip(),
                    "civilCode": str(row[6] or "").strip(),
                    "gbLongitude": str(row[7] or "").strip(),
                    "gbLatitude": str(row[8] or "").strip(),
                    "gbManufacturer": str(row[9] or "").strip(),
                    "gbModel": str(row[11] if len(row) > 11 else "" or "").strip(),
                    "gbOwner": str(row[12] if len(row) > 12 else "" or "").strip(),
                    "gbAddress": str(row[13] if len(row) > 13 else "" or "").strip(),
                    "gbPassword": str(row[14] if len(row) > 14 else "" or "").strip(),
                }

            if not excel_data:
                self.root.after(0, lambda d=dev_name:
                    messagebox.showwarning("无数据", f"设备 [{d}] 的 Excel 中未找到有效数据"))
                total_fail += 1
                continue

            # 5. 匹配通道并构建更新任务
            tasks = []
            for ch in channels:
                cid = ch.get("id")
                if cid in excel_data:
                    d = excel_data[cid]
                    n = d["name"]
                    gn = d.get("gbName", "")
                    gd = d.get("gbDeviceId", "")
                    c = d["civilCode"]
                    lo = d["gbLongitude"]
                    la = d["gbLatitude"]
                    mf = d["gbManufacturer"]
                    md = d.get("gbModel", "")
                    ow = d.get("gbOwner", "")
                    ad = d.get("gbAddress", "")
                    pw = d.get("gbPassword", "")
                    if (("name" in selected and n and n != ch.get("name", "")) or ("gbName" in selected and gn and gn != ch.get("gbName", "")) or ("gbDeviceId" in selected and gd and gd != ch.get("gbDeviceId", ch.get("deviceId", ""))) or ("civilCode" in selected and c and c != ch.get("civilCode", "")) or
                        ("gbLongitude" in selected and lo and str(lo) != str(ch.get("gbLongitude", 0))) or
                        ("gbLatitude" in selected and la and str(la) != str(ch.get("gbLatitude", 0))) or
                        ("gbManufacturer" in selected and mf != ch.get("gbManufacturer", "")) or
                        ("gbModel" in selected and md and md != ch.get("gbModel", "")) or
                        ("gbOwner" in selected and ow and ow != ch.get("gbOwner", "")) or
                        ("gbAddress" in selected and ad and ad != ch.get("gbAddress", "")) or
                        ("gbPassword" in selected and pw and pw != ch.get("gbPassword", ""))):
                        tasks.append((ch, n, gn, gd, c, lo, la, mf, md, ow, ad, pw))

            if not tasks:
                device_results.append((dev_name, 0, 0))
                continue

            # 6. 并发提交更新
            dev_ok = [0]
            dev_fail = [0]

            def do_one(task):
                ch, nn, gnn, gd, nc, lo, la, mf, md, ow, ad, pw = task
                upd = {}
                if "gbDeviceId" in selected and gd and gd != ch.get("gbDeviceId", ch.get("deviceId", "")):
                    upd["gbDeviceId"] = gd
                if "gbName" in selected and gnn and gnn != ch.get("gbName", ""):
                    upd["gbName"] = gnn
                elif "name" in selected and nn and nn != ch.get("name", ""):
                    upd["gbName"] = nn
                if "civilCode" in selected and nc and nc != ch.get("gbCivilCode", ch.get("civilCode", "")):
                    upd["gbCivilCode"] = nc
                if "gbLongitude" in selected and lo:
                    try:
                        val = float(lo)
                        if abs(val - float(ch.get("gbLongitude", 0) or 0)) > 0.000001:
                            upd["gbLongitude"] = val
                    except ValueError:
                        pass
                if "gbLatitude" in selected and la:
                    try:
                        val = float(la)
                        if abs(val - float(ch.get("gbLatitude", 0) or 0)) > 0.000001:
                            upd["gbLatitude"] = val
                    except ValueError:
                        pass
                if "gbManufacturer" in selected and mf and mf != ch.get("gbManufacturer", ""):
                    upd["gbManufacturer"] = mf
                if "gbModel" in selected and md and md != ch.get("gbModel", ""):
                    upd["gbModel"] = md
                if "gbOwner" in selected and ow and ow != ch.get("gbOwner", ""):
                    upd["gbOwner"] = ow
                if "gbAddress" in selected and ad and ad != ch.get("gbAddress", ""):
                    upd["gbAddress"] = ad
                if "gbPassword" in selected and pw and pw != ch.get("gbPassword", ""):
                    upd["gbPassword"] = pw
                if not upd:
                    return True
                try:
                    body = self.build_channel_body(ch, upd)
                    resp = requests.post(f"{host}/api/common/channel/update",
                                         headers=post_headers, json=body, timeout=15)
                    if resp.status_code == 200 and resp.json().get("code") == 0:
                        for k, v in upd.items():
                            ch[k] = v
                        self._sync_after_update(ch, upd)
                        return True
                except Exception:
                    pass
                return False

            with ThreadPoolExecutor(max_workers=self.max_workers) as executor:
                futures = {executor.submit(do_one, t): t for t in tasks}
                for future in as_completed(futures):
                    if future.result():
                        dev_ok[0] += 1
                    else:
                        dev_fail[0] += 1

            device_results.append((dev_name, dev_ok[0], dev_fail[0]))
            total_success += dev_ok[0]
            total_fail += dev_fail[0]
            self.root.after(0, lambda d=dev_name, ok=dev_ok[0], fl=dev_fail[0]:
                self.set_statusbar(
                    f"已导入 [{d}]: 成功 {ok}, 失败 {fl}"))

        # 7. 汇总结果
        result_lines = [f"批量导入完成（共 {total_devices} 个设备）",
                        f"总成功: {total_success}  总失败: {total_fail}\n"]
        for dn, ok, fl in device_results:
            result_lines.append(f"  {dn}: ✅ {ok} / ❌ {fl}")
        self.root.after(0, lambda: messagebox.showinfo(
            "批量导入结果", "\n".join(result_lines)))
        self.root.after(0, lambda: self.set_statusbar(
            f"批量导入完成: 成功 {total_success}, 失败 {total_fail}"))

    # ---------- 导入模板下载 ----------
    def download_import_template(self):
        """下载导入模板，标注必填字段和可修改字段"""
        if not HAS_OPENPYXL:
            messagebox.showerror("缺少库", "请安装 openpyxl: pip install openpyxl")
            return

        file = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            title="保存导入模板",
            initialfile="WVP导入模板.xlsx")
        if not file:
            return

        try:
            wb = Workbook()

            # ---- Sheet 1: 导入模板 ----
            ws = wb.active
            ws.title = "导入模板"

            # 颜色定义
            REQUIRED_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")   # 粉红=必填
            EDITABLE_FILL = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")   # 绿色=可修改
            INFO_FILL     = PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid")   # 蓝色=参考
            WHITE_FONT    = Font(color="9C0006", bold=True)
            GREEN_FONT    = Font(color="006100", bold=True)
            BLUE_FONT     = Font(color="1F4E79", bold=True)
            CENTER        = Alignment(horizontal="center", vertical="center", wrap_text=True)

            # 表头定义: (列名, 宽度, fill, font, 备注)
            columns = [
                ("设备名称",   18, INFO_FILL,     BLUE_FONT,  "ⓘ 参考信息，不用于匹配"),
                ("设备ID",     24, INFO_FILL,     BLUE_FONT,  "ⓘ 参考信息"),
                ("国标编码",   10, EDITABLE_FILL, GREEN_FONT, "✎ 可修改"),
                ("通道名称",   25, EDITABLE_FILL, GREEN_FONT, "✎ 可修改"),
                ("治理后名称", 20, EDITABLE_FILL, GREEN_FONT, "✎ 可修改"),
                ("通道类型",   10, INFO_FILL,     BLUE_FONT,  "ⓘ 参考信息"),
                ("区域编码",   15, EDITABLE_FILL, GREEN_FONT, "✎ 可修改"),
                ("经度",       12, EDITABLE_FILL, GREEN_FONT, "✎ 可修改"),
                ("纬度",       12, EDITABLE_FILL, GREEN_FONT, "✎ 可修改"),
                ("厂家",       18, EDITABLE_FILL, GREEN_FONT, "✎ 可修改"),
                ("数据库ID",   14, REQUIRED_FILL, WHITE_FONT, "★ 必填——用于匹配通道的唯一标识"),
                ("设备型号",   12, EDITABLE_FILL, GREEN_FONT, "✎ 可修改"),
                ("设备归属",   14, EDITABLE_FILL, GREEN_FONT, "✎ 可修改"),
                ("地址",       20, EDITABLE_FILL, GREEN_FONT, "✎ 可修改"),
                ("密码",       12, EDITABLE_FILL, GREEN_FONT, "✎ 可修改"),
            ]

            # 写入表头（第1行）
            for c_idx, (name, width, fill, font, note) in enumerate(columns, 1):
                cell = ws.cell(row=1, column=c_idx, value=name)
                cell.fill = fill
                cell.font = font
                cell.alignment = CENTER
                ws.column_dimensions[cell.column_letter].width = width

            # 写入备注行（第2行）
            for c_idx, (name, width, fill, font, note) in enumerate(columns, 1):
                cell = ws.cell(row=2, column=c_idx, value=note)
                cell.font = Font(color="666666", italic=True, size=8)
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            # 冻结表头
            ws.freeze_panes = "A3"

            # ---- Sheet 2: 使用说明 ----
            ws2 = wb.create_sheet("使用说明")
            ws2.column_dimensions['A'].width = 80

            usage = [
                ("WVP 通道导入模板 — 使用说明", True),
                ("", False),
                ("▌ 颜色图例", True),
                ("", False),
                ("  粉红色表头（★）= 必填字段：数据库ID", False),
                ("      用于匹配通道的唯一标识，不可为空，必须与导出时一致。", False),
                ("", False),
                ("  绿色表头（✎）= 可修改字段：", False),
                ("      通道名称、治理后名称、区域编码、经度、纬度、厂家、设备型号、设备归属、地址、密码、国标编码", False),
                ("      只修改需要变更的单元格，留空的单元格不会被覆盖。", False),
                ("", False),
                ("  蓝色表头（ⓘ）= 参考信息字段：", False),
                ("      设备名称、设备ID、通道类型", False),
                ("      仅供参考，修改这些列不会影响导入结果。", False),
                ("", False),
                ("▌ 使用步骤", True),
                ("", False),
                ("  1. 在工具中双击设备 → 点击「导出Excel」", False),
                ("       → 得到带实际数据的完整 Excel", False),
                ("  2. 在此 Excel 中修改需要变更的单元格", False),
                ("      保留「数据库ID」列不变，这是匹配依据", False),
                ("  3. 在工具中点击「导入通道Excel」或「一键导入文件夹」", False),
                ("       → 选择修改后的 Excel → 确认提交", False),
                ("", False),
                ("  或直接从零开始：", False),
                ("  在此模板 Sheet 中按格式填入数据即可。", False),
                ("", False),
                ("▌ 一键导入文件夹（按设备名匹配）", True),
                ("", False),
                ("  将每个设备的导出 Excel 以其设备名命名", False),
                ("  例：摄像头01.xlsx、摄像头02.xlsx", False),
                ("  点击「一键导入文件夹」选中存放这些文件的文件夹", False),
                ("  工具会自动按文件名匹配设备名并逐设备导入。", False),
                ("", False),
                ("▌ 注意事项", True),
                ("", False),
                ("  • 经度/纬度必须是数字（如 120.5），留空则不修改", False),
                ("  • 数据库ID列不可为空，每行必须有值", False),
                ("  • 如果数据库ID不在通道列表中，该行会被跳过", False),
                ("  • 建议先导出 → 修改 → 导入，确保ID一致", False),
            ]

            for i, (text, is_title) in enumerate(usage, 1):
                cell = ws2.cell(row=i, column=1, value=text)
                if is_title:
                    cell.font = Font(bold=True, size=12, color="1F4E79")
                else:
                    cell.font = Font(size=10)

            wb.save(file)
            self.set_statusbar(f"模板已保存: {os.path.basename(file)}")
            messagebox.showinfo("成功", f"导入模板已保存到:\n{file}\n\n包含两个 Sheet:\n  • 导入模板 — 带颜色标注的字段\n  • 使用说明 — 操作指南")
        except Exception as e:
            messagebox.showerror("失败", str(e))

    # ---------- 导出Excel ----------
    def export_excel(self):
        if not self.all_channels:
            messagebox.showwarning("提示", "通道列表为空")
            return
        if not HAS_OPENPYXL:
            messagebox.showerror("缺少库", "请安装 openpyxl: pip install openpyxl")
            return
        default_name = f"{self.selected_device_name or '通道列表'}.xlsx"
        file = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                             filetypes=[("Excel", "*.xlsx")],
                                             title="导出通道列表",
                                             initialfile=default_name)
        if not file:
            return
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "通道列表"
            headers = ["序号", "设备ID", "国标编码", "名称", "治理后名称",
                       "通道类型", "区域编码", "经度", "纬度", "厂家", "数据库ID",
                       "设备型号", "设备归属", "地址", "密码", "状态"]
            for c, h in enumerate(headers, 1):
                cell = ws.cell(row=1, column=c, value=h)
                cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
                cell.font = Font(color="FFFFFF", bold=True)
                cell.alignment = Alignment(horizontal="center")
            for i, ch in enumerate(self.all_channels, 1):
                is_online = str(ch.get("status", "")).strip().upper() == "ON"
                row = [i, ch.get("deviceId", ""), ch.get("gbDeviceId", ""), ch.get("name", ""), ch.get("gbName", ""),
                       "子目录" if ch.get("channelType") else "设备通道",
                       ch.get("civilCode", ""), ch.get("gbLongitude", 0), ch.get("gbLatitude", 0), ch.get("gbManufacturer", ""), ch.get("id", ""),
                       ch.get("gbModel", ""), ch.get("gbOwner", ""),
                       ch.get("gbAddress", ""), ch.get("gbPassword", ""),
                       "在线" if is_online else "离线"]
                for j, v in enumerate(row, 1):
                    ws.cell(row=i+1, column=j, value=v)
                apply_excel_row_status(ws, i + 1, len(row), is_online)
            for i, w in enumerate([6, 22, 10, 25, 20, 10, 15, 10, 10, 15, 10, 10, 12, 18, 10, 8], 1):
                ws.column_dimensions[ws.cell(1, i).column_letter].width = w
            wb.save(file)
            self.set_statusbar(f"导出成功: {os.path.basename(file)}")
            messagebox.showinfo("成功", f"已导出到:\n{file}")
        except Exception as e:
            messagebox.showerror("失败", str(e))

    # ---------- 导入Excel（带进度条）----------
    def import_excel(self):
        if not self.access_token:
            messagebox.showwarning("警告", "请先登录")
            return
        if not HAS_OPENPYXL:
            messagebox.showerror("缺少库", "请安装 openpyxl: pip install openpyxl")
            return
        if not self.all_channels:
            messagebox.showwarning("提示", "请先查询通道再导入")
            return
        file = filedialog.askopenfilename(title="选择修改后的Excel", filetypes=[("Excel", "*.xlsx")])
        if not file:
            return
        try:
            wb = load_workbook(file)
            ws = wb.active
        except Exception as e:
            messagebox.showerror("读取失败", str(e))
            return
        excel = {}
        for row in ws.iter_rows(min_row=2, values_only=True):
            if len(row) < 11:
                continue
            did = row[10]
            if not did:
                continue
            try:
                did = int(did)
            except:
                continue
            excel[did] = {"name": str(row[3] or "").strip(), "gbDeviceId": str(row[2] if len(row) > 2 else "" or "").strip(), "gbName": str(row[4] if len(row) > 4 else "" or "").strip(), "civilCode": str(row[6] or "").strip(), "gbLongitude": str(row[7] or "").strip(), "gbLatitude": str(row[8] or "").strip(), "gbManufacturer": str(row[9] or "").strip(),
                       "gbModel": str(row[11] if len(row) > 11 else "" or "").strip(),
                       "gbOwner": str(row[12] if len(row) > 12 else "" or "").strip(),
                       "gbAddress": str(row[13] if len(row) > 13 else "" or "").strip(),
                       "gbPassword": str(row[14] if len(row) > 14 else "" or "").strip()}
        if not excel:
            messagebox.showwarning("无数据", "Excel无有效数据")
            return
        # 列选择对话框
        selected = self.show_column_select_dialog()
        if selected is None:
            return
        tasks = []
        for ch in self.all_channels:
            if ch["id"] in excel:
                n = excel[ch["id"]]["name"]
                gn = excel[ch["id"]].get("gbName", "")
                gd = excel[ch["id"]].get("gbDeviceId", "")
                c = excel[ch["id"]]["civilCode"]
                lo = excel[ch["id"]]["gbLongitude"]
                la = excel[ch["id"]]["gbLatitude"]
                mf = excel[ch["id"]]["gbManufacturer"]
                md = excel[ch["id"]].get("gbModel", "")
                ow = excel[ch["id"]].get("gbOwner", "")
                ad = excel[ch["id"]].get("gbAddress", "")
                pw = excel[ch["id"]].get("gbPassword", "")
                if (("name" in selected and n and n != ch.get("name", "")) or ("gbName" in selected and gn and gn != ch.get("gbName", "")) or ("gbDeviceId" in selected and gd and gd != ch.get("gbDeviceId", ch.get("deviceId", ""))) or ("civilCode" in selected and c and c != ch.get("civilCode", "")) or
                    ("gbLongitude" in selected and lo and str(lo) != str(ch.get("gbLongitude", 0))) or
                    ("gbLatitude" in selected and la and str(la) != str(ch.get("gbLatitude", 0))) or
                    ("gbManufacturer" in selected and mf != ch.get("gbManufacturer", "")) or
                    ("gbModel" in selected and md and md != ch.get("gbModel", "")) or
                    ("gbOwner" in selected and ow and ow != ch.get("gbOwner", "")) or
                    ("gbAddress" in selected and ad and ad != ch.get("gbAddress", "")) or
                    ("gbPassword" in selected and pw and pw != ch.get("gbPassword", ""))):
                    tasks.append((ch, n, gn, gd, c, lo, la, mf, md, ow, ad, pw))
        if not tasks:
            messagebox.showinfo("提示", "没有需要修改的数据")
            return
        if not messagebox.askyesno("确认", f"检测到 {len(tasks)} 条修改，是否继续?"):
            return
        self.progress = ProgressDialog(self.root, "正在导入修改", len(tasks))
        self.import_btn.configure(state=tk.DISABLED)
        threading.Thread(target=self.batch_excel_update, args=(tasks, selected), daemon=True).start()

    def batch_excel_update(self, tasks, selected):
        host = self.server_host.get().strip().rstrip('/')
        headers = {"Accept": "*/*", "access-token": self.access_token, "Content-Type": "application/json"}
        total = len(tasks)
        success = [0]
        fail = [0]
        done_count = [0]

        def do_one(task):
            ch, nn, gnn, gd, nc, lo, la, mf, md, ow, ad, pw = task
            upd = {}
            if "gbDeviceId" in selected and gd and gd != ch.get("gbDeviceId", ch.get("deviceId", "")):
                upd["gbDeviceId"] = gd
            if "gbName" in selected and gnn and gnn != ch.get("gbName", ""):
                upd["gbName"] = gnn
            elif "name" in selected and nn and nn != ch.get("name", ""):
                upd["gbName"] = nn
            if "civilCode" in selected and nc and nc != ch.get("gbCivilCode", ch.get("civilCode", "")):
                upd["gbCivilCode"] = nc
            if "gbLongitude" in selected and lo and str(lo) != str(ch.get("gbLongitude", 0)):
                try:
                    val = float(lo)
                    upd["gbLongitude"] = val
                except ValueError:
                    pass
            if "gbLatitude" in selected and la and str(la) != str(ch.get("gbLatitude", 0)):
                try:
                    val = float(la)
                    upd["gbLatitude"] = val
                except ValueError:
                    pass
            if "gbManufacturer" in selected and mf != ch.get("gbManufacturer", ""):
                upd["gbManufacturer"] = mf
            if "gbModel" in selected and md and md != ch.get("gbModel", ""):
                upd["gbModel"] = md
            if "gbOwner" in selected and ow and ow != ch.get("gbOwner", ""):
                upd["gbOwner"] = ow
            if "gbAddress" in selected and ad and ad != ch.get("gbAddress", ""):
                upd["gbAddress"] = ad
            if "gbPassword" in selected and pw and pw != ch.get("gbPassword", ""):
                upd["gbPassword"] = pw
            if not upd:
                return True
            try:
                body = self.build_channel_body(ch, upd)
                resp = requests.post(f"{host}/api/common/channel/update", headers=headers, json=body, timeout=15)
                if resp.status_code == 200 and resp.json().get("code") == 0:
                    return True
            except:
                pass
            return False

        with ThreadPoolExecutor(max_workers=self.max_workers) as executor:
            fut_map = {executor.submit(do_one, t): t for t in tasks}
            for fut in as_completed(fut_map):
                if self.progress and self.progress.is_cancelled():
                    break
                if fut.result():
                    success[0] += 1
                else:
                    fail[0] += 1
                done_count[0] += 1
                self.root.after(0, lambda c=done_count[0], t=total: self.progress.update(c, t, f"正在处理 {c}/{t}"))
        self.root.after(0, self.progress.close)
        self.root.after(0, lambda: self._batch_finished(success[0], fail[0]))
        self.root.after(0, lambda: self.import_btn.configure(state=tk.NORMAL))

    # ---------- 退出 ----------
    def logout(self):
        if messagebox.askyesno("退出", "确定要退出登录吗？"):
            self.root.destroy()

    def on_close(self):
        self.cancel_edit()
        self.root.destroy()
