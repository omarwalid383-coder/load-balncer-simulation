from __future__ import annotations 

import queue # مكتبه ل انشاء الطابور 
import sys # عشان تعرف تتعامل مع الملفات البرمجيه والبحث
import threading # عشان اشغل المحاكاه ف الخلفيه
import traceback # تاخد الحاجات ال هيا غلط وتعرضها 
from pathlib import Path # ل التعامل مع المسارات بشكل صحيح عبر الانظمه 

# تحديد المجلد الرئيسي للمشروع وإضافته لمسار النظام حتى نتمكن من استيراد ملف المحاكاة الأساسي
ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))
# tkinter استيراد عناصر الواجهة الرسومية الأساسية والمتغيرات التفاعلية من مكتبةالمدمجة في بايثون
from tkinter import (
    BOTH,
    END,
    LEFT,
    RIGHT,
    TOP,
    X,
    Y,
    BooleanVar,
    DoubleVar,
    IntVar,
    StringVar,
    Tk,
    filedialog,
    messagebox,
)
from tkinter import ttk # استرداد العناصر بعد التحديث 

from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk # شويه ادوات عشان نظبط الرسومات 
from matplotlib.figure import Figure # عشان نعمل رسم بياني 
from openpyxl import Workbook # عشان النتيجه بتاعت التجربه تطلع ف ملف اكسيل
import plotly.graph_objects as go # عشان اطلع تقرير كامل في ملف html 
from plotly.subplots import make_subplots # عشان نعرف نعمل رسم بياني 
import plotly.io as pio #دي بنستخدمها عشان احول الرسمه وتقدر تطلع في ملف ال html 
# عشان اخد ملف المحاكاه والدوال بتاعت المقارنه والرسم من ملف ف الجهاز عندي
from cloud_load_balancer_sim import (
    LoadBalancerSimulator,
    build_comparison,
    build_3d_visualization,
    export_3d_visualization,
)

# ل انشاء اسم جديد كل مره تجرب بيها ب الوقت والتاريخ 
def _safe_path(path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    if not path.exists():
        return path
    try:# عشان نفتح الملف بحيث لو كان مقفول من النظام 
        with path.open("a", encoding="utf-8"):
            pass
        return path
    except PermissionError: # اضافه وقت جديد ل اسم الملف الجديد 
        from datetime import datetime

        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        return path.with_name(f"{path.stem}_{stamp}{path.suffix}")

# عشان نبعت كل السجلات والملفات والمقارانات الخ الخ الي ملف الاكسيل 
def export_xlsx(single_sim, balanced_sim, comparison: dict, out_dir: Path) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    path = _safe_path(out_dir / "simulation_results.xlsx")
    wb = Workbook()
    wb.remove(wb.active)     # حذف الورقه الافتراضيه الفاضي
# عشان نعمل ورقه فيها كل التفاصيل الخاصه ب كل طلب ب الترتيب 
    def add_requests_sheet(name: str, records):
        ws = wb.create_sheet(title=name[:31]) # الحد الاقصي ل اسم الورقه يكون 31 حرف 
        headers = [
            "request_id",
            "arrival_time",
            "server_id",
            "queue_wait_delay",
            "service_time",
            "completion_time",
            "total_turnaround_time",
        ]
        ws.append(headers)
        for r in sorted(records, key=lambda x: x.request_id):
            ws.append(
                [
                    r.request_id,
                    r.arrival_time,
                    r.server_id,
                    r.queue_wait_delay,
                    r.service_time,
                    r.completion_time,
                    r.total_turnaround_time,
                ]
            )
# اضافه سجلات الطلبات للسيرفر الواحد والموزع 
    add_requests_sheet("single_requests", single_sim.completed)
    add_requests_sheet("balanced_requests", balanced_sim.completed)

    # اعمل ورقه مقارنه سريعه بين النظامين
    ws_cmp = wb.create_sheet("comparison")
    ws_cmp.append(["metric", "single_server", "load_balanced", "delta_load_balanced_minus_single"])
    for row in comparison.get("comparison", []):
        ws_cmp.append(
            [
                row.get("metric"),
                row.get("single_server"),
                row.get("load_balanced"),
                row.get("delta_load_balanced_minus_single"),
            ]
        )
# عشان نلخص الاداء الكلي ونضيف اعدادت التشغيل لكل نظام 
    def add_summary_sheet(name: str, summary: dict):
        ws = wb.create_sheet(title=name[:31])
        ws.append(["field", "value"])
        for k, v in summary.items():
            if k in {"per_server", "system_classification", "configuration"}:
                continue
            ws.append([k, v])
        cfg = summary.get("configuration", {})
        ws.append(["", ""])
        ws.append(["configuration", ""])
        for k, v in cfg.items():
            ws.append([k, v])

    add_summary_sheet("single_summary", comparison.get("single_server", {}))
    add_summary_sheet("balanced_summary", comparison.get("load_balanced", {}))
# (عدد الطلبات، التأخير، نسبة الاستغلال، أقصى طول للطابور) عرض تفصيلي ل اداء كل سيرفر لوحدوا 
    def add_per_server_sheet(name: str, summary: dict):
        ws = wb.create_sheet(title=name[:31])
        ws.append(["server_id", "active", "processed", "avg_wait_sec", "avg_delay_sec", "utilization", "max_queue_length"])
        per_server = summary.get("per_server", {})
        for sid in sorted(per_server.keys(), key=lambda x: int(x)):
            info = per_server[sid]
            ws.append([
                sid,
                info.get("active"),
                info.get("processed"),
                info.get("avg_wait_sec"),
                info.get("avg_delay_sec"),
                info.get("utilization"),
                info.get("max_queue_length"),
            ])

    add_per_server_sheet("single_servers", comparison.get("single_server", {}))
    add_per_server_sheet("balanced_servers", comparison.get("load_balanced", {}))

    wb.save(path)
    return path

#   داله المسؤوله عن عمل ملف تفاعلي يعرض نتائج مقارنة المحاكاة مع رسومات بيانيه
def export_html_report(single_sim, balanced_sim, comparison: dict, out_dir: Path) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    path = _safe_path(out_dir / "simulation_report.html")

    single = comparison.get("single_server", {})
    balanced = comparison.get("load_balanced", {})
    rows = comparison.get("comparison", [])

    # رسم بياني بالأعمدة للمقارنة بين السيرفر الواحد وموزع الأحمال
    labels = ["Avg Delay (s)", "Max Delay (s)", "Avg Wait (s)", "Throughput (req/s)"]
    s_vals = [single.get("avg_delay_sec", 0), single.get("max_delay_sec", 0), single.get("avg_wait_sec", 0), single.get("throughput_rps", 0)]
    b_vals = [balanced.get("avg_delay_sec", 0), balanced.get("max_delay_sec", 0), balanced.get("avg_wait_sec", 0), balanced.get("throughput_rps", 0)]
    fig_cmp = go.Figure()
    fig_cmp.add_trace(go.Bar(name="Single Server", x=labels, y=s_vals, marker_color="#d62728"))
    fig_cmp.add_trace(go.Bar(name="Load Balanced", x=labels, y=b_vals, marker_color="#2ca02c"))
    fig_cmp.update_layout(title="Single vs Load Balanced Comparison", barmode="group", height=420)

    # رسم بياني مزدوج المحاور يوضح متوسط التأخير ونسبة الاستغلال لكل سيرفر 
    per_server = balanced.get("per_server", {})
    sids = sorted(per_server.keys(), key=lambda k: int(k))
    avg_delays = [per_server[s].get("avg_delay_sec", 0) for s in sids]
    utils = [float(per_server[s].get("utilization", 0)) * 100 for s in sids]
    processed = [per_server[s].get("processed", 0) for s in sids]
    fig_srv = make_subplots(specs=[[{"secondary_y": True}]])
    fig_srv.add_trace(go.Bar(x=[str(s) for s in sids], y=avg_delays, name="Avg Delay (s)", marker_color="#4C72B0"), secondary_y=False)
    fig_srv.add_trace(go.Scatter(x=[str(s) for s in sids], y=utils, name="Utilization (%)", mode="lines+markers", marker_color="#DD8452"), secondary_y=True)
    fig_srv.update_layout(title="Per-Server Metrics (Balanced)", height=420)
    fig_srv.update_yaxes(title_text="Avg Delay (s)", secondary_y=False)
    fig_srv.update_yaxes(title_text="Utilization (%)", secondary_y=True)

    # رسم بياني لتتبع زمن الانتظار والزمن الكلي للطلبات مع مرور وقت الوصول
    completed = [r for r in balanced_sim.completed if r.completion_time > 0]
    fig_time = go.Figure()
    if completed:
        fig_time.add_trace(go.Scatter(x=[r.arrival_time for r in completed], y=[r.total_turnaround_time for r in completed], mode="markers", name="Turnaround", marker=dict(size=6, opacity=0.5)))
        fig_time.add_trace(go.Scatter(x=[r.arrival_time for r in completed], y=[r.queue_wait_delay for r in completed], mode="markers", name="Queue Wait", marker=dict(size=6, opacity=0.4)))
    fig_time.update_layout(title="Balanced Request Delay Over Time", xaxis_title="Arrival Time (s)", yaxis_title="Seconds", height=420)

    #  استدعاء الرسم الثلاثي ل الشبكات والطلبات 
    fig_3d = build_3d_visualization(single, balanced, balanced_sim.completed)

    def fig_to_div(fig, include_js=False):
        return pio.to_html(fig, full_html=False, include_plotlyjs=include_js, config={"responsive": True})

    # بناء جدول المقارنه بال html 
    table_rows = ""
    for r in rows:
        table_rows += (
            "<tr>"
            f"<td>{r.get('metric')}</td>"
            f"<td>{r.get('single_server')}</td>"
            f"<td>{r.get('load_balanced')}</td>"
            f"<td>{r.get('delta_load_balanced_minus_single')}</td>"
            "</tr>"
        )
# تجميع كود صفحة الويب الكامل وحفظه في الملف
    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Cloud Load Balancer Simulation Report</title>
  <style>
    body {{ font-family: Arial, sans-serif; margin: 24px; background: #f7f7fb; color: #222; }}
    h1, h2 {{ margin-bottom: 8px; }}
    .card {{ background: white; border-radius: 10px; padding: 16px; margin-bottom: 20px; box-shadow: 0 1px 4px rgba(0,0,0,0.08); }}
    table {{ border-collapse: collapse; width: 100%; font-size: 14px; }}
    th, td {{ border: 1px solid #ddd; padding: 8px; text-align: left; }}
    th {{ background: #f0f2f6; }}
    .grid {{ display: grid; grid-template-columns: 1fr 1fr; gap: 12px; }}
    .metric {{ font-size: 14px; margin: 4px 0; }}
    @media (max-width: 900px) {{ .grid {{ grid-template-columns: 1fr; }} }}
  </style>
</head>
<body>
  <h1>Cloud Server Load Balancer - Simulation Report</h1>

  <div class="card grid">
    <div>
      <h2>Single Server</h2>
      <div class="metric"><b>Avg delay:</b> {single.get('avg_delay_sec', 0)}</div>
      <div class="metric"><b>Max delay:</b> {single.get('max_delay_sec', 0)}</div>
      <div class="metric"><b>Throughput:</b> {single.get('throughput_rps', 0)}</div>
      <div class="metric"><b>Utilization rho:</b> {single.get('utilization_rho', 0)}</div>
    </div>
    <div>
      <h2>Load Balanced</h2>
      <div class="metric"><b>Avg delay:</b> {balanced.get('avg_delay_sec', 0)}</div>
      <div class="metric"><b>Max delay:</b> {balanced.get('max_delay_sec', 0)}</div>
      <div class="metric"><b>Throughput:</b> {balanced.get('throughput_rps', 0)}</div>
      <div class="metric"><b>Utilization rho:</b> {balanced.get('utilization_rho', 0)}</div>
    </div>
  </div>

  <div class="card">
    <h2>Comparison Table</h2>
    <table>
      <thead><tr><th>Metric</th><th>Single Server</th><th>Load Balanced</th><th>Delta (Balanced - Single)</th></tr></thead>
      <tbody>{table_rows}</tbody>
    </table>
  </div>

  <div class="card">{fig_to_div(fig_cmp, include_js=True)}</div>
  <div class="card">{fig_to_div(fig_srv)}</div>
  <div class="card">{fig_to_div(fig_time)}</div>
  <div class="card">{fig_to_div(fig_3d)}</div>
</body>
</html>
"""
    path.write_text(html, encoding="utf-8")
    return path

# الحزء الرئيسي ل بناء واحهة التطبيق واداره التفاعل بين المستخدم والمحاكاه
class LoadBalancerApp:
    def __init__(self, root: Tk):
        self.root = root
        self.root.title("Cloud Server Load Balancer - Simulation App")
        self.root.geometry("1400x860")#الحجم الافتراضي ل الناقذه
        self.root.minsize(1100, 700)#اقل حجم مسموح ل تصغير النافذه

        self.status_var = StringVar(value="Ready. Adjust parameters and press Start.")
        self.output_dir_var = StringVar(value=str(Path(".").resolve()))
        self._job_queue: queue.Queue = queue.Queue()#طابور لاستقبال النتائج 
        self._running = False #لمنع تشغيل اكتر من محاكاه في نفس الوقت

        self._build_vars()# تهيئة المتغيرات المرتبطة بحقول الإدخال
        self._build_ui()# بناء عناصر الواجهة الرسومية
        self.root.after(150, self._poll_queue)# فحص الطابور كل 150 مللي ثانية
    #تعريف متغيرات Tkinter بالقيم الافتراضية للمحاكاة
    def _build_vars(self):
        self.daily_requests_var = IntVar(value=1_500_000)
        self.peak_factor_var = DoubleVar(value=4.0)
        self.service_time_var = DoubleVar(value=0.15)
        self.single_servers_var = IntVar(value=1)
        self.balanced_servers_var = IntVar(value=12)
        self.algorithm_var = StringVar(value="least_connections")
        self.seed_var = IntVar(value=42)
        self.num_requests_var = IntVar(value=400)
        self.failover_enabled_var = BooleanVar(value=True)
        self.failover_server_var = IntVar(value=2)
    #تقسيم الشاشة إلى لوحة تحكم يسارية ومنطقة تبويبات للرسومات يمينية
    def _build_ui(self):
        outer = ttk.Frame(self.root, padding=8)
        outer.pack(fill=BOTH, expand=True)

        # اللوحة اليسرى: مدخلات الإعدادات والأزرار والملخص النصي
        controls = ttk.LabelFrame(outer, text="Simulation Parameters", padding=10)
        controls.pack(side=LEFT, fill=Y, padx=(0, 8))

        self._add_entry(controls, "Daily requests", self.daily_requests_var)
        self._add_entry(controls, "Peak factor", self.peak_factor_var)
        self._add_entry(controls, "Service time (sec/req)", self.service_time_var)
        self._add_entry(controls, "Single-server count", self.single_servers_var)
        self._add_entry(controls, "Balanced server count", self.balanced_servers_var)
        self._add_combo(controls, "Algorithm", self.algorithm_var, ["round_robin", "least_connections"])
        self._add_entry(controls, "Seed", self.seed_var)
        self._add_entry(controls, "Simulated requests", self.num_requests_var)
        # خيار تفعيل تعطل أحد السيرفرات (Failover) وتحديد رقمه
        fail_row = ttk.Frame(controls)
        fail_row.pack(fill=X, pady=4)
        ttk.Checkbutton(fail_row, text="Failover server offline", variable=self.failover_enabled_var).pack(side=LEFT)
        ttk.Entry(fail_row, textvariable=self.failover_server_var, width=8).pack(side=RIGHT)
        # اختيار مجلد حفظ الملفات المُصدّرة
        out_row = ttk.Frame(controls)
        out_row.pack(fill=X, pady=(10, 2))
        ttk.Label(out_row, text="Output directory").pack(anchor="w")
        out_entry = ttk.Entry(out_row, textvariable=self.output_dir_var, width=34)
        out_entry.pack(side=LEFT, fill=X, expand=True)
        ttk.Button(out_row, text="Browse", command=self._browse_output).pack(side=RIGHT, padx=(4, 0))
        # أزرار التشغيل والمسح
        btn_row = ttk.Frame(controls)
        btn_row.pack(fill=X, pady=(12, 4))
        self.start_btn = ttk.Button(btn_row, text="Start Simulation", command=self._on_start)
        self.start_btn.pack(side=LEFT, fill=X, expand=True)
        ttk.Button(btn_row, text="Clear", command=self._clear_plots).pack(side=RIGHT, padx=(4, 0))
        # منطقة عرض حالة التشغيل والملخص الرقمي
        ttk.Separator(controls).pack(fill=X, pady=8)
        ttk.Label(controls, text="Status", font=("Segoe UI", 9, "bold")).pack(anchor="w")
        self.status_label = ttk.Label(controls, textvariable=self.status_var, wraplength=280, justify="left")
        self.status_label.pack(anchor="w", fill=X, pady=(2, 8))

        self.summary_text = ttk.Label(controls, text="No results yet.", justify="left", wraplength=280)
        self.summary_text.pack(anchor="w", fill=X)

        # اللوحة اليمنى: تبويبات الرسومات البيانية
        right = ttk.Frame(outer)
        right.pack(side=RIGHT, fill=BOTH, expand=True)

        self.notebook = ttk.Notebook(right)
        self.notebook.pack(fill=BOTH, expand=True)
        # التبويب الأول: الرسم ثلاثي الأبعاد (3D Topology)
        self.fig_3d = Figure(figsize=(8, 6), dpi=100)
        self.ax_3d = self.fig_3d.add_subplot(111, projection="3d")
        self.canvas_3d = self._add_plot_tab("3D Topology", self.fig_3d)

        self.fig_charts = Figure(figsize=(10, 7), dpi=100)
        self.canvas_charts = self._add_plot_tab("Charts", self.fig_charts)

        self._draw_empty()# رسم إطارات فارغة مبدئية
    #دالة مساعدة لإنشاء صف يحتوي على عنوان وحقل إدخال نصي/رقمي
    def _add_entry(self, parent, label, var):
        row = ttk.Frame(parent)
        row.pack(fill=X, pady=3)
        ttk.Label(row, text=label).pack(side=LEFT)
        ttk.Entry(row, textvariable=var, width=14).pack(side=RIGHT)
    #دالة مساعدة لإنشاء صف يحتوي على قائمة منسدلة للاختيار
    def _add_combo(self, parent, label, var, values):
        row = ttk.Frame(parent)
        row.pack(fill=X, pady=3)
        ttk.Label(row, text=label).pack(side=LEFT)
        cb = ttk.Combobox(row, textvariable=var, values=values, state="readonly", width=17)
        cb.pack(side=RIGHT)
    #إضافة تبويب جديد داخل الـ Notebook وربط لوحة Matplotlib وشريط أدواتها به
    def _add_plot_tab(self, title, fig):
        frame = ttk.Frame(self.notebook)
        self.notebook.add(frame, text=title)
        canvas = FigureCanvasTkAgg(fig, master=frame)
        canvas.draw()
        toolbar = NavigationToolbar2Tk(canvas, frame, pack_toolbar=False)
        toolbar.update()
        toolbar.pack(side=TOP, fill=X)
        canvas.get_tk_widget().pack(side=TOP, fill=BOTH, expand=True)
        return canvas
    #فتح نافذة لاختيار مجلد حفظ التقارير.
    def _browse_output(self):
        path = filedialog.askdirectory(initialdir=self.output_dir_var.get() or ".")
        if path:
            self.output_dir_var.set(path)
    #تحديث نص الحالة في الواجهة فوراً
    def _set_status(self, msg: str):
        self.status_var.set(msg)
        self.root.update_idletasks()
    #مسح الرسومات الحالية وإعادة الواجهة لحالتها الأولية
    def _clear_plots(self):
        self._draw_empty()
        self.summary_text.config(text="No results yet.")
        self._set_status("Plots cleared.")
    #جهيز محاور فارغة للرسم ثلاثي الأبعاد والرسومات الأربعة قبل بدء المحاكاة
    def _draw_empty(self):
        self.fig_3d.clf()
        self.ax_3d = self.fig_3d.add_subplot(111, projection="3d")
        self.ax_3d.set_title("3D Topology (run simulation to populate)")
        self.ax_3d.set_xlabel("X")
        self.ax_3d.set_ylabel("Y")
        self.ax_3d.set_zlabel("Delay (s)")
        self.canvas_3d.draw_idle()

        self.fig_charts.clf()
        axs = self.fig_charts.subplots(2, 2)
        for ax in axs.flat:
            ax.set_title("Waiting for simulation")
            ax.grid(True, alpha=0.3)
        self.fig_charts.tight_layout()
        self.canvas_charts.draw_idle()
    #التحقق من منطقية القيم المدخلة من المستخدم قبل تشغيل المحاكاة
    def _validate(self):
        dr = self.daily_requests_var.get()
        pf = self.peak_factor_var.get()
        st = self.service_time_var.get()
        ss = self.single_servers_var.get()
        bs = self.balanced_servers_var.get()
        seed = self.seed_var.get()
        nr = self.num_requests_var.get()
        if dr <= 0 or pf <= 0 or st <= 0:
            raise ValueError("Daily requests, peak factor, and service time must be > 0.")
        if ss <= 0 or bs <= 0:
            raise ValueError("Server counts must be > 0.")
        if nr <= 0:
            raise ValueError("Simulated requests must be > 0.")
        failover = self.failover_server_var.get() if self.failover_enabled_var.get() else None
        if failover is not None and (failover <= 0 or failover > bs):
            raise ValueError("Failover server ID must be within balanced server count.")
        return {
            "daily_requests": dr,
            "peak_factor": pf,
            "service_time": st,
            "single_servers": ss,
            "balanced_servers": bs,
            "algorithm": self.algorithm_var.get(),
            "seed": seed,
            "num_requests": nr,
            "failover_server_id": failover,
            "output_dir": Path(self.output_dir_var.get()).expanduser(),
        }
    #عند الضغط على زر Start: التحقق من المدخلات وتشغيل المحاكاة في Thread منفصل
    def _on_start(self):
        if self._running:
            return
        try:
            params = self._validate()
        except Exception as exc:
            messagebox.showerror("Invalid input", str(exc))
            return

        self._running = True
        self.start_btn.config(state="disabled")#عطيل الزر أثناء التشغيل
        self._set_status("Running simulation...")
        thread = threading.Thread(target=self._run_simulation, args=(params,), daemon=True)
        thread.start()
    #تنفيذ المحاكاة في الخلفية وحفظ ملفات Excel و HTML ثم وضع النتيجة في الطابور
    def _run_simulation(self, params):
        try:
            out_dir = params["output_dir"]
            out_dir.mkdir(parents=True, exist_ok=True)
            # تشغيل محاكاة السيرفر الواحد (النظام المرجعي)
            sim_single = LoadBalancerSimulator(
                daily_requests=params["daily_requests"],
                peak_factor=params["peak_factor"],
                service_time=params["service_time"],
                num_servers=params["single_servers"],
                algorithm="round_robin",
                seed=params["seed"],
            )
            single_summary = sim_single.run(num_requests=params["num_requests"])
            # تشغيل محاكاة النظام الموزع مع تطبيق تعطل السيرفر إذا كان مفعّلاً
            sim_balanced = LoadBalancerSimulator(
                daily_requests=params["daily_requests"],
                peak_factor=params["peak_factor"],
                service_time=params["service_time"],
                num_servers=params["balanced_servers"],
                algorithm=params["algorithm"],
                seed=params["seed"],
            )
            failover = params["failover_server_id"]
            if failover is not None:
                sim_balanced.set_server_state(server_id=failover, active=False)
            balanced_summary = sim_balanced.run(num_requests=params["num_requests"])
            # بناء المقارنة وتصدير التقارير الثلاثة (XLSX, HTML Report, 3D HTML)
            comparison = build_comparison(single_summary, balanced_summary)
            xlsx_path = export_xlsx(sim_single, sim_balanced, comparison, out_dir)
            html_path = export_html_report(sim_single, sim_balanced, comparison, out_dir)
            fig3d = build_3d_visualization(
                comparison.get("single_server", {}),
                comparison.get("load_balanced", {}),
                sim_balanced.completed,
            )
            viz_html_path = export_3d_visualization(fig3d, out_dir / "load_balancer_3d.html")
            # إرسال النتائج بأمان إلى الواجهة الرئيسية عبر الـ Queue
            self._job_queue.put(("success", {
                "single_sim": sim_single,
                "balanced_sim": sim_balanced,
                "comparison": comparison,
                "xlsx_path": str(xlsx_path),
                "html_path": str(html_path),
                "viz_html_path": str(viz_html_path),
            }))
        except Exception:
            self._job_queue.put(("error", traceback.format_exc()))
    #فحص دوري لطابور الرسائل لمعرفة هل انتهت المحاكاة في الخلفية أم لا
    def _poll_queue(self):
        try:
            while True:
                kind, payload = self._job_queue.get_nowait()
                if kind == "success":
                    self._on_result(payload)
                else:
                    self._on_error(payload)
        except queue.Empty:
            pass
        finally:
            self.root.after(150, self._poll_queue)
    #إعادة تفعيل الزر وعرض رسالة خطأ في حال فشل المحاكاة
    def _on_error(self, tb: str):
        self._running = False
        self.start_btn.config(state="normal")
        self._set_status("Simulation failed. See error dialog.")
        messagebox.showerror("Simulation error", tb)
    #استلام النتائج، تحديث الرسومات البيانية داخل التطبيق، وعرض الملخص النصي
    def _on_result(self, payload):
        self._running = False
        self.start_btn.config(state="normal")
        comparison = payload["comparison"]
        single = comparison["single_server"]
        balanced = comparison["load_balanced"]
        xlsx_path = payload["xlsx_path"]
        html_path = payload.get("html_path", "")
        viz_html_path = payload.get("viz_html_path", "")

        self._draw_3d(balanced, payload["balanced_sim"].completed)
        self._draw_charts(comparison, payload["balanced_sim"].completed)
        self._set_status(f"Done. XLSX: {xlsx_path} | 3D HTML: {viz_html_path}")

        summary = (
            f"Single avg delay: {single.get('avg_delay_sec', 0):.4f}s\n"
            f"Balanced avg delay: {balanced.get('avg_delay_sec', 0):.4f}s\n"
            f"Single max delay: {single.get('max_delay_sec', 0):.4f}s\n"
            f"Balanced max delay: {balanced.get('max_delay_sec', 0):.4f}s\n"
            f"Single throughput: {single.get('throughput_rps', 0):.4f} req/s\n"
            f"Balanced throughput: {balanced.get('throughput_rps', 0):.4f} req/s\n"
            f"Single rho: {single.get('utilization_rho', 0):.4f}\n"
            f"Balanced rho: {balanced.get('utilization_rho', 0):.4f}\n"
            f"XLSX: {Path(xlsx_path).name}\n"
            f"3D HTML: {Path(viz_html_path).name if viz_html_path else 'N/A'}\n"
            f"Report HTML: {Path(html_path).name if html_path else 'N/A'}"
        )
        self.summary_text.config(text=summary)
    #رسم هيكلية الشبكة ثلاثية الأبعاد (العميل -> موزع الأحمال -> السيرفرات) مع أعمدة التأخير ومسارات الطلبات
    def _draw_3d(self, balanced_summary, balanced_records):
        self.fig_3d.clf()
        ax = self.fig_3d.add_subplot(111, projection="3d")

        per_server = balanced_summary.get("per_server", {})
        server_ids = sorted(per_server.keys(), key=lambda x: int(x))
        n = len(server_ids)
        # تحديد إحداثيات (X, Y, Z) للعميل وموزع الأحمال والسيرفرات
        client = (-2.0, 0.0, 0.0)
        lb = (0.0, 0.0, 0.0)
        if n <= 1:
            ys = [0.0]
        else:
            span = max(2.0, n * 0.8)
            ys = [(-span / 2) + (span * i / (n - 1)) for i in range(n)]
        server_pos = {sid: (2.0, ys[i], 0.0) for i, sid in enumerate(server_ids)}

        # رسم خطوط التوصيل بين العقد
        ax.plot([client[0], lb[0]], [client[1], lb[1]], [0, 0], color="gray", linewidth=2)
        for sid in server_ids:
            sp = server_pos[sid]
            ax.plot([lb[0], sp[0]], [lb[1], sp[1]], [0, 0], color="lightgray", linewidth=1.5)

        # رسم نقاط العميل وموزع الأحمال
        ax.scatter([client[0]], [client[1]], [0], s=120, c="#1f77b4", marker="D", label="Client")
        ax.scatter([lb[0]], [lb[1]], [0], s=140, c="#ff7f0e", marker="D", label="Load Balancer")
        # رسم السيرفرات وتلوينها حسب حالة النشاط ونسبة التأخير، مع عمود ثلاثي الأبعاد يمثل التأخير
        delays = []
        for sid in server_ids:
            info = per_server[sid]
            d = float(info.get("avg_delay_sec", 0.0))
            delays.append(d)
        max_d = max(delays) if delays else 1.0
        for sid, d in zip(server_ids, delays):
            sp = server_pos[sid]
            info = per_server[sid]
            active = bool(info.get("active", True))
            proc = int(info.get("processed", 0))
            tnorm = (d / max_d) if max_d > 0 else 0.0
            # تدرج لوني من الأخضر للأحمر حسب التأخير، أو أحمر داكن إذا كان السيرفر معطلاً
            color = (0.2 + 0.8 * tnorm, 0.7 - 0.5 * tnorm, 0.2) if active else (0.6, 0.2, 0.2)
            size = max(60, min(220, 60 + proc * 2))
            ax.scatter([sp[0]], [sp[1]], [0], s=size, c=[color], marker="o", edgecolors="black")
            ax.text(sp[0], sp[1], -0.02 * (max_d if max_d > 0 else 1), f"S{sid}", fontsize=8, ha="center")

            # Delay bar
            bar_h = d if d > 0 else 0.0005
            ax.bar3d(sp[0] - 0.08, sp[1] - 0.08, 0, 0.16, 0.16, bar_h, color=color, alpha=0.45, shade=True)

        # رسم مسارات عينة من 20 طلباً توضح رحلة الطلب وارتفاعه حسب زمن الانتظار والزمن الكلي
        completed = [r for r in balanced_records if r.completion_time > 0 and str(r.server_id) in [str(s) for s in server_ids]]
        sample_n = min(20, len(completed))
        if sample_n > 0:
            idxs = [int(i * (len(completed) - 1) / max(1, sample_n - 1)) for i in range(sample_n)]
            for j, idx in enumerate(idxs):
                r = completed[idx]
                sid = None
                for s in server_ids:
                    if int(s) == int(r.server_id):
                        sid = s
                        break
                if sid is None:
                    continue
                sp = server_pos[sid]
                y_off = (j - sample_n / 2) * 0.01
                ax.plot(
                    [client[0], lb[0], sp[0], sp[0]],
                    [client[1] + y_off, lb[1] + y_off, sp[1] + y_off, sp[1] + y_off],
                    [0, 0, r.queue_wait_delay, r.total_turnaround_time],
                    color="#1f77b4",
                    alpha=0.25,
                    linewidth=1,
                )

        ax.set_title("3D System Topology & Delay")
        ax.set_xlabel("X")
        ax.set_ylabel("Y")
        ax.set_zlabel("Delay / Turnaround (s)")
        ax.legend(loc="upper left")
        self.fig_3d.tight_layout()
        self.canvas_3d.draw_idle()
    #رسم 4 مخططات تحليلية ثنائية الأبعاد في تبويب Charts
    def _draw_charts(self, comparison, balanced_records):
        self.fig_charts.clf()
        axs = self.fig_charts.subplots(2, 2)
        ax1, ax2, ax3, ax4 = axs.flat

        single = comparison.get("single_server", {})
        balanced = comparison.get("load_balanced", {})

        # 1) المخطط 1: مقارنة بالأعمدة بين السيرفر الواحد وموزع الأحمال
        labels = ["Avg Delay", "Max Delay", "Avg Wait", "Throughput"]
        single_vals = [
            float(single.get("avg_delay_sec", 0)),
            float(single.get("max_delay_sec", 0)),
            float(single.get("avg_wait_sec", 0)),
            float(single.get("throughput_rps", 0)),
        ]
        balanced_vals = [
            float(balanced.get("avg_delay_sec", 0)),
            float(balanced.get("max_delay_sec", 0)),
            float(balanced.get("avg_wait_sec", 0)),
            float(balanced.get("throughput_rps", 0)),
        ]
        x = range(len(labels))
        width = 0.38
        ax1.bar([i - width / 2 for i in x], single_vals, width=width, label="Single", color="#d62728")
        ax1.bar([i + width / 2 for i in x], balanced_vals, width=width, label="Balanced", color="#2ca02c")
        ax1.set_xticks(list(x))
        ax1.set_xticklabels(labels, rotation=15)
        ax1.set_title("Single vs Balanced")
        ax1.legend()
        ax1.grid(True, alpha=0.3)

        # 2) المخطط 2: متوسط التأخير ونسبة الاستغلال لكل سيرفر باستخدام محور Y مزدوج (twinx)    
        per_server = balanced.get("per_server", {})
        sids = sorted(per_server.keys(), key=lambda k: int(k))
        avg_delays = [float(per_server[s].get("avg_delay_sec", 0)) for s in sids]
        utils = [float(per_server[s].get("utilization", 0)) * 100 for s in sids]
        ax2_t = ax2.twinx()
        ax2.bar([str(s) for s in sids], avg_delays, color="#4C72B0", alpha=0.7, label="Avg delay (s)")
        ax2_t.plot([str(s) for s in sids], utils, color="#DD8452", marker="o", label="Utilization (%)")
        ax2.set_title("Per-server Delay / Utilization")
        ax2.set_xlabel("Server ID")
        ax2.set_ylabel("Avg delay (s)", color="#4C72B0")
        ax2_t.set_ylabel("Utilization (%)", color="#DD8452")
        ax2.grid(True, alpha=0.3)

        # 3) تطور زمن التأخير والانتظار للطلبات بمرور وقت وصولها
        completed = [r for r in balanced_records if r.completion_time > 0]
        if completed:
            arr = [r.arrival_time for r in completed]
            tat = [r.total_turnaround_time for r in completed]
            waits = [r.queue_wait_delay for r in completed]
            ax3.scatter(arr, tat, s=12, alpha=0.5, label="Turnaround", color="#1f77b4")
            ax3.scatter(arr, waits, s=12, alpha=0.4, label="Queue wait", color="#ff7f0e")
            ax3.legend()
        ax3.set_title("Balanced Request Delay Over Time")
        ax3.set_xlabel("Arrival time (s)")
        ax3.set_ylabel("Seconds")
        ax3.grid(True, alpha=0.3)

        # 4) عدد الطلبات التي عالجها كل سيرفر (أخضر للنشط وأحمر للمعطل)
        processed = [int(per_server[s].get("processed", 0)) for s in sids]
        colors = ["#2ca02c" if per_server[s].get("active", True) else "#d62728" for s in sids]
        ax4.bar([str(s) for s in sids], processed, color=colors)
        ax4.set_title("Processed Requests per Server")
        ax4.set_xlabel("Server ID")
        ax4.set_ylabel("Processed")
        ax4.grid(True, alpha=0.3)

        self.fig_charts.tight_layout()
        self.canvas_charts.draw_idle()


def main():
    root = Tk()
    # نقطة بداية تشغيل التطبيق وتفعيل ثيم ويندوز الحديث (vista) إن وجد  
    try:
        style = ttk.Style()
        if "vista" in style.theme_names():
            style.theme_use("vista")
    except Exception:
        pass
    LoadBalancerApp(root)
    root.mainloop()#بدء حلقة استقبال أحداث الواجهة الرسومية


if __name__ == "__main__":
    main()
