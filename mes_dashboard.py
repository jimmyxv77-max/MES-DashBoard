import io
import math
import re
import numpy as np
from openpyxl import load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# ================= 不良目标线锁死接口 (预留配置区) =================
LOCKED_DEFECT_TARGETS = {
    # 示例格式："Calendaring Incoming Shortage": 0.5,
}

# 1. 页面基本配置
st.set_page_config(
    page_title="Electrode Dashboard", page_icon="📊", layout="wide"
)

# 统一图表配置：鼠标悬浮显示工具栏，移开自动隐藏
DEFAULT_CHART_CONFIG = {
    "dragmode": "pan",
    "scrollZoom": False,
    "modeBarButtonsToAdd": ["hoverClosestCartesian", "hoverCompareCartesian"],
    "toImageButtonOptions": {"format": "png", "scale": 2},
}

# 标准 Excel 底部居中图例通用配置
EXCEL_BOTTOM_LEGEND = dict(
    orientation="h", yanchor="top", y=-0.30, xanchor="center", x=0.5
)

# ================= Excel 常用汇报柱状图配色库 =================
EXCEL_PALETTES = {
    "Excel 经典商务蓝 (Classic Blue)": {
        "bar1": "#4472C4",
        "bar2": "#5B9BD5",
        "line": "#ED7D31",
        "h_scale": "Blues",
        "target_line": "#C00000",
    },
    "汇报警示红橙 (Alert Red-Orange)": {
        "bar1": "#C0504D",
        "bar2": "#F79646",
        "line": "#1F497D",
        "h_scale": "Reds",
        "target_line": "#FF0000",
    },
    "清爽青绿组合 (Teal & Green)": {
        "bar1": "#2F5597",
        "bar2": "#00B050",
        "line": "#FFC000",
        "h_scale": "Tealgrn",
        "target_line": "#D9534F",
    },
    "深邃蓝绿组合 (Indigo & Mint)": {
        "bar1": "#636EFA",
        "bar2": "#00CC96",
        "line": "#FFA15A",
        "h_scale": "Purples",
        "target_line": "#FF3333",
    },
}

# ================= PPT 版式缩放模式配置 =================
PPT_LAYOUT_MODES = {
    "top_banner": {
        "zh": "上半页超宽 (Top Wide Banner)",
        "en": "Top Wide Banner",
        "scale": 1.15,
        "title_scale": 1.12,
        "height_ratio": 0.78,
        "col_split": None,
        "wrap_width": 72,
    },
    "full": {
        "zh": "全屏 (Full Slide)",
        "en": "Full Slide",
        "scale": 1.0,
        "title_scale": 1.0,
        "height_ratio": 1.0,
        "col_split": None,
        "wrap_width": 64,
    },
    "tb_half": {
        "zh": "上下半屏 (Top/Bottom Half)",
        "en": "Top/Bottom Half",
        "scale": 1.18,
        "title_scale": 1.10,
        "height_ratio": 0.92,
        "col_split": None,
        "wrap_width": 56,
    },
    "lr_half": {
        "zh": "左右半屏 (Left/Right Half)",
        "en": "Left/Right Half",
        "scale": 1.22,
        "title_scale": 1.08,
        "height_ratio": 0.88,
        "col_split": [1.15, 0.85],
        "wrap_width": 40,
    },
    "quad": {
        "zh": "四宫格 (Quad / 1/4 Slide)",
        "en": "Quad (1/4 Slide)",
        "scale": 1.22,
        "title_scale": 1.08,
        "height_ratio": 0.78,
        "col_split": [1.42, 0.58],
        "wrap_width": 38,
    },
}
PPT_MODE_KEYS = ["top_banner", "full", "tb_half", "lr_half", "quad"]


def _wrap_plotly_text(text, max_chars=24):
  """将长标题或长标签按指定宽度折行为 Plotly `<br>` 多行文本，避免半宽/四宫格裁断。"""
  if not text or not isinstance(text, str):
    return text
  if "<br>" in text:
    return text
  if len(text) <= max_chars:
    return text

  tokens = re.findall(r"\S+\s*|[^\s]+", text)
  lines = []
  cur = ""
  for tok in tokens:
    if len(cur + tok) <= max_chars:
      cur += tok
    else:
      if cur.strip():
        lines.append(cur.strip())
      if len(tok) > max_chars:
        for i in range(0, len(tok), max_chars):
          chunk = tok[i : i + max_chars].strip()
          if chunk:
            lines.append(chunk)
        cur = ""
      else:
        cur = tok
  if cur.strip():
    lines.append(cur.strip())
  return "<br>".join(lines) if lines else text


def render_ppt_mode_selector(widget_key, lang="zh", default_mode="full"):
  """在单张图表上方渲染 PPT 缩放模式选择器，返回对应配置字典。"""
  label = "📐 PPT 缩放模式：" if lang == "zh" else "📐 PPT Scale Mode:"
  default_idx = (
      PPT_MODE_KEYS.index(default_mode) if default_mode in PPT_MODE_KEYS else 1
  )
  chosen_key = st.selectbox(
      label,
      options=PPT_MODE_KEYS,
      index=default_idx,
      format_func=lambda k: PPT_LAYOUT_MODES[k]["zh" if lang == "zh" else "en"],
      key=widget_key,
  )
  return PPT_LAYOUT_MODES[chosen_key]


def apply_ppt_style_to_fig(
    fig,
    mode_cfg,
    base_height,
    base_margin_b,
    base_margin_t=55,
    base_margin_l=55,
    base_margin_r=55,
    legend_y=None,
    has_angled_x=False,
    has_bottom_legend=False,
):
  """根据所选 PPT 模式统一调整字号、折行、画布高度、边距与底部图例位置。"""
  s = float(mode_cfg.get("scale", 1.0))
  t_scale = float(mode_cfg.get("title_scale", s))
  h_ratio = float(mode_cfg.get("height_ratio", 1.0))
  wrap_w = int(mode_cfg.get("wrap_width", 32))

  # 1. 标题字号与自动折行
  raw_title = (
      fig.layout.title.text if (fig.layout.title and fig.layout.title.text) else ""
  )
  wrapped_title = _wrap_plotly_text(raw_title, max_chars=wrap_w) if raw_title else ""
  title_line_cnt = max(1, wrapped_title.count("<br>") + 1) if wrapped_title else 1
  cur_title_sz = (
      fig.layout.title.font.size
      if (
          fig.layout.title
          and fig.layout.title.font
          and fig.layout.title.font.size
      )
      else 16
  )
  new_title_sz = round(cur_title_sz * t_scale, 1)
  fig.update_layout(
      title=dict(
          text=wrapped_title,
          x=0.5,
          xanchor="center",
          font=dict(size=new_title_sz),
      )
  )

  # 2. X / Y / Y2 轴标题与刻度字号
  for axis_name in ("xaxis", "yaxis", "yaxis2"):
    ax = getattr(fig.layout, axis_name, None)
    if ax is not None:
      t_sz = (
          ax.title.font.size
          if (ax.title and ax.title.font and ax.title.font.size)
          else 13
      )
      k_sz = ax.tickfont.size if ax.tickfont.size else 11
      has_x_title = bool(ax.title and ax.title.text)
      ax_patch = dict(
          title=dict(font=dict(size=round(t_sz * s, 1))),
          tickfont=dict(size=round(k_sz * s, 1)),
      )
      if axis_name == "xaxis" and has_bottom_legend and has_x_title:
        ax_patch["title"]["standoff"] = int(round(14 * max(1.0, s)))
      ax.update(**ax_patch)

  # 3. 图例字号与垂直位置（彻底避开倾斜刻度文字与 X 轴标签）
  leg_sz = (
      fig.layout.legend.font.size
      if (
          fig.layout.legend
          and fig.layout.legend.font
          and fig.layout.legend.font.size
      )
      else 12
  )
  new_leg_sz = round(leg_sz * s, 1)
  leg_patch = dict(font=dict(size=new_leg_sz))
  if legend_y is not None:
    angle_penalty = (0.16 if s > 1.05 else 0.10) if has_angled_x else 0.0
    scale_penalty = max(0.0, s - 1.0) * 0.24
    flat_penalty = max(0.0, 0.85 - h_ratio) * 0.16
    leg_patch["y"] = round(
        legend_y - scale_penalty - angle_penalty - flat_penalty, 3
    )
  fig.update_layout(legend=leg_patch)

  # 4. 轨迹数据标签字号
  for tr in fig.data:
    if hasattr(tr, "textfont"):
      cur_tf = (
          tr.textfont.size if (tr.textfont and tr.textfont.size) else 11
      )
      tr.update(textfont=dict(size=round(cur_tf * s, 1)))

  # 5. 注释文字字号（如 Target 线标注）
  new_annotations = []
  for ann in fig.layout.annotations or []:
    a_dict = ann.to_plotly_json()
    cur_a_sz = ann.font.size if (ann.font and ann.font.size) else 12
    a_dict["font"] = dict(
        color=(ann.font.color if (ann.font and ann.font.color) else None),
        size=round(cur_a_sz * s, 1),
    )
    new_annotations.append(a_dict)
  if new_annotations:
    fig.update_layout(annotations=new_annotations)

  # 6. 画布高度与上下左右边距动态扩容
  title_extra_t = int(round((title_line_cnt - 1) * (new_title_sz * 1.35)))
  scale_extra_t = int(round(max(0.0, s - 1.0) * 18.0))
  adj_margin_t = base_margin_t + title_extra_t + scale_extra_t

  legend_extra_b = (
      int(round(max(0.0, s - 1.0) * 115.0))
      if has_bottom_legend
      else int(round(max(0.0, s - 1.0) * 35.0))
  )
  angled_extra_b = int(round((36.0 if has_angled_x else 0.0) * max(1.0, s)))
  adj_margin_b = base_margin_b + legend_extra_b + angled_extra_b

  adj_margin_l = int(round(base_margin_l * (1.0 + max(0.0, s - 1.0) * 0.20)))
  adj_margin_r = int(round(base_margin_r * (1.0 + max(0.0, s - 1.0) * 0.20)))

  adj_height = int(
      max(
          320,
          round(
              base_height * h_ratio
              + max(0, adj_margin_b - base_margin_b) * 0.55
              + max(0, adj_margin_t - base_margin_t) * 0.50
          ),
      )
  )

  fig.update_layout(
      height=adj_height,
      margin=dict(
          t=adj_margin_t,
          b=adj_margin_b,
          l=adj_margin_l,
          r=adj_margin_r,
      ),
  )
  return fig


def render_scaled_plotly_chart(
    fig,
    mode_cfg,
    base_height,
    base_margin_b,
    chart_key,
    base_margin_t=55,
    base_margin_l=55,
    base_margin_r=55,
    legend_y=None,
    has_angled_x=False,
    has_bottom_legend=False,
):
  """应用 PPT 版式样式并渲染 Plotly 图表（左右半屏/四宫格模式下自动置于左半栏）。"""
  apply_ppt_style_to_fig(
      fig=fig,
      mode_cfg=mode_cfg,
      base_height=base_height,
      base_margin_b=base_margin_b,
      base_margin_t=base_margin_t,
      base_margin_l=base_margin_l,
      base_margin_r=base_margin_r,
      legend_y=legend_y,
      has_angled_x=has_angled_x,
      has_bottom_legend=has_bottom_legend,
  )
  col_split = mode_cfg.get("col_split")
  if col_split:
    left_c, _ = st.columns(col_split)
    with left_c:
      st.plotly_chart(
          fig,
          use_container_width=True,
          config=DEFAULT_CHART_CONFIG,
          key=chart_key,
      )
  else:
    st.plotly_chart(
        fig,
        use_container_width=True,
        config=DEFAULT_CHART_CONFIG,
        key=chart_key,
    )


# ================= 语言词典配置 =================
LANG_DICT = {
    "zh": {
        "title_text": "Electrode Dashboard",
        "author": "created by xu",
        "mode_select": "🎛️ 选择系统运行模式：",
        "mode_v1": "1. 常规单文件生产看板 (v1.0 正式版)",
        "mode_v2": "2. 周期性双文件对比分析 (v2.0 升级版)",
        "style_header": "🎨 汇报样式与标题设置",
        "palette_label": "选择 Excel 常用柱状图配色：",
        "custom_title_label": "自定义标题：",
        "import_header": "📁 数据源导入",
        "import_help": (
            "请将 MES 生产数据表拖拽至此处，或点击浏览（支持"
            " MesResume_DoMethod 前缀）"
        ),
        "import_info": (
            "👈 请在左侧边栏拖拽或选择你的 MES 生产数据表以生成实时看板。"
        ),
        "export_header": "📥 报告导出",
        "btn_export": "📥 导出全图表汇总报表 (Excel)",
        "sidebar_filter": "🔍 数据筛选控制台",
        "shift_start_label": "⏰ 生产日起始时间（交班点，小时）：",
        "exclude_days_label": "🚫 剔除调试/异常生产日（按交班日划分）：",
        "search_label": "🔎 卷号 (BatchNo) / 批次号 (MasterLotNo) 检索：",
        "filter_process": "筛选工序 (ProcessName)",
        "filter_product": "筛选产品型号 (ProductCName)",
        "filter_machine": "筛选机台名称 (MachineName)",
        "filter_person": "筛选操作员 (PersonName)",
        "filter_class": "筛选班次 (ClassNo)",
        "chk_abnormal": "仅显示低良率异常卷 (FPY < 95%)",
        "target_header": "🎯 质量目标线设置（良率标准）",
        "t_machine": "机台单卷良率目标线 (%)",
        "t_date": "单日平均良率目标线 (%)",
        "kpi_batches": "生产卷数 (Batch)",
        "kpi_in": "总投入 (INQty)",
        "kpi_out": "总产出 (OutQty)",
        "kpi_scrap": "总废弃 (ScrapQty)",
        "kpi_fpy": "平均单卷良率 (FPY)",
        "pareto_header": "📉 工序异常明细分析",
        "pareto_title_fmt": "{prefix}工序不良数量与累计占比帕累托图",
        "radio_share": "选择柱状图展示维度：",
        "share_1": "占总不良比例 (%)",
        "share_2": "占总投入比例 (%) [损失率]",
        "share_title_defect_fmt": "{prefix}不良项目占比分布图",
        "share_title_loss_fmt": "{prefix}工序投入损失率分布图",
        "table_header_fmt": "{prefix}工序不良数量与双维度损失占比明细表",
        "col_defect": "不良项目",
        "col_count": "不良数量",
        "col_s_defect": "占总不良比例",
        "col_s_in": "占总投入比例",
        "col_cum": "累计不良占比",
        "defect_trend_header": "🔍 单项不良变化推移图",
        "defect_multi_header": "📊 单项不良责任归属快速对比",
        "def_sel": "🎯 1. 选择追踪的不良项目：",
        "def_view": "📊 2. 选择观察粒度：",
        "view_daily": "按生产日汇总趋势",
        "view_roll": "按单卷明细推移（分机台）",
        "def_metric": "📐 3. 选择统计指标：",
        "m_count": "不良数量推移",
        "m_rate": "不良率推移 (% 总投入)",
        "single_def_rate_fmt": "{prefix}{defect}不良率推移图",
        "single_def_qty_fmt": "{prefix}{defect}不良数量推移图",
        "y_max_label": "🎚️ 单项不良 Y 轴上限（已自动适配）：",
        "def_target_label": "🎯 单项不良目标线阈值设置：",
        "rank_sel_def": "🎯 选择分析的不良项目：",
        "rank_sel_dim": "📊 选择归属维度：",
        "dim_machine": "MachineName (机台)",
        "dim_person": "PersonName (操作者)",
        "dim_machine_short": "机台",
        "dim_person_short": "操作者",
        "rank_title_fmt": "{prefix}{defect}按{dim_short}不良归属对比图",
        "rank_xaxis": "不良数量合计 (Qty)",
        "machine_filter_label": "🎛️ 选择要查看的机台（支持多选/全选）：",
        "defect_machine_filter_label": "🎛️ 选择要追踪的不良机台（支持多选/全选）：",
        "yield_trend_header": "📈 良率推移趋势分析",
        "y_min_label": "🎚️ 良率图 Y 轴下限 (%)（已自动适配）：",
        "t_m_trend_fmt": "{prefix}各机台单卷良率 (FPY) 推移走势图",
        "t_d_trend_fmt": "{prefix}生产日投入产出与平均良率组合推移图",
        "table_detail_fmt": "{prefix}生产批次明细数据表",
        "x_time": "生产时间",
        "x_date": "",
        "y_roll_fpy": "单卷良率 FPY (%)",
        "y_daily_fpy": "生产日平均良率 (%)",
        "y_qty_axis": "投入 / 产出数量 (Qty)",
        "legend_in": "总投入 (INQty)",
        "legend_out": "总产出 (OutQty)",
        "legend_fpy": "生产日平均良率 (%)",
    },
    "en": {
        "title_text": "Electrode Dashboard",
        "author": "created by xu",
        "mode_select": "🎛️ System Mode:",
        "mode_v1": "1. Standard Dashboard (v1.0)",
        "mode_v2": "2. Periodic Dual-File Comparison (v2.0)",
        "style_header": "🎨 Report Style & Title Settings",
        "palette_label": "Select Excel Bar Chart Palette:",
        "custom_title_label": "Custom Title:",
        "import_header": "📁 Data Source Import",
        "import_help": (
            "Drag and drop your MES production data here (MesResume_DoMethod)"
        ),
        "import_info": (
            "👈 Please upload your MES production data table in the sidebar to"
            " get started."
        ),
        "export_header": "📥 Report Export",
        "btn_export": "📥 Export Summary Report (Excel)",
        "sidebar_filter": "🔍 Data Filter Console",
        "shift_start_label": "⏰ Shift Day Start Hour (0-23):",
        "exclude_days_label": "🚫 Exclude Commissioning / Abnormal Shift Days:",
        "search_label": "🔎 Search BatchNo / MasterLotNo:",
        "filter_process": "Filter Process",
        "filter_product": "Filter Product Model",
        "filter_machine": "Filter Machine",
        "filter_person": "Filter Operator",
        "filter_class": "Filter Shift",
        "chk_abnormal": "Show Low Yield Only (FPY < 95%)",
        "target_header": "🎯 Quality Target Setting",
        "t_machine": "Machine Roll Yield Target (%)",
        "t_date": "Daily Avg Yield Target (%)",
        "kpi_batches": "Batches",
        "kpi_in": "Total Input (INQty)",
        "kpi_out": "Total Output (OutQty)",
        "kpi_scrap": "Total Scrap (ScrapQty)",
        "kpi_fpy": "Avg Roll Yield (FPY)",
        "pareto_header": "📉 Process Defect Analysis",
        "pareto_title_fmt": "{prefix}Process Defect Pareto & Cumulative Share",
        "radio_share": "Select Bar Chart Metric:",
        "share_1": "Defect Share (%)",
        "share_2": "Input Loss Rate (%)",
        "share_title_defect_fmt": "{prefix}Defect Item Share Breakdown",
        "share_title_loss_fmt": "{prefix}Input Loss Rate Breakdown",
        "table_header_fmt": "{prefix}Defect Qty & Dual-Metric Loss Summary",
        "col_defect": "Defect Item",
        "col_count": "Defect Qty",
        "col_s_defect": "Defect Share",
        "col_s_in": "Input Loss Rate",
        "col_cum": "Cum. Share",
        "defect_trend_header": "🔍 Single Defect Trend Analysis",
        "defect_multi_header": "📊 Single Defect Responsibility Ranking",
        "def_sel": "🎯 1. Select Defect Item:",
        "def_view": "📊 2. Select Granularity:",
        "view_daily": "Shift-Day Summary Trend",
        "view_roll": "Roll-level Detail Trend",
        "def_metric": "📐 3. Select Metric:",
        "m_count": "Defect Quantity Trend",
        "m_rate": "Defect Rate Trend (% of Input)",
        "single_def_rate_fmt": "{prefix}{defect} Defect Rate Trend (%)",
        "single_def_qty_fmt": "{prefix}{defect} Defect Qty Trend",
        "y_max_label": "🎚️ Defect Y-Axis Upper Limit (Auto-Fitted):",
        "def_target_label": "🎯 Defect Target Threshold:",
        "rank_sel_def": "🎯 Select Defect Item:",
        "rank_sel_dim": "📊 Select Dimension:",
        "dim_machine": "MachineName",
        "dim_person": "PersonName",
        "dim_machine_short": "Machine",
        "dim_person_short": "Operator",
        "rank_title_fmt": "{prefix}{defect} Responsibility Ranking by {dim_short}",
        "rank_xaxis": "Total Defect Qty",
        "machine_filter_label": "🎛️ Select Machine(s):",
        "defect_machine_filter_label": "🎛️ Select Defect Machine(s):",
        "yield_trend_header": "📈 Yield Trend Analysis",
        "y_min_label": "🎚️ Yield Chart Y-Axis Lower Limit (%) (Auto-Fitted):",
        "t_m_trend_fmt": "{prefix}Machine Roll Yield (FPY) Trend",
        "t_d_trend_fmt": "{prefix}Shift-Day Input/Output & Avg Yield Combo Trend",
        "table_detail_fmt": "{prefix}Production Batch Detail Table",
        "x_time": "Production Time",
        "x_date": "",
        "y_roll_fpy": "Roll Yield FPY (%)",
        "y_daily_fpy": "Shift-Day Avg Yield (%)",
        "y_qty_axis": "Input / Output Qty",
        "legend_in": "Total Input (INQty)",
        "legend_out": "Total Output (OutQty)",
        "legend_fpy": "Shift-Day Avg Yield (%)",
    },
}

top_col1, top_col2 = st.columns([3, 1])
with top_col2:
  selected_lang_name = st.selectbox(
      "🌐 Language / 语言", ["中文 (Chinese)", "English"], index=0
  )
  curr_lang = "zh" if "中文" in selected_lang_name else "en"

t = LANG_DICT[curr_lang]

# ================= 首页模式导航与 Excel 配色选择 =================
st.sidebar.markdown(f"### {t['mode_select']}")
system_mode = st.sidebar.radio(
    "Mode", [t["mode_v1"], t["mode_v2"]], label_visibility="collapsed"
)

st.sidebar.markdown(f"### {t['style_header']}")
selected_palette_name = st.sidebar.selectbox(
    t["palette_label"],
    list(EXCEL_PALETTES.keys()),
    index=0,
    key="excel_palette_selector",
)
palette = EXCEL_PALETTES[selected_palette_name]

# 自动跟随主题适配 Logo：浅色/白色主题下自动转深色确保清晰，深色主题用浅色 Logo
logo_light_url = "https://www.tenpowercell.com/wp-content/themes/tenpower/images/logo-reverse.png"
logo_dark_url = "https://www.tenpowercell.com/wp-content/themes/tenpower/images/logo-big-white.png"
detected_base = (st.get_option("theme.base") or "light").lower()
is_dark_theme = detected_base == "dark"

if is_dark_theme:
  logo_html = (
      f'<img src="{logo_dark_url}" alt="Tenpower Logo" '
      f'style="height: 38px; width: auto; object-fit: contain;">'
  )
else:
  logo_html = (
      f'<img src="{logo_light_url}" alt="Tenpower Logo" '
      f'style="height: 38px; width: auto; object-fit: contain; '
      f'filter: brightness(0.15) contrast(1.35);">'
  )

st.markdown(
    f"""
    <div style="display: flex; align-items: center; gap: 15px; margin-bottom: 5px;">
        {logo_html}
        <h1 style="margin: 0; padding: 0; font-size: 2.25rem; font-weight: 700;">{t["title_text"]}</h1>
    </div>
    """,
    unsafe_allow_html=True,
)
st.markdown(f"*{t['author']}*")
st.markdown("---")


def add_shift_day_column(df_in, shift_hour=7):
  """按交班起始小时（默认 07:00）计算归属的生产日 ShiftDayStr（格式 YYYY-MM-DD）"""
  d = df_in.copy()
  if "TestDate" in d.columns:
    shifted_dt = d["TestDate"] - pd.to_timedelta(int(shift_hour), unit="h")
    d["ShiftDayStr"] = shifted_dt.dt.strftime("%Y-%m-%d")
  return d


def extract_product_polarity_prefix(df_sub, lang="zh"):
  """从 ProductCName 提取产品型号与正负极前缀，如 'XK负极' / 'XK正极'"""
  if df_sub is None or df_sub.empty or "ProductCName" not in df_sub.columns:
    return ""
  vals = df_sub["ProductCName"].dropna().astype(str).str.strip()
  vals = vals[vals != ""]
  if vals.empty:
    return ""

  unique_vals = vals.unique().tolist()
  if len(unique_vals) == 1:
    raw_name = unique_vals[0]
    polarity = ""
    if "正极" in raw_name or "cathode" in raw_name.lower():
      polarity = "正极" if lang == "zh" else " Cathode "
    elif "负极" in raw_name or "anode" in raw_name.lower():
      polarity = "负极" if lang == "zh" else " Anode "

    cleaned = re.sub(
        r"(正极|负极|极片|cathode|anode|electrode)",
        "",
        raw_name,
        flags=re.IGNORECASE,
    ).strip()
    model_code = re.split(r"[\s_\-/]+", cleaned)[0] if cleaned else ""

    if lang == "zh":
      return f"{model_code}{polarity}"
    else:
      parts = [p.strip() for p in [model_code, polarity] if p and p.strip()]
      return (" ".join(parts) + " ") if parts else ""
  else:
    return "多型号" if lang == "zh" else "Multi-Model "


def compute_smart_zero_padded_range(y_max_val):
  """为非负指标计算带底部视觉缓冲区（-6%）的 Y 轴范围，避免 0 值圆点贴底被截断"""
  top = max(float(y_max_val), 0.1)
  bottom_pad = -top * 0.06
  return [bottom_pad, top]


def compute_smart_fpy_min(fpy_series):
  """根据当前数据实际最低良率自动计算舒适的 Y 轴下限（向下留出至少 5% 缓冲并取 5 的倍数）"""
  valid = fpy_series.dropna()
  if valid.empty:
    return 80.0
  min_val = float(valid.min())
  if min_val <= 0:
    return 0.0
  span = max(3.0, 100.0 - min_val)
  raw_floor = min_val - max(3.5, span * 0.22)
  smart_min = max(0.0, math.floor(raw_floor / 5.0) * 5.0)
  return float(min(98.0, smart_min))


def title_input(default_title, key):
  return (
      st.text_input(t["custom_title_label"], value=default_title, key=key).strip()
      or default_title
  )


# 通用数据清洗与校验函数（封装涂布修正与分切 too much 放行规则）
def process_and_clean_dataframe(df_input):
  d = df_input.copy()
  d.columns = d.columns.str.strip()

  if "TestDate" in d.columns:
    d["TestDate"] = pd.to_datetime(d["TestDate"], errors="coerce")

  for col in ["INQty", "OutQty", "ScrapQty"]:
    if col in d.columns:
      d[col] = pd.to_numeric(d[col], errors="coerce").fillna(0)

  has_fpy = "FPY" in d.columns
  if has_fpy:
    d["FPY"] = pd.to_numeric(d["FPY"], errors="coerce")
    if not d["FPY"].dropna().empty and d["FPY"].dropna().max() <= 1.5:
      d["FPY"] = d["FPY"] * 100.0

  coating_fixed_df = pd.DataFrame()
  preserved_too_much_df = pd.DataFrame()
  extreme_error_df = pd.DataFrame()

  if (
      "INQty" in d.columns
      and "OutQty" in d.columns
      and "ScrapQty" in d.columns
  ):
    raw_abnormal_mask = d["INQty"] < d["OutQty"]
    is_coating = (
        d["ProcessName"]
        .astype(str)
        .str.contains("coating|涂布", case=False, na=False)
        if "ProcessName" in d.columns
        else pd.Series(False, index=d.index)
    )

    has_too_much = pd.Series(False, index=d.index)
    for col_c in d.columns:
      if "too much" in col_c.lower() or "toomuch" in col_c.lower():
        num_vals = pd.to_numeric(d[col_c], errors="coerce").fillna(0)
        has_too_much = has_too_much | (num_vals > 0)
      elif d[col_c].dtype == object:
        has_too_much = has_too_much | d[col_c].astype(str).str.contains(
            r"too\s*much", case=False, na=False
        )

    coating_fix_mask = raw_abnormal_mask & is_coating
    if int(coating_fix_mask.sum()) > 0:
      coating_fixed_df = d[coating_fix_mask].copy()
      d.loc[coating_fix_mask, "OutQty"] = (
          d.loc[coating_fix_mask, "INQty"] - d.loc[coating_fix_mask, "ScrapQty"]
      )
      d.loc[d["OutQty"] < 0, "OutQty"] = 0
      if has_fpy:
        valid_in = coating_fix_mask & (d["INQty"] > 0)
        d.loc[valid_in, "FPY"] = (
            d.loc[valid_in, "OutQty"] / d.loc[valid_in, "INQty"]
        ) * 100.0
        d.loc[coating_fix_mask & (d["INQty"] <= 0), "FPY"] = 0.0

    preserved_too_much_mask = raw_abnormal_mask & (~is_coating) & has_too_much
    if int(preserved_too_much_mask.sum()) > 0:
      preserved_too_much_df = d[preserved_too_much_mask].copy()

    extreme_error_mask = (
        raw_abnormal_mask & (~is_coating) & (~has_too_much)
    )
    if int(extreme_error_mask.sum()) > 0:
      extreme_error_df = d[extreme_error_mask].copy()

  return (
      d,
      coating_fixed_df,
      preserved_too_much_df,
      extreme_error_df,
      has_fpy,
  )


def load_uploaded_file(uploaded_file):
  if uploaded_file is None:
    return None
  fname = uploaded_file.name
  try:
    if fname.endswith(".csv"):
      try:
        d = pd.read_csv(uploaded_file, encoding="utf-8")
      except UnicodeDecodeError:
        uploaded_file.seek(0)
        d = pd.read_csv(uploaded_file, encoding="gbk")
    else:
      d = pd.read_excel(uploaded_file)
    return d
  except Exception as ex:
    st.error(f"❌ File read error ({fname}): {ex}")
    return None


def extract_week_label(filename):
  match = re.search(r"[-_]W(\d+)", filename, re.IGNORECASE)
  if match:
    return f"Week {match.group(1)} ({filename})"
  return filename


# ==============================================================================
# 🟢 模式一：常规生产全功能看板 (v1.0 正式版)
# ==============================================================================
if system_mode == t["mode_v1"]:
  st.sidebar.header(t["import_header"])
  uploaded_file = st.sidebar.file_uploader(
      t["import_help"], type=["xlsx", "xls", "csv"], key="v1_uploader"
  )

  if uploaded_file is None:
    st.info(t["import_info"])
    st.stop()

  raw_df = load_uploaded_file(uploaded_file)
  if raw_df is None:
    st.stop()

  file_name = uploaded_file.name
  if not file_name.lower().startswith("mesresume_domethod"):
    st.warning(
        f"⚠️ Warning: File **{file_name}** does not start with"
        " `MesResume_DoMethod`. Trying to parse anyway."
    )

  df, coating_fixed_df, preserved_too_much_df, extreme_error_df, has_fpy = (
      process_and_clean_dataframe(raw_df)
  )

  required_cols = ["INQty", "OutQty", "ScrapQty"]
  missing_cols = [c for c in required_cols if c not in df.columns]
  if missing_cols:
    st.error(f"❌ Missing required columns: {', '.join(missing_cols)}")
    st.stop()

  if (
      not coating_fixed_df.empty
      or not preserved_too_much_df.empty
      or not extreme_error_df.empty
  ):
    msg_parts = []
    if not coating_fixed_df.empty:
      msg_parts.append(
          f"涂布工序已自动修正 **{len(coating_fixed_df)}** 条异常记录"
      )
    if not preserved_too_much_df.empty:
      msg_parts.append(
          f"分切来料多（`too much`）已保留原数据 **{len(preserved_too_much_df)}**"
          " 条继续执行"
      )
    if not extreme_error_df.empty:
      msg_parts.append(
          f"检测到 **{len(extreme_error_df)}** 条疑似录入错误的极端异常数据"
      )
    st.warning(
        "⚠️ **MES 数据智能校验与分流报告**：" + "；".join(msg_parts) + "。"
    )
  else:
    st.success(
        "✅ **数据逻辑校验通过**：当前数据集中未发现 `投入 < 产出` 的异常偏差记录。"
    )

  if not extreme_error_df.empty:
    st.error(
        f"🚨 **发现 {len(extreme_error_df)} 条极端不合理数据（无 too much"
        " 支撑的产出远大于投入）！请核对以下明细：**"
    )
    highlight_cols = [
        c
        for c in [
            "BatchNo",
            "MasterLotNo",
            "ProcessName",
            "MachineName",
            "PersonName",
            "INQty",
            "OutQty",
            "ScrapQty",
            "TestDate",
        ]
        if c in extreme_error_df.columns
    ]
    st.dataframe(
        extreme_error_df[highlight_cols],
        use_container_width=True,
        hide_index=True,
    )
    st.markdown("---")

  exclude_keywords = [
      "lotno",
      "batch",
      "person",
      "machine",
      "date",
      "class",
      "product",
      "process",
      "qty",
      "fpy",
      "scrap",
  ]
  all_columns = df.columns.tolist()
  DYNAMIC_DEFECT_COLS = []
  for col in all_columns:
    if not any(kw in col.lower() for kw in exclude_keywords):
      converted = pd.to_numeric(df[col], errors="coerce")
      if converted.notna().sum() > 0:
        df[col] = converted.fillna(0)
        DYNAMIC_DEFECT_COLS.append(col)

  st.sidebar.header(t["sidebar_filter"])
  shift_start_hour = int(
      st.sidebar.number_input(
          t["shift_start_label"],
          min_value=0,
          max_value=23,
          value=7,
          step=1,
          key="v1_shift_start_hour",
      )
  )
  df = add_shift_day_column(df, shift_start_hour)

  if "ShiftDayStr" in df.columns:
    available_shift_days = sorted(df["ShiftDayStr"].dropna().unique().tolist())
    excluded_shift_days = st.sidebar.multiselect(
        t["exclude_days_label"],
        options=available_shift_days,
        default=[],
        key="v1_exclude_shift_days",
    )
  else:
    excluded_shift_days = []

  search_keyword = st.sidebar.text_input(
      t["search_label"], "", key="v1_search"
  ).strip()
  display_df = df.copy()

  if excluded_shift_days and "ShiftDayStr" in display_df.columns:
    display_df = display_df[
        ~display_df["ShiftDayStr"].isin(excluded_shift_days)
    ]

  filter_configs = [
      ("ProcessName", t["filter_process"]),
      ("ProductCName", t["filter_product"]),
      ("MachineName", t["filter_machine"]),
      ("PersonName", t["filter_person"]),
      ("ClassNo", t["filter_class"]),
  ]

  for col_name, label in filter_configs:
    if col_name in display_df.columns:
      options = sorted(
          display_df[col_name].dropna().astype(str).unique().tolist()
      )
      selected = st.sidebar.multiselect(
          label, options, default=[], key=f"v1_filter_{col_name}"
      )
      if selected:
        display_df = display_df[display_df[col_name].astype(str).isin(selected)]

  if search_keyword:
    search_cols = [
        c for c in ["BatchNo", "MasterLotNo"] if c in display_df.columns
    ]
    if search_cols:
      mask = pd.Series(False, index=display_df.index)
      for c in search_cols:
        mask = mask | display_df[c].astype(str).str.contains(
            search_keyword, case=False, na=False
        )
      display_df = display_df[mask]

  show_only_abnormal = st.sidebar.checkbox(
      t["chk_abnormal"], value=False, key="v1_abnormal_chk"
  )
  if show_only_abnormal and has_fpy:
    display_df = display_df[display_df["FPY"] < 95.0]

  prefix = extract_product_polarity_prefix(display_df, curr_lang)

  total_in_qty = (
      display_df["INQty"].sum() if "INQty" in display_df.columns else 0
  )
  total_out_qty = (
      display_df["OutQty"].sum() if "OutQty" in display_df.columns else 0
  )
  total_scrap_qty = (
      display_df["ScrapQty"].sum() if "ScrapQty" in display_df.columns else 0
  )

  avg_fpy = 0.0
  overall_yield = 0.0
  col1, col2, col3, col4, col5 = st.columns(5)
  with col1:
    st.metric(t["kpi_batches"], f"{len(display_df):,}")
  with col2:
    st.metric(t["kpi_in"], f"{total_in_qty:,.1f}")
  with col3:
    st.metric(t["kpi_out"], f"{total_out_qty:,.1f}")
  with col4:
    st.metric(t["kpi_scrap"], f"{total_scrap_qty:,.1f}")
  with col5:
    if has_fpy and len(display_df) > 0:
      valid_fpy_series = display_df["FPY"].dropna()
      avg_fpy = (
          float(valid_fpy_series.mean()) if not valid_fpy_series.empty else 0.0
      )
      st.metric(t["kpi_fpy"], f"{avg_fpy:.2f}%")
    else:
      overall_yield = (
          (total_out_qty / total_in_qty * 100.0) if total_in_qty > 0 else 0.0
      )
      st.metric(t["kpi_fpy"], f"{overall_yield:.2f}%")

  st.markdown("---")

  current_active_defects = [
      c for c in DYNAMIC_DEFECT_COLS if c in display_df.columns
  ]
  pareto_section_title = title_input(
      f"{prefix}{t['pareto_header']}", f"v1_pareto_section_title_{prefix}"
  )
  st.subheader(pareto_section_title)

  global_defect_sums = pd.DataFrame()
  default_pareto_title = t["pareto_title_fmt"].format(prefix=prefix)
  pareto_chart_title = default_pareto_title
  share_chart_title = t["share_title_defect_fmt"].format(prefix=prefix)
  stat_table_title = t["table_header_fmt"].format(prefix=prefix)

  if current_active_defects and len(display_df) > 0:
    defect_sums = display_df[current_active_defects].sum().reset_index()
    defect_sums.columns = [t["col_defect"], t["col_count"]]
    defect_sums = (
        defect_sums[defect_sums[t["col_count"]] > 0]
        .sort_values(t["col_count"], ascending=False)
        .reset_index(drop=True)
    )

    if not defect_sums.empty:
      total_defects = defect_sums[t["col_count"]].sum()
      defect_sums[t["col_s_defect"]] = (
          (defect_sums[t["col_count"]] / total_defects) * 100
          if total_defects > 0
          else 0.0
      )
      defect_sums[t["col_cum"]] = defect_sums[t["col_s_defect"]].cumsum()
      defect_sums[t["col_s_in"]] = (
          (defect_sums[t["col_count"]] / total_in_qty) * 100
          if total_in_qty > 0
          else 0.0
      )

      global_defect_sums = defect_sums.copy()

      pareto_chart_title = title_input(
          default_pareto_title, f"v1_pareto_chart_title_{prefix}"
      )
      pareto_mode = render_ppt_mode_selector(
          f"ppt_mode_pareto_{prefix}", lang=curr_lang, default_mode="full"
      )

      fig_pareto = go.Figure()
      fig_pareto.add_trace(
          go.Bar(
              x=defect_sums[t["col_defect"]],
              y=defect_sums[t["col_count"]],
              name="Defect Qty",
              marker_color=palette["bar1"],
              text=defect_sums[t["col_count"]].apply(lambda v: f"{v:,.1f}"),
              textposition="outside",
              cliponaxis=False,
              yaxis="y",
          )
      )
      fig_pareto.add_trace(
          go.Scatter(
              x=defect_sums[t["col_defect"]],
              y=defect_sums[t["col_cum"]],
              name="Cum. Share %",
              mode="lines+markers+text",
              marker=dict(color=palette["line"], size=8),
              line=dict(color=palette["line"], width=2.5),
              text=defect_sums[t["col_cum"]].apply(lambda v: f"{v:.1f}%"),
              textposition="top center",
              cliponaxis=False,
              yaxis="y2",
          )
      )
      max_bar = (
          defect_sums[t["col_count"]].max()
          if defect_sums[t["col_count"]].max() > 0
          else 10
      )
      fig_pareto.update_layout(
          title=dict(text=pareto_chart_title, x=0.5, xanchor="center"),
          xaxis=dict(tickangle=-20),
          yaxis=dict(title="Defect Qty", range=[0, max_bar * 1.32]),
          yaxis2=dict(
              title="Cum. Share (%)",
              overlaying="y",
              side="right",
              range=[0, 118],
              showgrid=False,
          ),
          legend=EXCEL_BOTTOM_LEGEND,
          dragmode="pan",
      )
      render_scaled_plotly_chart(
          fig=fig_pareto,
          mode_cfg=pareto_mode,
          base_height=560,
          base_margin_b=145,
          base_margin_t=65,
          base_margin_l=55,
          base_margin_r=55,
          legend_y=-0.30,
          has_angled_x=True,
          has_bottom_legend=True,
          chart_key=f"chart_pareto_{prefix}_{selected_palette_name}",
      )

      ratio_mode = st.radio(
          t["radio_share"],
          [t["share_1"], t["share_2"]],
          horizontal=True,
          key="pareto_ratio_mode",
      )
      is_loss_rate = t["share_2"] in ratio_mode
      target_col = t["col_s_in"] if is_loss_rate else t["col_s_defect"]
      default_share_title = (
          t["share_title_loss_fmt"].format(prefix=prefix)
          if is_loss_rate
          else t["share_title_defect_fmt"].format(prefix=prefix)
      )
      share_chart_title = title_input(
          default_share_title, f"v1_share_chart_title_{prefix}_{is_loss_rate}"
      )
      share_mode = render_ppt_mode_selector(
          f"ppt_mode_share_{prefix}_{is_loss_rate}",
          lang=curr_lang,
          default_mode="full",
      )

      share_sorted = defect_sums.sort_values(target_col, ascending=True)
      fig_share = px.bar(
          share_sorted,
          x=target_col,
          y=t["col_defect"],
          orientation="h",
          text=share_sorted[target_col].apply(lambda v: f"{v:.2f}%"),
          color=target_col,
          color_continuous_scale=palette["h_scale"],
      )
      fig_share.update_traces(textposition="outside", cliponaxis=False)
      fig_share.update_layout(
          title=dict(text=share_chart_title, x=0.5, xanchor="center"),
          xaxis=dict(
              range=[0, max(0.1, share_sorted[target_col].max() * 1.30)]
          ),
          coloraxis_showscale=False,
          dragmode="pan",
      )
      render_scaled_plotly_chart(
          fig=fig_share,
          mode_cfg=share_mode,
          base_height=420,
          base_margin_b=45,
          base_margin_t=55,
          base_margin_l=55,
          base_margin_r=65,
          has_angled_x=False,
          has_bottom_legend=False,
          chart_key=f"chart_share_{prefix}_{is_loss_rate}_{selected_palette_name}",
      )

      default_table_title = t["table_header_fmt"].format(prefix=prefix)
      stat_table_title = title_input(
          default_table_title, f"v1_stat_table_title_{prefix}"
      )
      st.markdown(f"**{stat_table_title}**")
      stat_table = defect_sums[[
          t["col_defect"],
          t["col_count"],
          t["col_s_defect"],
          t["col_s_in"],
          t["col_cum"],
      ]].copy()
      st.dataframe(
          stat_table.style.format({
              t["col_count"]: "{:,.1f}",
              t["col_s_defect"]: "{:.2f}%",
              t["col_s_in"]: "{:.2f}%",
              t["col_cum"]: "{:.2f}%",
          }),
          use_container_width=True,
          hide_index=True,
      )

  st.markdown("---")

  # 单项不良变化推移图
  defect_trend_section_title = title_input(
      f"{prefix}{t['defect_trend_header']}",
      f"v1_defect_trend_section_title_{prefix}",
  )
  st.subheader(defect_trend_section_title)

  if current_active_defects and "TestDate" in display_df.columns and len(display_df) > 0:
    ctrl_col1, ctrl_col2, ctrl_col3 = st.columns([1.1, 1.3, 1.1])
    with ctrl_col1:
      selected_defect = st.selectbox(
          t["def_sel"], current_active_defects, index=0, key="main_defect_selector"
      )
    with ctrl_col2:
      defect_view_mode = st.radio(
          t["def_view"],
          [t["view_daily"], t["view_roll"]],
          horizontal=True,
          key="main_view_mode_radio",
      )
    with ctrl_col3:
      defect_metric_mode = st.radio(
          t["def_metric"],
          [t["m_count"], t["m_rate"]],
          horizontal=True,
          key="main_metric_mode_radio",
      )

    defect_trend_df = (
        display_df.dropna(subset=["TestDate"]).sort_values("TestDate").copy()
    )
    is_rate_mode = t["m_rate"] in defect_metric_mode
    is_roll_mode = t["view_roll"] in defect_view_mode

    if is_roll_mode:
      all_defect_machines = (
          sorted(
              defect_trend_df["MachineName"].dropna().astype(str).unique().tolist()
          )
          if "MachineName" in defect_trend_df.columns
          else []
      )
      if all_defect_machines:
        selected_defect_machines = st.multiselect(
            t["defect_machine_filter_label"],
            options=all_defect_machines,
            default=all_defect_machines,
            key="defect_machine_multiselect",
        )
        if selected_defect_machines:
          defect_trend_df = defect_trend_df[
              defect_trend_df["MachineName"]
              .astype(str)
              .isin(selected_defect_machines)
          ]

    if not defect_trend_df.empty:
      dynamic_input_key_suffix = f"{prefix}_{selected_defect}_{is_roll_mode}_{is_rate_mode}_{len(defect_trend_df)}_{shift_start_hour}"
      default_single_def_title = (
          t["single_def_rate_fmt"].format(
              prefix=prefix, defect=selected_defect
          )
          if is_rate_mode
          else t["single_def_qty_fmt"].format(
              prefix=prefix, defect=selected_defect
          )
      )
      single_defect_chart_title = title_input(
          default_single_def_title,
          f"v1_single_def_title_{dynamic_input_key_suffix}",
      )
      single_def_mode = render_ppt_mode_selector(
          f"ppt_mode_single_def_{dynamic_input_key_suffix}",
          lang=curr_lang,
          default_mode="full",
      )

      if not is_roll_mode:
        if "ShiftDayStr" not in defect_trend_df.columns:
          defect_trend_df = add_shift_day_column(defect_trend_df, shift_start_hour)
        daily_defect_agg = (
            defect_trend_df.groupby("ShiftDayStr", as_index=False)
            .agg({selected_defect: "sum", "INQty": "sum"})
            .sort_values("ShiftDayStr")
        )

        daily_defect_agg["DefectRatePercent"] = np.where(
            daily_defect_agg["INQty"] > 0,
            (daily_defect_agg[selected_defect] / daily_defect_agg["INQty"])
            * 100.0,
            0.0,
        )

        y_col = "DefectRatePercent" if is_rate_mode else selected_defect
        y_axis_title = (
            f"{selected_defect} (%)"
            if is_rate_mode
            else f"{selected_defect} (Qty)"
        )

        raw_series = daily_defect_agg[y_col].dropna()
        auto_max = float(raw_series.max()) if not raw_series.empty else 1.0
        target_defect_val = 0.0

        if is_rate_mode:
          init_mean = raw_series.mean()
          init_std = raw_series.std()
          upper_bound = init_mean + 3.0 * (
              init_std if not np.isnan(init_std) else 0.0
          )
          robust_series = raw_series[raw_series <= upper_bound]
          if robust_series.empty:
            robust_series = raw_series

          r_mean = robust_series.mean()
          r_std = robust_series.std()
          if r_mean < 1.0:
            sigma_default = max(
                0.01,
                r_mean + 0.5 * (r_std if not np.isnan(r_std) else 0.1),
            )
          else:
            sigma_default = max(
                0.0, r_mean - 1.0 * (r_std if not np.isnan(r_std) else 0.0)
            )

          auto_max = max(sigma_default * 1.5, auto_max * 1.25)
          locked_val = LOCKED_DEFECT_TARGETS.get(selected_defect, None)

          adj_col1, adj_col2 = st.columns([1, 1])
          with adj_col1:
            if locked_val is not None:
              st.info(f"🔒 Target Locked: {locked_val}%")
              target_defect_val = locked_val
            else:
              target_defect_val = st.number_input(
                  t["def_target_label"],
                  min_value=0.0,
                  max_value=float(max(100.0, auto_max * 2.0)),
                  value=float(round(sigma_default, 2)),
                  key=f"target_input_main_{dynamic_input_key_suffix}",
                  step=0.01,
              )
          with adj_col2:
            custom_defect_ymax = st.number_input(
                t["y_max_label"],
                min_value=0.01,
                max_value=float(max(1000.0, auto_max * 10.0)),
                value=float(max(auto_max, target_defect_val * 1.2)),
                key=f"ymax_input_main_{dynamic_input_key_suffix}",
                step=0.1,
            )
        else:
          custom_defect_ymax = st.number_input(
              t["y_max_label"],
              min_value=1.0,
              max_value=float(max(100000.0, auto_max * 10.0)),
              value=float(max(10.0, auto_max * 1.2)),
              key=f"ymax_input_main_qty_{dynamic_input_key_suffix}",
              step=10.0,
          )

        fig_def = px.line(daily_defect_agg, x="ShiftDayStr", y=y_col, markers=True)
        fig_def.update_traces(
            line=dict(color=palette["line"], width=2.5),
            marker=dict(color=palette["bar1"], size=8),
            cliponaxis=False,
        )
        if is_rate_mode:
          target_label_def = (
              f"Target: {target_defect_val}%"
              if curr_lang == "en"
              else f"目标线: {target_defect_val}%"
          )
          fig_def.add_hline(
              y=target_defect_val,
              line_dash="dash",
              line_color=palette["target_line"],
              annotation_text=target_label_def,
              annotation_position="top left",
          )
        fig_def.update_layout(
            title=dict(text=single_defect_chart_title, x=0.5, xanchor="center"),
            xaxis=dict(title="", type="category", tickangle=-35),
            yaxis=dict(
                title=y_axis_title,
                range=compute_smart_zero_padded_range(custom_defect_ymax),
                zeroline=True,
            ),
            dragmode="pan",
        )
        render_scaled_plotly_chart(
            fig=fig_def,
            mode_cfg=single_def_mode,
            base_height=460,
            base_margin_b=85,
            base_margin_t=55,
            base_margin_l=55,
            base_margin_r=55,
            has_angled_x=True,
            has_bottom_legend=False,
            chart_key=f"chart_def_daily_{dynamic_input_key_suffix}_{selected_palette_name}",
        )

      else:
        roll_df = defect_trend_df.copy()
        roll_df["DefectRatePercent"] = np.where(
            roll_df["INQty"] > 0,
            (roll_df[selected_defect] / roll_df["INQty"]) * 100.0,
            0.0,
        )
        y_col = "DefectRatePercent" if is_rate_mode else selected_defect
        y_axis_title = (
            f"{selected_defect} (%)"
            if is_rate_mode
            else f"{selected_defect} (Qty)"
        )

        raw_series = roll_df[y_col].dropna()
        auto_max = float(raw_series.max()) if not raw_series.empty else 1.0
        target_defect_val = 0.0

        if is_rate_mode:
          init_mean = raw_series.mean()
          init_std = raw_series.std()
          upper_bound = init_mean + 3.0 * (
              init_std if not np.isnan(init_std) else 0.0
          )
          robust_series = raw_series[raw_series <= upper_bound]
          if robust_series.empty:
            robust_series = raw_series

          r_mean = robust_series.mean()
          r_std = robust_series.std()
          if r_mean < 1.0:
            sigma_default = max(
                0.01,
                r_mean + 0.5 * (r_std if not np.isnan(r_std) else 0.1),
            )
          else:
            sigma_default = max(
                0.0, r_mean - 1.0 * (r_std if not np.isnan(r_std) else 0.0)
            )

          auto_max = max(sigma_default * 1.5, auto_max * 1.25)
          locked_val = LOCKED_DEFECT_TARGETS.get(selected_defect, None)

          adj_col1, adj_col2 = st.columns([1, 1])
          with adj_col1:
            if locked_val is not None:
              st.info(f"🔒 Target Locked: {locked_val}%")
              target_defect_val = locked_val
            else:
              target_defect_val = st.number_input(
                  t["def_target_label"],
                  min_value=0.0,
                  max_value=float(max(100.0, auto_max * 2.0)),
                  value=float(round(sigma_default, 2)),
                  key=f"target_input_roll_{dynamic_input_key_suffix}",
                  step=0.01,
              )
          with adj_col2:
            custom_defect_ymax = st.number_input(
                t["y_max_label"],
                min_value=0.01,
                max_value=float(max(1000.0, auto_max * 10.0)),
                value=float(max(auto_max, target_defect_val * 1.2)),
                key=f"ymax_input_roll_{dynamic_input_key_suffix}",
                step=0.1,
            )
        else:
          custom_defect_ymax = st.number_input(
              t["y_max_label"],
              min_value=1.0,
              max_value=float(max(100000.0, auto_max * 10.0)),
              value=float(max(10.0, auto_max * 1.2)),
              key=f"ymax_input_roll_qty_{dynamic_input_key_suffix}",
              step=10.0,
          )

        fig_def = px.line(
            roll_df,
            x="TestDate",
            y=y_col,
            color="MachineName" if "MachineName" in roll_df.columns else None,
            markers=True,
        )
        fig_def.update_traces(cliponaxis=False)
        if is_rate_mode:
          target_label_def = (
              f"Target: {target_defect_val}%"
              if curr_lang == "en"
              else f"目标线: {target_defect_val}%"
          )
          fig_def.add_hline(
              y=target_defect_val,
              line_dash="dash",
              line_color=palette["target_line"],
              annotation_text=target_label_def,
              annotation_position="top left",
          )
        fig_def.update_layout(
            title=dict(text=single_defect_chart_title, x=0.5, xanchor="center"),
            xaxis=dict(title=t["x_time"]),
            yaxis=dict(
                title=y_axis_title,
                range=compute_smart_zero_padded_range(custom_defect_ymax),
                zeroline=True,
            ),
            legend=EXCEL_BOTTOM_LEGEND,
            dragmode="pan",
        )
        render_scaled_plotly_chart(
            fig=fig_def,
            mode_cfg=single_def_mode,
            base_height=480,
            base_margin_b=130,
            base_margin_t=55,
            base_margin_l=55,
            base_margin_r=55,
            legend_y=-0.30,
            has_angled_x=False,
            has_bottom_legend=True,
            chart_key=f"chart_def_roll_{dynamic_input_key_suffix}_{selected_palette_name}",
        )

  st.markdown("---")

  # 单项不良责任归属快速对比
  rank_section_title = title_input(
      f"{prefix}{t['defect_multi_header']}",
      f"v1_rank_section_title_{prefix}",
  )
  st.subheader(rank_section_title)
  if current_active_defects and len(display_df) > 0:
    rank_col1, rank_col2 = st.columns([1.5, 1.5])
    with rank_col1:
      rank_selected_defect = st.selectbox(
          t["rank_sel_def"], current_active_defects, key="rank_def_sel"
      )
    with rank_col2:
      rank_dimension_option = st.selectbox(
          t["rank_sel_dim"],
          [t["dim_machine"], t["dim_person"]],
          key="rank_dim_sel",
      )

    is_machine_dim = t["dim_machine"] in rank_dimension_option
    dim_field = "MachineName" if is_machine_dim else "PersonName"
    dim_short = (
        t["dim_machine_short"] if is_machine_dim else t["dim_person_short"]
    )
    if dim_field in display_df.columns:
      rank_df = display_df.groupby(dim_field, as_index=False).agg(
          {rank_selected_defect: "sum", "INQty": "sum"}
      )
      total_defect_sum = rank_df[rank_selected_defect].sum()
      rank_df["SharePercent"] = np.where(
          total_defect_sum > 0,
          (rank_df[rank_selected_defect] / total_defect_sum) * 100.0,
          0.0,
      )
      rank_df = rank_df.sort_values(rank_selected_defect, ascending=True)

      default_rank_title = t["rank_title_fmt"].format(
          prefix=prefix, defect=rank_selected_defect, dim_short=dim_short
      )
      chart_title_text = title_input(
          default_rank_title,
          f"v1_rank_chart_title_{prefix}_{rank_selected_defect}_{dim_field}",
      )
      rank_mode = render_ppt_mode_selector(
          f"ppt_mode_rank_{prefix}_{rank_selected_defect}_{dim_field}",
          lang=curr_lang,
          default_mode="full",
      )

      fig_rank = px.bar(
          rank_df,
          x=rank_selected_defect,
          y=dim_field,
          orientation="h",
          text=rank_df.apply(
              lambda row: (
                  f"{row[rank_selected_defect]:,.1f} ({row['SharePercent']:.1f}%)"
              ),
              axis=1,
          ),
          color=rank_selected_defect,
          color_continuous_scale=palette["h_scale"],
      )
      fig_rank.update_traces(textposition="outside", cliponaxis=False)
      fig_rank.update_layout(
          title=dict(text=chart_title_text, x=0.5, xanchor="center"),
          xaxis=dict(
              title=t["rank_xaxis"],
              range=[0, max(1.0, rank_df[rank_selected_defect].max() * 1.32)],
          ),
          yaxis=dict(title=dim_field),
          coloraxis_showscale=False,
          dragmode="pan",
      )
      render_scaled_plotly_chart(
          fig=fig_rank,
          mode_cfg=rank_mode,
          base_height=420,
          base_margin_b=45,
          base_margin_t=55,
          base_margin_l=55,
          base_margin_r=65,
          has_angled_x=False,
          has_bottom_legend=False,
          chart_key=f"chart_rank_{prefix}_{rank_selected_defect}_{dim_field}_{selected_palette_name}",
      )
    else:
      st.warning(f"⚠️ Column **{dim_field}** not found.")

  st.markdown("---")

  # 良率推移趋势专区
  yield_section_title = title_input(
      f"{prefix}{t['yield_trend_header']}",
      f"v1_yield_section_title_{prefix}",
  )
  st.subheader(yield_section_title)
  st.markdown(f"**{t['target_header']}**")
  target_col1, target_col2 = st.columns(2, gap="large")
  with target_col1:
    target_fpy_machine = st.slider(
        t["t_machine"], 60.0, 100.0, 99.0, 0.1, key="slider_fpy_machine"
    )
  with target_col2:
    target_fpy_date = st.slider(
        t["t_date"], 60.0, 100.0, 99.0, 0.1, key="slider_fpy_date"
    )

  st.markdown("<br>", unsafe_allow_html=True)

  if "TestDate" in display_df.columns and has_fpy and len(display_df) > 0:
    trend_raw_df = display_df.dropna(subset=["TestDate", "FPY"]).sort_values(
        "TestDate"
    )
    if not trend_raw_df.empty:
      daily_df = trend_raw_df.copy()
      if "ShiftDayStr" not in daily_df.columns:
        daily_df = add_shift_day_column(daily_df, shift_start_hour)
      daily_agg = (
          daily_df.groupby("ShiftDayStr", as_index=False)
          .agg(FPY=("FPY", "mean"), INQty=("INQty", "sum"), OutQty=("OutQty", "sum"))
          .sort_values("ShiftDayStr")
      )

      combined_fpy_series = pd.concat(
          [trend_raw_df["FPY"], daily_agg["FPY"]], ignore_index=True
      )
      auto_fpy_min = compute_smart_fpy_min(combined_fpy_series)
      smart_key_sig = f"{prefix}_{len(trend_raw_df)}_{round(auto_fpy_min, 1)}_{shift_start_hour}"

      y_range_col1, _ = st.columns([1, 3])
      with y_range_col1:
        custom_fpy_min = st.number_input(
            t["y_min_label"],
            min_value=0.0,
            max_value=99.0,
            value=auto_fpy_min,
            step=1.0,
            key=f"yield_min_input_main_{smart_key_sig}",
        )

      default_machine_trend_title = t["t_m_trend_fmt"].format(prefix=prefix)
      machine_trend_title = title_input(
          default_machine_trend_title, f"v1_machine_trend_title_{prefix}"
      )
      m_trend_mode = render_ppt_mode_selector(
          f"ppt_mode_m_trend_{prefix}", lang=curr_lang, default_mode="full"
      )

      all_machines = (
          sorted(
              trend_raw_df["MachineName"].dropna().astype(str).unique().tolist()
          )
          if "MachineName" in trend_raw_df.columns
          else []
      )
      if all_machines:
        selected_machines = st.multiselect(
            t["machine_filter_label"],
            options=all_machines,
            default=all_machines,
            key="trend_machine_multiselect",
        )
        filtered_trend_df = (
            trend_raw_df[
                trend_raw_df["MachineName"].astype(str).isin(selected_machines)
            ]
            if selected_machines
            else trend_raw_df
        )
      else:
        filtered_trend_df = trend_raw_df

      active_fpy_min = (
          min(custom_fpy_min, compute_smart_fpy_min(filtered_trend_df["FPY"]))
          if not filtered_trend_df.empty
          else custom_fpy_min
      )

      hover_data_cols = (
          ["BatchNo"] if "BatchNo" in filtered_trend_df.columns else []
      )
      fig_machine_trend = px.line(
          filtered_trend_df,
          x="TestDate",
          y="FPY",
          color="MachineName"
          if "MachineName" in filtered_trend_df.columns
          else None,
          markers=True,
          hover_data=hover_data_cols,
      )
      fig_machine_trend.update_traces(cliponaxis=False)
      fig_machine_trend.add_hline(
          y=target_fpy_machine,
          line_dash="dash",
          line_color=palette["target_line"],
          annotation_text=f"Target: {target_fpy_machine}%",
          annotation_position="top left",
      )
      fig_machine_trend.update_layout(
          title=dict(text=machine_trend_title, x=0.5, xanchor="center"),
          xaxis=dict(title=t["x_time"]),
          yaxis=dict(title=t["y_roll_fpy"], range=[active_fpy_min, 100.8]),
          legend=EXCEL_BOTTOM_LEGEND,
          dragmode="pan",
      )
      render_scaled_plotly_chart(
          fig=fig_machine_trend,
          mode_cfg=m_trend_mode,
          base_height=470,
          base_margin_b=130,
          base_margin_t=55,
          base_margin_l=55,
          base_margin_r=55,
          legend_y=-0.30,
          has_angled_x=False,
          has_bottom_legend=True,
          chart_key=f"chart_m_trend_{prefix}_{selected_palette_name}",
      )

      st.markdown("<br>", unsafe_allow_html=True)
      default_daily_trend_title = t["t_d_trend_fmt"].format(prefix=prefix)
      daily_trend_title = title_input(
          default_daily_trend_title, f"v1_daily_trend_title_{prefix}"
      )
      d_trend_mode = render_ppt_mode_selector(
          f"ppt_mode_d_trend_{prefix}", lang=curr_lang, default_mode="top_banner"
      )

      daily_fpy_min = min(
          custom_fpy_min, compute_smart_fpy_min(daily_agg["FPY"])
      )

      fig_date_combo = go.Figure()
      fig_date_combo.add_trace(
          go.Bar(
              x=daily_agg["ShiftDayStr"],
              y=daily_agg["INQty"],
              name=t["legend_in"],
              marker_color=palette["bar1"],
              yaxis="y",
              offsetgroup=0,
          )
      )
      fig_date_combo.add_trace(
          go.Bar(
              x=daily_agg["ShiftDayStr"],
              y=daily_agg["OutQty"],
              name=t["legend_out"],
              marker_color=palette["bar2"],
              yaxis="y",
              offsetgroup=1,
          )
      )
      fig_date_combo.add_trace(
          go.Scatter(
              x=daily_agg["ShiftDayStr"],
              y=daily_agg["FPY"],
              name=t["legend_fpy"],
              mode="lines+markers+text",
              marker=dict(color=palette["line"], size=8),
              line=dict(color=palette["line"], width=3),
              text=daily_agg["FPY"].apply(lambda v: f"{v:.2f}%"),
              textposition="top center",
              cliponaxis=False,
              yaxis="y2",
          )
      )
      fig_date_combo.add_shape(
          type="line",
          xref="paper",
          x0=0,
          x1=1,
          yref="y2",
          y0=target_fpy_date,
          y1=target_fpy_date,
          line=dict(color=palette["target_line"], width=2, dash="dash"),
      )
      fig_date_combo.add_annotation(
          xref="paper",
          x=0.01,
          yref="y2",
          y=target_fpy_date,
          text=f"Target: {target_fpy_date}%",
          showarrow=False,
          yshift=10,
          font=dict(color=palette["target_line"], size=12),
      )

      max_qty_bar = (
          max(daily_agg["INQty"].max(), daily_agg["OutQty"].max())
          if not daily_agg.empty
          else 10
      )
      fig_date_combo.update_layout(
          title=dict(text=daily_trend_title, x=0.5, xanchor="center"),
          barmode="group",
          xaxis=dict(
              title="",
              type="category",
              tickmode="array",
              tickvals=daily_agg["ShiftDayStr"].tolist(),
              ticktext=daily_agg["ShiftDayStr"].tolist(),
              tickangle=-35,
              tickfont=dict(size=11),
          ),
          yaxis=dict(
              title=t["y_qty_axis"],
              range=[0, max(10, max_qty_bar * 1.28)],
              showgrid=True,
          ),
          yaxis2=dict(
              title=t["y_daily_fpy"],
              overlaying="y",
              side="right",
              range=[daily_fpy_min, 101.2],
              showgrid=False,
          ),
          legend=dict(
              orientation="h", yanchor="top", y=-0.30, xanchor="center", x=0.5
          ),
          dragmode="pan",
      )
      render_scaled_plotly_chart(
          fig=fig_date_combo,
          mode_cfg=d_trend_mode,
          base_height=540,
          base_margin_b=135,
          base_margin_t=60,
          base_margin_l=55,
          base_margin_r=55,
          legend_y=-0.30,
          has_angled_x=True,
          has_bottom_legend=True,
          chart_key=f"chart_d_combo_{prefix}_{selected_palette_name}",
      )

  st.markdown("---")
  default_detail_title = t["table_detail_fmt"].format(prefix=prefix)
  detail_table_title = title_input(
      default_detail_title, f"v1_detail_table_title_{prefix}"
  )
  st.subheader(detail_table_title)

  output_buffer = io.BytesIO()
  with pd.ExcelWriter(output_buffer, engine="openpyxl") as writer:
    summary_kpi_data = pd.DataFrame({
        "Section / Chart Title": [
            pareto_section_title,
            pareto_chart_title,
            share_chart_title,
            stat_table_title,
            detail_table_title,
        ],
        "Palette": [selected_palette_name] * 5,
        "Total Batches": [len(display_df)] * 5,
        "Total Input Qty": [total_in_qty] * 5,
        "Total Output Qty": [total_out_qty] * 5,
        "Total Scrap Qty": [total_scrap_qty] * 5,
        "Average Roll Yield FPY": [
            f"{avg_fpy:.2f}%" if has_fpy else f"{overall_yield:.2f}%"
        ]
        * 5,
    })
    summary_kpi_data.to_excel(
        writer, sheet_name="Dashboard Summary", index=False, startrow=0
    )
    if not global_defect_sums.empty:
      start_row_pareto = len(summary_kpi_data) + 3
      pd.DataFrame([[f"=== {pareto_chart_title} ==="]]).to_excel(
          writer,
          sheet_name="Dashboard Summary",
          index=False,
          header=False,
          startrow=start_row_pareto - 1,
      )
      global_defect_sums.to_excel(
          writer,
          sheet_name="Dashboard Summary",
          index=False,
          startrow=start_row_pareto,
      )
    display_df.to_excel(
        writer, sheet_name="Raw Data (Filtered)", index=False
    )

  output_buffer.seek(0)
  _ = load_workbook(output_buffer)
  excel_data = output_buffer.getvalue()

  _, export_col2 = st.columns([3, 1])
  with export_col2:
    st.download_button(
        label=t["btn_export"],
        data=excel_data,
        file_name="Tenpower_Electrode_Full_Chart_Report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

  st.dataframe(
      display_df.style.format({"FPY": "{:.2f}%"} if has_fpy else {}, na_rep="-"),
      use_container_width=True,
  )

  st.markdown("---")
  st.markdown("### 📋 MES 数据智能校验与分流处理明细反馈")
  tab_det1, tab_det2 = st.tabs([
      f"🛠️ 涂布工序自动修正明细 ({len(coating_fixed_df)} 条)",
      f"🚀 分切来料多(too much)保留放行明细 ({len(preserved_too_much_df)} 条)",
  ])
  with tab_det1:
    if not coating_fixed_df.empty:
      st.info("以下涂布工序批次因产出大于投入已被系统自动化逻辑安全修正：")
      st.dataframe(
          coating_fixed_df[[
              c
              for c in [
                  "BatchNo",
                  "MasterLotNo",
                  "ProcessName",
                  "MachineName",
                  "INQty",
                  "OutQty",
                  "ScrapQty",
                  "TestDate",
              ]
              if c in coating_fixed_df.columns
          ]],
          use_container_width=True,
          hide_index=True,
      )
    else:
      st.success("无涂布工序自动修正记录。")
  with tab_det2:
    if not preserved_too_much_df.empty:
      st.info("以下分切工序批次因包含 too much 保留原数据执行：")
      st.dataframe(
          preserved_too_much_df[[
              c
              for c in [
                  "BatchNo",
                  "MasterLotNo",
                  "ProcessName",
                  "MachineName",
                  "INQty",
                  "OutQty",
                  "ScrapQty",
                  "TestDate",
              ]
              if c in preserved_too_much_df.columns
          ]],
          use_container_width=True,
          hide_index=True,
      )
    else:
      st.success("无分切来料多保留放行记录。")


# ==============================================================================
# 🔵 模式二：周期性双文件对比分析 (v2.0 升级版)
# ==============================================================================
elif system_mode == t["mode_v2"]:
  st.sidebar.header("📁 双周期数据源导入 (v2.0)")
  st.sidebar.markdown(
      "请分别上传**上周/基准期文件**与**本周/对比期文件**（格式如"
      " `MesResume_DoMethod-W10.xlsx`）："
  )

  file_prev = st.sidebar.file_uploader(
      "📥 上周 / 基准期文件 (e.g., MesResume_DoMethod-W10.xlsx)",
      type=["xlsx", "xls", "csv"],
      key="file_prev",
  )
  file_curr = st.sidebar.file_uploader(
      "📥 本周 / 对比期文件 (e.g., MesResume_DoMethod-W11.xlsx)",
      type=["xlsx", "xls", "csv"],
      key="file_curr",
  )

  if file_prev is None or file_curr is None:
    st.info(
        "👈 请在左侧边栏同时上传 **上周（基准期）** 与 **本周（对比期）** 两个"
        " MES 数据文件（支持 MesResume_DoMethod-Wxx 格式），以启动周期双文件对比功能。"
    )
    st.stop()

  raw_df_prev = load_uploaded_file(file_prev)
  raw_df_curr = load_uploaded_file(file_curr)

  if raw_df_prev is None or raw_df_curr is None:
    st.stop()

  label_prev = extract_week_label(file_prev.name)
  label_curr = extract_week_label(file_curr.name)

  df_prev, coat_fix_prev, pres_toomuch_prev, _, _ = (
      process_and_clean_dataframe(raw_df_prev)
  )
  df_curr, coat_fix_curr, pres_toomuch_curr, _, _ = (
      process_and_clean_dataframe(raw_df_curr)
  )

  prefix_v2 = extract_product_polarity_prefix(
      df_curr, "zh"
  ) or extract_product_polarity_prefix(df_prev, "zh")
  comp_board_title = title_input(
      f"{prefix_v2}双周质量对比看板（{label_prev} vs {label_curr}）",
      f"v2_board_title_{prefix_v2}",
  )
  st.subheader(comp_board_title)
  st.markdown("---")

  total_cleaned_prev = len(coat_fix_prev) + len(pres_toomuch_prev)
  total_cleaned_curr = len(coat_fix_curr) + len(pres_toomuch_curr)

  if total_cleaned_prev > 0 or total_cleaned_curr > 0:
    st.warning(
        f"⚠️ **双周期数据清洗与校验提示**：上周文件清洗放行 **{total_cleaned_prev}**"
        f" 条；本周文件清洗放行 **{total_cleaned_curr}** 条。详见底部明细。"
    )

  exclude_keywords = [
      "lotno",
      "batch",
      "person",
      "machine",
      "date",
      "class",
      "product",
      "process",
      "qty",
      "fpy",
      "scrap",
  ]

  def get_defect_summary(df_target):
    in_qty = (
        df_target["INQty"].sum() if "INQty" in df_target.columns else 1.0
    )
    defect_cols = []
    for col in df_target.columns:
      if not any(kw in col.lower() for kw in exclude_keywords):
        conv = pd.to_numeric(df_target[col], errors="coerce")
        if conv.notna().sum() > 0:
          df_target[col] = conv.fillna(0)
          defect_cols.append(col)

    if not defect_cols:
      return pd.DataFrame(), in_qty

    sums = df_target[defect_cols].sum().reset_index()
    sums.columns = ["DefectItem", "DefectQty"]
    sums = (
        sums[sums["DefectQty"] > 0]
        .sort_values("DefectQty", ascending=False)
        .reset_index(drop=True)
    )
    total_def = sums["DefectQty"].sum() if not sums.empty else 1.0
    sums["DefectShare"] = (sums["DefectQty"] / total_def) * 100.0
    sums["CumShare"] = sums["DefectShare"].cumsum()
    sums["LossRate"] = (sums["DefectQty"] / in_qty) * 100.0
    return sums, in_qty

  summary_prev, _ = get_defect_summary(df_prev)
  summary_curr, _ = get_defect_summary(df_curr)

  merged_comp = pd.merge(
      summary_curr[
          ["DefectItem", "DefectQty", "DefectShare", "LossRate", "CumShare"]
      ],
      summary_prev[["DefectItem", "DefectQty", "DefectShare", "LossRate"]],
      on="DefectItem",
      how="outer",
      suffixes=("_Curr", "_Prev"),
  ).fillna(0)

  merged_comp = merged_comp.sort_values(
      by="DefectQty_Curr", ascending=False
  ).reset_index(drop=True)

  comp_chart_title = title_input(
      f"{prefix_v2}工序不良损失率周环比帕累托对比图",
      f"v2_comp_chart_title_{prefix_v2}",
  )
  comp_mode = render_ppt_mode_selector(
      f"ppt_mode_v2_comp_{prefix_v2}", lang=curr_lang, default_mode="full"
  )
  st.info(
      "💡 **小贴士**：若两周数值接近导致顶部文字重叠，您可以点击图表下方图例中的"
      " **【上周】** 或 **【本周】** 来临时隐藏其中一周，鼠标悬停在图表右上角即可使用放大平移工具！"
  )

  fig_comp_pareto = go.Figure()

  fig_comp_pareto.add_trace(
      go.Bar(
          x=merged_comp["DefectItem"],
          y=merged_comp["LossRate_Curr"],
          name=f"本周: {label_curr} (Loss Rate %)",
          marker_color=palette["bar1"],
          text=merged_comp["LossRate_Curr"].apply(
              lambda v: f"{v:.2f}%" if v > 0 else ""
          ),
          textposition="outside",
          cliponaxis=False,
          yaxis="y",
      )
  )

  fig_comp_pareto.add_trace(
      go.Bar(
          x=merged_comp["DefectItem"],
          y=merged_comp["LossRate_Prev"],
          name=f"上周: {label_prev} (Loss Rate %)",
          marker=dict(
              color="rgba(0,0,0,0)",
              line=dict(color=palette["target_line"], width=2.5),
          ),
          text=merged_comp["LossRate_Prev"].apply(
              lambda v: f"{v:.2f}%" if v > 0 else ""
          ),
          textposition="outside",
          cliponaxis=False,
          yaxis="y",
      )
  )

  fig_comp_pareto.add_trace(
      go.Scatter(
          x=merged_comp["DefectItem"],
          y=merged_comp["CumShare"],
          name="本周累积占比 (%)",
          mode="lines+markers+text",
          marker=dict(color=palette["line"], size=8),
          line=dict(color=palette["line"], width=2.5),
          text=merged_comp["CumShare"].apply(
              lambda v: f"{v:.0f}%" if v > 0 else ""
          ),
          textposition="top center",
          cliponaxis=False,
          yaxis="y2",
      )
  )

  max_loss = (
      max(merged_comp["LossRate_Curr"].max(), merged_comp["LossRate_Prev"].max())
      if not merged_comp.empty
      else 1.0
  )

  fig_comp_pareto.update_layout(
      title=dict(text=comp_chart_title, x=0.5, xanchor="center"),
      barmode="overlay",
      xaxis=dict(tickangle=-25),
      yaxis=dict(
          title="Input Loss Rate (%)", range=[0, max(0.5, max_loss * 1.35)]
      ),
      yaxis2=dict(
          title="Cumulative Share (%)",
          overlaying="y",
          side="right",
          range=[0, 118],
          showgrid=False,
      ),
      legend=dict(
          orientation="h", yanchor="top", y=-0.30, xanchor="center", x=0.5
      ),
      dragmode="pan",
  )
  render_scaled_plotly_chart(
      fig=fig_comp_pareto,
      mode_cfg=comp_mode,
      base_height=580,
      base_margin_b=160,
      base_margin_t=65,
      base_margin_l=55,
      base_margin_r=55,
      legend_y=-0.30,
      has_angled_x=True,
      has_bottom_legend=True,
      chart_key=f"chart_v2_comp_{prefix_v2}_{selected_palette_name}",
  )

  comp_table_title = title_input(
      f"{prefix_v2}工序不良数量与损失率周环比明细表",
      f"v2_comp_table_title_{prefix_v2}",
  )
  st.markdown(f"### 📋 {comp_table_title}")
  display_comp_table = merged_comp[[
      "DefectItem",
      "DefectQty_Prev",
      "LossRate_Prev",
      "DefectQty_Curr",
      "LossRate_Curr",
  ]].copy()
  display_comp_table.columns = [
      "不良项目",
      "上周不良数",
      "上周损失率 (%)",
      "本周不良数",
      "本周损失率 (%)",
  ]
  display_comp_table["环比数量差 (本周-上周)"] = (
      display_comp_table["本周不良数"] - display_comp_table["上周不良数"]
  )

  st.dataframe(
      display_comp_table.style.format({
          "上周不良数": "{:,.1f}",
          "上周损失率 (%)": "{:.2f}%",
          "本周不良数": "{:,.1f}",
          "本周损失率 (%)": "{:.2f}%",
          "环比数量差 (本周-上周)": "{:+,.1f}",
      }),
      use_container_width=True,
      hide_index=True,
  )

  st.markdown("---")
  clean_detail_title = title_input(
      f"{prefix_v2}双周期 MES 数据智能校验与清洗明细表",
      f"v2_clean_detail_title_{prefix_v2}",
  )
  st.markdown(f"### 📋 {clean_detail_title}")

  comp_tab1, comp_tab2 = st.tabs([
      f"🛠️ 涂布工序自动修正明细 (上周: {len(coat_fix_prev)}条 | 本周:"
      f" {len(coat_fix_curr)}条)",
      "🚀 分切来料多(too much)保留放行明细 (上周:"
      f" {len(pres_toomuch_prev)}条 | 本周: {len(pres_toomuch_curr)}条)",
  ])

  with comp_tab1:
    col_p1, col_c1 = st.columns(2)
    with col_p1:
      st.markdown(f"**【{label_prev} - 涂布修正明细】**")
      if not coat_fix_prev.empty:
        cols_c = [
            c
            for c in [
                "BatchNo",
                "MasterLotNo",
                "ProcessName",
                "MachineName",
                "INQty",
                "OutQty",
                "ScrapQty",
                "TestDate",
            ]
            if c in coat_fix_prev.columns
        ]
        st.dataframe(
            coat_fix_prev[cols_c], use_container_width=True, hide_index=True
        )
      else:
        st.success("上周无涂布修正记录。")
    with col_c1:
      st.markdown(f"**【{label_curr} - 涂布修正明细】**")
      if not coat_fix_curr.empty:
        cols_c = [
            c
            for c in [
                "BatchNo",
                "MasterLotNo",
                "ProcessName",
                "MachineName",
                "INQty",
                "OutQty",
                "ScrapQty",
                "TestDate",
            ]
            if c in coat_fix_curr.columns
        ]
        st.dataframe(
            coat_fix_curr[cols_c], use_container_width=True, hide_index=True
        )
      else:
        st.success("本周无涂布修正记录。")

  with comp_tab2:
    col_p2, col_c2 = st.columns(2)
    with col_p2:
      st.markdown(f"**【{label_prev} - 来料多保留放行明细】**")
      if not pres_toomuch_prev.empty:
        cols_p = [
            c
            for c in [
                "BatchNo",
                "MasterLotNo",
                "ProcessName",
                "MachineName",
                "INQty",
                "OutQty",
                "ScrapQty",
                "TestDate",
            ]
            if c in pres_toomuch_prev.columns
        ]
        st.dataframe(
            pres_toomuch_prev[cols_p], use_container_width=True, hide_index=True
        )
      else:
        st.success("上周无来料多保留记录。")
    with col_c2:
      st.markdown(f"**【{label_curr} - 来料多保留放行明细】**")
      if not pres_toomuch_curr.empty:
        cols_p = [
            c
            for c in [
                "BatchNo",
                "MasterLotNo",
                "ProcessName",
                "MachineName",
                "INQty",
                "OutQty",
                "ScrapQty",
                "TestDate",
            ]
            if c in pres_toomuch_curr.columns
        ]
        st.dataframe(
            pres_toomuch_curr[cols_p], use_container_width=True, hide_index=True
        )
      else:
        st.success("本周无来料多保留记录。")