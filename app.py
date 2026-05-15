"""
2026Q2季度消耗与业绩分析仪表盘
核心维度：团队 + k框
"""
import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import os
from datetime import datetime, timedelta

# ── 页面配置 ──────────────────────────────────────────────
st.set_page_config(
    page_title="2026Q2 消耗与业绩仪表盘",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── 样式 ──────────────────────────────────────────────────
st.markdown("""
<style>
    .main-header {font-size: 2rem; font-weight: 700; margin-bottom: 0;}
    .kpi-card {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
        border-radius: 12px; padding: 20px; color: white; text-align: center;
    }
    .kpi-card.green {background: linear-gradient(135deg, #11998e 0%, #38ef7d 100%);}
    .kpi-card.orange {background: linear-gradient(135deg, #f12711 0%, #f5af19 100%);}
    .kpi-card.blue {background: linear-gradient(135deg, #2193b0 0%, #6dd5ed 100%);}
    .kpi-label {font-size: 0.85rem; opacity: 0.9; margin-bottom: 4px;}
    .kpi-value {font-size: 1.6rem; font-weight: 700;}
    .section-title {
        font-size: 1.25rem; font-weight: 600; padding: 8px 0;
        border-bottom: 3px solid #667eea; margin-bottom: 16px;
    }
    div[data-testid="stMetric"] {background: #f8f9fa; border-radius: 10px; padding: 10px;}
</style>
""", unsafe_allow_html=True)

# ── 数据加载 ──────────────────────────────────────────────
DATA_FILE = os.path.join(os.path.dirname(__file__), "data", "2026Q2季度消耗与业绩分析.xlsx")
DAILY_FILE = os.path.join(os.path.dirname(__file__), "data", "daily_data.csv")

@st.cache_data(ttl=300)
def load_base_data():
    """加载基础分析数据"""
    # Sheet1 - 时间进度
    s1 = pd.read_excel(DATA_FILE, sheet_name='Sheet1')
    date_val = pd.to_datetime(s1.iloc[0, 1])
    q_progress = s1.iloc[0, 1] if isinstance(s1.iloc[0, 1], (int, float)) else np.nan
    y_progress = s1.iloc[1, 1] if isinstance(s1.iloc[1, 1], (int, float)) else np.nan
    days_passed_q = s1.iloc[0, 6]
    days_remaining_q = s1.iloc[0, 8]
    days_passed_y = s1.iloc[0, 7]

    # Sheet2 - 消耗分类
    s2 = pd.read_excel(DATA_FILE, sheet_name='Sheet2', skiprows=1)
    s2.columns = ['团队','当前季度渠道消耗','当前季度自运营消耗','本季度渠道消耗占比',
                   '本季度直客消耗','本季度代运营消耗','本季度直客占比','QTD消耗',
                   'YTD消耗','风控违规数','k框']
    s2 = s2.dropna(subset=['团队']).reset_index(drop=True)
    # 分离合计行
    totals_s2 = s2[s2['团队'] == '合计'].copy()
    detail_s2 = s2[s2['团队'] != '合计'].copy()

    # Sheet3 - 区域业绩
    s3 = pd.read_excel(DATA_FILE, sheet_name='Sheet3', skiprows=1)
    s3.columns = ['区域','季度消耗目标','当前季度进度','季度目标完成率',
                   '当前日均','后续日均','昨日消耗','前日消耗','年度目标','年度进展','k框']
    s3 = s3.dropna(subset=['区域']).reset_index(drop=True)
    totals_s3 = s3[s3['区域'] == '总量'].copy()
    detail_s3 = s3[s3['区域'] != '总量'].copy()

    # Sheet4 - 行业分析 (去掉k框重复数据，只保留k4_frame作为主数据)
    s4 = pd.read_excel(DATA_FILE, sheet_name='Sheet4', skiprows=0)
    s4.columns = ['行业','QTD','当前季度日均','昨日有效客户数','单店消耗占比',
                   '年度合计','当前季度核心客户','核心客户QTD','核心客户日均','昨日消耗','k框']
    s4 = s4.dropna(subset=['行业']).reset_index(drop=True)

    # Sheet5 - 客户明细
    s5 = pd.read_excel(DATA_FILE, sheet_name='Sheet5', skiprows=1)
    s5.columns = ['k框','客户名称','二级行业','单店/全国','QTD','当前日均',
                   '昨日消耗','日耗波动','所属部门','销售标签','运营标签','前日消耗','区域']
    s5 = s5.dropna(subset=['客户名称']).reset_index(drop=True)

    # Sheet6 - 每日数据模板
    s6 = pd.read_excel(DATA_FILE, sheet_name='Sheet6', skiprows=1)
    s6.columns = ['团队','日期','消耗']
    s6 = s6.dropna(subset=['团队']).reset_index(drop=True)

    return {
        'date': date_val, 'q_progress': q_progress, 'y_progress': y_progress,
        'days_passed_q': days_passed_q, 'days_remaining_q': days_remaining_q,
        'days_passed_y': days_passed_y,
        's2_detail': detail_s2, 's2_totals': totals_s2,
        's3_detail': detail_s3, 's3_totals': totals_s3,
        's4': s4, 's5': s5, 's6': s6
    }

data = load_base_data()

# ── K框选项 ───────────────────────────────────────────────
K_FRAMES = ['k1_frame', 'k3_frame', 'k4_frame']
K_LABELS = {'k1_frame': 'K1框', 'k3_frame': 'K3框', 'k4_frame': 'K4框'}

# ── 侧边栏 ────────────────────────────────────────────────
with st.sidebar:
    st.image("https://img.icons8.com/fluency/96/combo-chart.png", width=60)
    st.markdown("## 📊 导航")

    page = st.radio("选择视图", [
        "🏠 总览仪表盘",
        "💰 消耗分析（团队×K框）",
        "📈 业绩分析（区域×K框）",
        "🏭 行业分析",
        "👤 客户明细",
        "📥 数据更新",
    ])

    st.markdown("---")
    st.markdown("### 🔍 全局筛选")
    selected_k = st.multiselect("K框", K_FRAMES, default=K_FRAMES, format_func=lambda x: K_LABELS[x])

    st.markdown("---")
    st.caption(f"数据日期: {data['date']:%Y-%m-%d}")
    st.caption(f"Q2进度: {data['q_progress']*100:.1f}% | 剩余 {int(data['days_remaining_q'])}天")

# ── 辅助函数 ──────────────────────────────────────────────
def fmt_num(v, precision=0):
    """格式化数字"""
    if pd.isna(v):
        return "-"
    if abs(v) >= 1e8:
        return f"{v/1e8:.{precision+1}f}亿"
    elif abs(v) >= 1e4:
        return f"{v/1e4:.{precision}f}万"
    else:
        return f"{v:,.{precision}f}"

def fmt_pct(v):
    if pd.isna(v):
        return "-"
    return f"{v*100:.1f}%"

def style_neg_red(val):
    try:
        if isinstance(val, str): return val
        color = 'red' if val < 0 else 'green'
        return f'color: {color}'
    except:
        return ''

def show_kpi_row(metrics, cols=5):
    """一行KPI卡片"""
    c = st.columns(cols)
    for i, (label, value, fmt_str) in enumerate(metrics):
        with c[i % cols]:
            st.metric(label, fmt_num(value, 2) if isinstance(value, (int, float)) else value)

def get_kpi_metrics():
    """计算全局KPI"""
    s2 = data['s2_totals']
    s3 = data['s3_totals']

    ytd_total = s2['YTD消耗'].sum() if 'YTD消耗' in s2.columns else 0
    qtd_total = s2['QTD消耗'].sum() if 'QTD消耗' in s2.columns else 0

    yesterday_total = 0
    if '昨日消耗' in s3.columns:
        yesterday_total = s3['昨日消耗'].sum()

    total_violations = s2['风控违规数'].sum() if '风控违规数' in s2.columns else 0

    # 年度目标总额 (从Sheet3)
    annual_target = 0
    if '年度目标' in s3.columns:
        annual_target = s3['年度目标'].sum()

    return {
        'YTD总消耗': ytd_total,
        'QTD总消耗': qtd_total,
        '昨日总消耗': yesterday_total,
        '风控违规数': total_violations,
        '年度目标': annual_target,
        '年度完成率': ytd_total / annual_target if annual_target > 0 else 0,
    }

# ════════════════════════════════════════════════════════════
# 🏠 总览仪表盘
# ════════════════════════════════════════════════════════════
if page == "🏠 总览仪表盘":
    st.markdown('<p class="main-header">🏠 2026Q2 消耗与业绩总览</p>', unsafe_allow_html=True)

    # KPI 指标卡片
    kpis = get_kpi_metrics()
    col1, col2, col3, col4, col5, col6 = st.columns(6)
    with col1:
        st.metric("📅 季度进度", f"{data['q_progress']*100:.1f}%",
                  f"剩余{int(data['days_remaining_q'])}天")
    with col2:
        st.metric("💰 YTD总消耗", fmt_num(kpis['YTD总消耗']))
    with col3:
        st.metric("📊 QTD总消耗", fmt_num(kpis['QTD总消耗']))
    with col4:
        st.metric("🔥 昨日总消耗", fmt_num(kpis['昨日总消耗']))
    with col5:
        st.metric("🎯 年度完成率", f"{kpis['年度完成率']*100:.1f}%")
    with col6:
        st.metric("⚠️ 风控违规", int(kpis['风控违规数']))

    st.markdown("---")

    # ── 行1: K框消耗分布 + 团队消耗对比 ──
    col_left, col_right = st.columns([1, 1])

    with col_left:
        st.markdown('<p class="section-title">📊 各K框QTD消耗占比</p>', unsafe_allow_html=True)
        totals = data['s2_totals']
        totals_f = totals[totals['k框'].isin(selected_k)]
        if not totals_f.empty:
            fig = px.pie(
                totals_f, names='k框', values='QTD消耗',
                color='k框',
                color_discrete_map={'k1_frame': '#636EFA', 'k3_frame': '#EF553B', 'k4_frame': '#00CC96'},
                hole=0.4,
            )
            fig.update_traces(textinfo='percent+label', textposition='outside')
            fig.update_layout(height=380, margin=dict(t=10, b=10))
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.info("请选择K框")

    with col_right:
        st.markdown('<p class="section-title">📊 各团队QTD消耗对比（按K框）</p>', unsafe_allow_html=True)
        detail = data['s2_detail']
        detail_f = detail[detail['k框'].isin(selected_k)]
        if not detail_f.empty:
            fig = px.bar(
                detail_f, x='团队', y='QTD消耗', color='k框', barmode='group',
                text_auto='.2s',
                color_discrete_map={'k1_frame': '#636EFA', 'k3_frame': '#EF553B', 'k4_frame': '#00CC96'},
            )
            fig.update_layout(height=380, margin=dict(t=10, b=10))
            st.plotly_chart(fig, use_container_width=True)

    # ── 行2: 渠道 vs 自运营 vs 直客/代运营 ──
    st.markdown('<p class="section-title">📊 消耗结构分析（渠道+自运营 vs 直客+代运营）</p>', unsafe_allow_html=True)
    col1, col2 = st.columns(2)

    with col1:
        detail = data['s2_detail']
        detail_f = detail[detail['k框'].isin(selected_k)]
        if not detail_f.empty:
            fig = go.Figure()
            teams = detail_f['团队'].unique()
            colors_channel = {'渠道消耗': '#636EFA', '自运营消耗': '#EF553B'}
            for _, row in detail_f.iterrows():
                fig.add_trace(go.Bar(
                    name=f"{row['团队']}-{K_LABELS.get(row['k框'], row['k框'])}",
                    x=['渠道消耗', '自运营消耗'],
                    y=[row['当前季度渠道消耗'], row['当前季度自运营消耗']],
                    text=[f"{fmt_num(row['当前季度渠道消耗'])}", f"{fmt_num(row['当前季度自运营消耗'])}"],
                ))
            fig.update_layout(barmode='group', height=400,
                              title="渠道消耗 vs 自运营消耗")
            st.plotly_chart(fig, use_container_width=True)

    with col2:
        detail = data['s2_detail']
        detail_f = detail[detail['k框'].isin(selected_k)]
        if not detail_f.empty:
            fig = go.Figure()
            for _, row in detail_f.iterrows():
                fig.add_trace(go.Bar(
                    name=f"{row['团队']}-{K_LABELS.get(row['k框'], row['k框'])}",
                    x=['直客消耗', '代运营消耗'],
                    y=[row['本季度直客消耗'], row['本季度代运营消耗']],
                    text=[f"{fmt_num(row['本季度直客消耗'])}", f"{fmt_num(row['本季度代运营消耗'])}"],
                ))
            fig.update_layout(barmode='group', height=400,
                              title="直客消耗 vs 代运营消耗")
            st.plotly_chart(fig, use_container_width=True)

    # ── 行3: 区域业绩对比 ──
    st.markdown('<p class="section-title">📊 区域业绩（各K框昨日消耗与季度进度）</p>', unsafe_allow_html=True)
    col1, col2 = st.columns(2)

    with col1:
        detail = data['s3_detail']
        detail_f = detail[detail['k框'].isin(selected_k)]
        if not detail_f.empty:
            fig = px.bar(
                detail_f, x='区域', y='昨日消耗', color='k框', barmode='group',
                text_auto='.2s',
                color_discrete_map={'k1_frame': '#636EFA', 'k3_frame': '#EF553B', 'k4_frame': '#00CC96'},
            )
            fig.update_layout(height=380)
            st.plotly_chart(fig, use_container_width=True)

    with col2:
        detail = data['s3_detail']
        detail_f = detail[detail['k框'].isin(selected_k)]
        if not detail_f.empty:
            fig = px.bar(
                detail_f, x='区域', y='当前日均', color='k框', barmode='group',
                text_auto='.2s',
                color_discrete_map={'k1_frame': '#636EFA', 'k3_frame': '#EF553B', 'k4_frame': '#00CC96'},
            )
            fig.update_layout(height=380)
            st.plotly_chart(fig, use_container_width=True)

    # ── 行4: 行业排行 ──
    st.markdown('<p class="section-title">🏭 行业QTD消耗排行（Top10）</p>', unsafe_allow_html=True)
    s4_k4 = data['s4'][data['s4']['k框'] == 'k4_frame'].copy()
    if not s4_k4.empty:
        top10 = s4_k4.nlargest(10, 'QTD')[['行业', 'QTD', '当前季度日均', '昨日有效客户数', '核心客户QTD']]
        fig = px.bar(
            top10, x='行业', y='QTD',
            color='QTD', color_continuous_scale='Blues',
            text_auto='.2s', hover_data=['当前季度日均', '昨日有效客户数']
        )
        fig.update_layout(height=380)
        st.plotly_chart(fig, use_container_width=True)

# ════════════════════════════════════════════════════════════
# 💰 消耗分析
# ════════════════════════════════════════════════════════════
elif page == "💰 消耗分析（团队×K框）":
    st.markdown('<p class="main-header">💰 消耗分析 — 团队 × K框</p>', unsafe_allow_html=True)

    detail = data['s2_detail']
    detail_f = detail[detail['k框'].isin(selected_k)]

    # 筛选
    teams_avail = detail_f['团队'].unique().tolist()
    teams_sel = st.multiselect("筛选团队", teams_avail, default=teams_avail)
    detail_f = detail_f[detail_f['团队'].isin(teams_sel)]

    if detail_f.empty:
        st.info("请选择至少一个团队和K框")
    else:
        # 数据表
        st.markdown('<p class="section-title">📋 消耗明细表</p>', unsafe_allow_html=True)
        display_df = detail_f.copy()
        for c in ['当前季度渠道消耗','当前季度自运营消耗','本季度直客消耗','本季度代运营消耗','QTD消耗','YTD消耗']:
            if c in display_df.columns:
                display_df[c] = display_df[c].apply(lambda x: fmt_num(x, 2))
        for c in ['本季度渠道消耗占比','本季度直客占比']:
            if c in display_df.columns:
                display_df[c] = display_df[c].apply(fmt_pct)
        display_df['k框'] = display_df['k框'].map(K_LABELS)
        st.dataframe(display_df, use_container_width=True, hide_index=True)

        # 可视化
        st.markdown('<p class="section-title">📊 QTD消耗 vs YTD消耗 对比</p>', unsafe_allow_html=True)
        fig = px.bar(
            detail_f, x='团队', y='QTD消耗', color='k框', barmode='group',
            text_auto='.2s', facet_col=None,
            color_discrete_map={'k1_frame': '#636EFA', 'k3_frame': '#EF553B', 'k4_frame': '#00CC96'},
        )
        fig.update_layout(height=400)
        st.plotly_chart(fig, use_container_width=True)

        col1, col2 = st.columns(2)
        with col1:
            st.markdown("##### 当前季度渠道消耗 vs 自运营消耗")
            fig2 = go.Figure()
            for _, row in detail_f.iterrows():
                k_label = f"{row['团队']}-{K_LABELS.get(row['k框'], '')}"
                fig2.add_trace(go.Bar(x=['渠道消耗', '自运营消耗'],
                                      y=[row['当前季度渠道消耗'], row['当前季度自运营消耗']],
                                      name=k_label))
            fig2.update_layout(barmode='group', height=400)
            st.plotly_chart(fig2, use_container_width=True)

        with col2:
            st.markdown("##### 渠道消耗占比 vs 直客占比")
            fig3 = go.Figure()
            for _, row in detail_f.iterrows():
                k_label = f"{row['团队']}-{K_LABELS.get(row['k框'], '')}"
                fig3.add_trace(go.Bar(x=['渠道消耗占比', '直客占比'],
                                      y=[row['本季度渠道消耗占比']*100, row['本季度直客占比']*100],
                                      name=k_label, texttemplate='%{y:.1f}%'))
            fig3.update_layout(barmode='group', height=400, yaxis_title='%')
            st.plotly_chart(fig3, use_container_width=True)

# ════════════════════════════════════════════════════════════
# 📈 业绩分析
# ════════════════════════════════════════════════════════════
elif page == "📈 业绩分析（区域×K框）":
    st.markdown('<p class="main-header">📈 业绩分析 — 区域 × K框</p>', unsafe_allow_html=True)

    detail = data['s3_detail']
    detail_f = detail[detail['k框'].isin(selected_k)]

    if detail_f.empty:
        st.info("请选择至少一个K框")
    else:
        # 昨日 vs 前日 消耗趋势
        st.markdown('<p class="section-title">🔥 昨日消耗 vs 前日消耗</p>', unsafe_allow_html=True)
        fig = go.Figure()
        for _, row in detail_f.iterrows():
            k_label = f"{row['区域']}-{K_LABELS.get(row['k框'], '')}"
            fig.add_trace(go.Bar(x=['前日消耗', '昨日消耗'],
                                  y=[row['前日消耗'], row['昨日消耗']],
                                  name=k_label, texttemplate='%{y:.2s}'))
        fig.update_layout(barmode='group', height=400)
        st.plotly_chart(fig, use_container_width=True)

        # 数据表
        st.markdown('<p class="section-title">📋 区域业绩明细</p>', unsafe_allow_html=True)
        display_df = detail_f.copy()
        for c in ['当前季度进度','当前日均','后续日均','昨日消耗','前日消耗']:
            if c in display_df.columns:
                display_df[c] = display_df[c].apply(lambda x: f"{x:,.0f}" if pd.notna(x) else "-")
        for c in ['季度目标完成率','年度进展']:
            if c in display_df.columns:
                display_df[c] = display_df[c].apply(fmt_pct)
        for c in ['季度消耗目标','年度目标']:
            if c in display_df.columns:
                display_df[c] = display_df[c].apply(lambda x: fmt_num(x) if pd.notna(x) else "-")
        display_df['k框'] = display_df['k框'].map(K_LABELS)
        st.dataframe(display_df, use_container_width=True, hide_index=True)

        # 日均对比
        st.markdown('<p class="section-title">📊 当前日均 vs 后续日均（完成任务所需）</p>', unsafe_allow_html=True)
        fig2 = go.Figure()
        for _, row in detail_f.iterrows():
            k_label = f"{row['区域']}-{K_LABELS.get(row['k框'], '')}"
            fig2.add_trace(go.Bar(x=['当前日均', '后续日均'],
                                   y=[row['当前日均'], row['后续日均']],
                                   name=k_label, texttemplate='%{y:.2s}'))
        fig2.update_layout(barmode='group', height=400)
        st.plotly_chart(fig2, use_container_width=True)

        # 年度达成率
        st.markdown('<p class="section-title">🎯 年度目标进展</p>', unsafe_allow_html=True)
        s3_all = data['s3_detail'].copy()
        s3_yearly = s3_all[s3_all['年度进展'].notna() & s3_all['k框'].isin(selected_k)]
        if not s3_yearly.empty:
            fig3 = px.bar(
                s3_yearly, x='区域', y='年度进展', color='k框', barmode='group',
                text_auto='.1%',
                color_discrete_map={'k1_frame': '#636EFA', 'k3_frame': '#EF553B', 'k4_frame': '#00CC96'},
            )
            fig3.update_layout(height=350, yaxis_tickformat='.0%')
            st.plotly_chart(fig3, use_container_width=True)

# ════════════════════════════════════════════════════════════
# 🏭 行业分析
# ════════════════════════════════════════════════════════════
elif page == "🏭 行业分析":
    st.markdown('<p class="main-header">🏭 行业分析</p>', unsafe_allow_html=True)

    s4 = data['s4']
    s4_f = s4[s4['k框'].isin(selected_k)]

    if s4_f.empty:
        st.info("请选择至少一个K框")
    else:
        k_sel_tab = st.radio("选择K框视图", selected_k, format_func=lambda x: K_LABELS[x], horizontal=True)

        s4_k = s4[s4['k框'] == k_sel_tab]

        # QTD排行
        col1, col2 = st.columns([2, 1])
        with col1:
            st.markdown('<p class="section-title">📊 各行业QTD消耗排行</p>', unsafe_allow_html=True)
            fig = px.bar(
                s4_k, x='行业', y='QTD', text_auto='.2s',
                color='QTD', color_continuous_scale='Viridis'
            )
            fig.update_layout(height=400)
            st.plotly_chart(fig, use_container_width=True)

        with col2:
            st.markdown('<p class="section-title">📊 行业QTD占比</p>', unsafe_allow_html=True)
            fig2 = px.pie(s4_k, names='行业', values='QTD', hole=0.4)
            fig2.update_layout(height=400, margin=dict(t=10, b=10))
            st.plotly_chart(fig2, use_container_width=True)

        # 数据表
        st.markdown('<p class="section-title">📋 行业明细数据</p>', unsafe_allow_html=True)
        display_s4 = s4_k[['行业','QTD','当前季度日均','昨日有效客户数','单店消耗占比',
                            '年度合计','当前季度核心客户','核心客户QTD','昨日消耗']].copy()
        for c in ['QTD','年度合计','核心客户QTD','昨日消耗']:
            display_s4[c] = display_s4[c].apply(lambda x: fmt_num(x, 2))
        display_s4['当前季度日均'] = display_s4['当前季度日均'].apply(lambda x: f"{x:,.0f}" if pd.notna(x) else "-")
        display_s4['单店消耗占比'] = display_s4['单店消耗占比'].apply(fmt_pct)
        display_s4['昨日有效客户数'] = display_s4['昨日有效客户数'].apply(lambda x: f"{int(x)}" if pd.notna(x) else "-")
        st.dataframe(display_s4, use_container_width=True, hide_index=True)

        # 多K框对比
        if len(selected_k) > 1:
            st.markdown('<p class="section-title">📊 各K框行业QTD对比</p>', unsafe_allow_html=True)
            s4_all = s4[s4['k框'].isin(selected_k)]
            fig3 = px.bar(
                s4_all, x='行业', y='QTD', color='k框', barmode='group',
                color_discrete_map={'k1_frame': '#636EFA', 'k3_frame': '#EF553B', 'k4_frame': '#00CC96'},
                text_auto='.2s',
            )
            fig3.update_layout(height=500)
            st.plotly_chart(fig3, use_container_width=True)

# ════════════════════════════════════════════════════════════
# 👤 客户明细
# ════════════════════════════════════════════════════════════
elif page == "👤 客户明细":
    st.markdown('<p class="main-header">👤 客户明细</p>', unsafe_allow_html=True)

    s5 = data['s5']
    s5_f = s5[s5['k框'].isin(selected_k)]

    if s5_f.empty:
        st.info("请选择至少一个K框")
    else:
        # 筛选器
        col1, col2, col3, col4 = st.columns(4)
        with col1:
            dept = st.multiselect("所属部门", sorted(s5_f['所属部门'].dropna().unique()),
                                  default=sorted(s5_f['所属部门'].dropna().unique()))
        with col2:
            area = st.multiselect("区域", sorted(s5_f['区域'].dropna().unique()),
                                  default=sorted(s5_f['区域'].dropna().unique()))
        with col3:
            sale_tag = st.multiselect("销售标签", sorted(s5_f['销售标签'].dropna().unique()),
                                      default=sorted(s5_f['销售标签'].dropna().unique()))
        with col4:
            search = st.text_input("🔍 搜索客户名", "")

        s5_f = s5_f[s5_f['所属部门'].isin(dept) & s5_f['区域'].isin(area) & s5_f['销售标签'].isin(sale_tag)]
        if search:
            s5_f = s5_f[s5_f['客户名称'].str.contains(search, case=False, na=False)]

        st.caption(f"共 {len(s5_f)} 条客户记录")

        # TOP N
        top_n = st.slider("显示TOP N客户（按QTD排序）", 10, len(s5_f), min(50, len(s5_f)))
        s5_top = s5_f.nlargest(top_n, 'QTD')

        # 排行图
        st.markdown('<p class="section-title">📊 客户QTD消耗 Top N</p>', unsafe_allow_html=True)
        s5_top_display = s5_top.head(20)
        fig = px.bar(
            s5_top_display, x='QTD', y='客户名称', orientation='h',
            color='k框', text_auto='.2s',
            color_discrete_map={'k1_frame': '#636EFA', 'k3_frame': '#EF553B', 'k4_frame': '#00CC96'},
        )
        fig.update_layout(height=500, yaxis={'categoryorder': 'total ascending'})
        st.plotly_chart(fig, use_container_width=True)

        # 数据表
        st.markdown('<p class="section-title">📋 客户明细列表</p>', unsafe_allow_html=True)
        display_s5 = s5_top[['k框','客户名称','二级行业','单店/全国','QTD','当前日均',
                              '昨日消耗','日耗波动','所属部门','销售标签','运营标签','前日消耗','区域']].copy()
        for c in ['QTD','昨日消耗','前日消耗']:
            display_s5[c] = display_s5[c].apply(lambda x: fmt_num(x, 2))
        display_s5['当前日均'] = display_s5['当前日均'].apply(lambda x: f"{x:,.0f}" if pd.notna(x) else "-")
        display_s5['日耗波动'] = display_s5['日耗波动'].apply(lambda x: f"{x*100:+.1f}%" if pd.notna(x) else "-")
        display_s5['k框'] = display_s5['k框'].map(K_LABELS)
        st.dataframe(display_s5, use_container_width=True, hide_index=True)

        # CSV导出
        csv = display_s5.to_csv(index=False).encode('utf-8-sig')
        st.download_button("📥 导出CSV", csv, f"客户明细_{datetime.now():%Y%m%d}.csv", "text/csv")

# ════════════════════════════════════════════════════════════
# 📥 数据更新
# ════════════════════════════════════════════════════════════
elif page == "📥 数据更新":
    st.markdown('<p class="main-header">📥 数据更新</p>', unsafe_allow_html=True)

    st.markdown("""
    ### 📌 如何每日更新数据

    **方法一：更新 Excel 文件**（推荐）
    1. 直接编辑 `data/2026Q2季度消耗与业绩分析.xlsx` 文件
    2. 修改各Sheet中的数据，保存后刷新仪表盘即可
    3. 推荐在 Sheet5（客户明细）中新增行添加新客户数据

    **方法二：通过每日数据CSV**（用于每日消耗录入）
    1. 按模板格式填写 `data/daily_data.csv`
    2. 包含列：`团队`, `日期`, `消耗`
    3. 日期格式：`YYYY-MM-DD`
    """)

    st.markdown("---")

    # 显示当前Sheet6模板
    st.markdown("### 📋 每日数据模板参考")
    s6 = data['s6']
    s6_display = s6.copy()
    try:
        s6_display['日期'] = pd.to_datetime(s6_display['日期'], unit='D', origin='1899-12-30')
        s6_display['日期'] = s6_display['日期'].dt.strftime('%Y-%m-%d')
    except:
        pass
    st.dataframe(s6_display, use_container_width=True)

    st.markdown("---")

    # 初始化/查看每日数据
    st.markdown("### 📝 每日消耗数据管理")

    if os.path.exists(DAILY_FILE):
        daily_df = pd.read_csv(DAILY_FILE)
        st.success(f"已加载每日数据文件，共 {len(daily_df)} 条记录")
        st.dataframe(daily_df, use_container_width=True)

        if not daily_df.empty:
            st.markdown("#### 每日消耗趋势")
            try:
                daily_df['日期'] = pd.to_datetime(daily_df['日期'])
                daily_pivot = daily_df.groupby(['日期', '团队'])['消耗'].sum().reset_index()
                fig = px.line(
                    daily_pivot, x='日期', y='消耗', color='团队',
                    markers=True, title="每日消耗趋势"
                )
                fig.update_layout(height=350)
                st.plotly_chart(fig, use_container_width=True)
            except Exception as e:
                st.warning(f"无法绘制趋势图: {e}")
    else:
        st.info("尚未创建每日数据文件。点击下方按钮创建模板文件。")
        if st.button("📝 创建每日数据模板"):
            template = pd.DataFrame(columns=['团队', '日期', '消耗'])
            template.to_csv(DAILY_FILE, index=False, encoding='utf-8-sig')
            st.success(f"模板已创建: data/daily_data.csv")
            st.rerun()

    # 手动录入
    st.markdown("---")
    st.markdown("### ➕ 手动录入每日消耗")

    with st.form("daily_entry"):
        col1, col2, col3 = st.columns(3)
        with col1:
            entry_team = st.selectbox("团队", ["北京nka", "山东nka", "综合营销"])
        with col2:
            entry_date = st.date_input("日期", datetime.now())
        with col3:
            entry_amount = st.number_input("消耗金额", 0.0, step=1000.0)

        submitted = st.form_submit_button("✅ 添加记录")
        if submitted:
            new_row = pd.DataFrame([{'团队': entry_team, '日期': entry_date.strftime('%Y-%m-%d'), '消耗': entry_amount}])
            if os.path.exists(DAILY_FILE):
                existing = pd.read_csv(DAILY_FILE)
                updated = pd.concat([existing, new_row], ignore_index=True)
            else:
                updated = new_row
            updated.to_csv(DAILY_FILE, index=False, encoding='utf-8-sig')
            st.success(f"已添加: {entry_team} | {entry_date} | {entry_amount:,.0f}")
            st.rerun()

# ── 页脚 ──────────────────────────────────────────────────
st.markdown("---")
st.caption(f"© 2026Q2 消耗与业绩仪表盘 | 数据截止: {data['date']:%Y-%m-%d} | 页面刷新自动更新数据")
