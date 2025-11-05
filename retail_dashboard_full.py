# ==========================
# 零售深度分析 BI 仪表盘（人 / 货 / 场）
# 自动清洗数据版：支持线路所属部门 + 渠道 + 返货率 + 目标达成率
# ==========================

import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go

st.set_page_config(page_title="零售深度分析 BI 仪表盘", layout="wide")
st.title("零售深度分析 BI 仪表盘（人 / 货 / 场）")

st.markdown(
    "请上传包含销售明细的 Excel 文件。必需字段：  \n"
    "`Date, Store, Channel, Region, SKU, Category, Quantity, Sales, Discount, "
    "OrderID, Dept, ReturnAmount, TargetSales`"
)

uploaded_file = st.file_uploader("上传 Excel 数据文件", type=["xlsx"])

# ============= 一、未上传文件时 =============
if uploaded_file is None:
    st.info("请先上传 Excel 文件开始分析。")
    st.stop()

# ============= 二、读取原始数据 =============
try:
    df_raw = pd.read_excel(uploaded_file)
except Exception as e:
    st.error(f"读取 Excel 失败，请检查文件是否损坏或被占用。错误信息：{e}")
    st.stop()

# 列名去前后空格
df_raw.columns = df_raw.columns.str.strip()

required_columns = [
    "Date", "Store", "Channel", "Region", "SKU", "Category",
    "Quantity", "Sales", "Discount", "OrderID",
    "Dept", "ReturnAmount", "TargetSales",
]
missing = [c for c in required_columns if c not in df_raw.columns]

if missing:
    st.error(f"Excel 中缺少必需字段：{missing}  \n\n请确保表头与要求一致。")
    st.stop()

# ============= 三、开始自动清洗数据 =============

df = df_raw.copy()

# 1) 删除完全空行
df = df.dropna(how="all")

# 2) 日期处理
df["Date"] = pd.to_datetime(df["Date"], errors="coerce")

# 3) 数值字段转换
num_cols = ["Quantity", "Sales", "Discount", "ReturnAmount", "TargetSales"]
for col in num_cols:
    df[col] = pd.to_numeric(df[col], errors="coerce")

# 4) 基础填充
df["Discount"] = df["Discount"].fillna(0)
df["ReturnAmount"] = df["ReturnAmount"].fillna(0)
df["TargetSales"] = df["TargetSales"].fillna(0)

# 5) 负数销售额视为退货：转入 ReturnAmount
neg_sales_mask = df["Sales"] < 0
df.loc[neg_sales_mask, "ReturnAmount"] = df.loc[neg_sales_mask, "ReturnAmount"] + df.loc[neg_sales_mask, "Sales"].abs()
df.loc[neg_sales_mask, "Sales"] = 0  # 转成 0，避免影响 GMV

# 6) 标记异常行（不参与分析，但展示给你看）
invalid_mask = (
    df["Date"].isna() |
    df["Sales"].isna() |
    df["Quantity"].isna() |
    (df["Sales"] <= 0) |
    (df["Quantity"] <= 0)
)

df_invalid = df[invalid_mask].copy()
df_valid = df[~invalid_mask].copy()

if df_valid.empty:
    st.error("清洗后没有可用数据，请检查：Sales / Quantity 是否为正数、Date 是否有效。")
    st.stop()

# 7) 去重（按几列去重）
df_valid = df_valid.drop_duplicates(subset=["Date", "Store", "Channel", "SKU", "OrderID"])

# 8) 衍生字段
df_valid["YearMonth"] = df_valid["Date"].dt.to_period("M")

# ============= 四、展示清洗结果概况 =============
st.subheader("数据清洗概况")

total_rows = len(df_raw)
after_clean_rows = len(df_valid)
invalid_rows = len(df_invalid)

c1, c2, c3 = st.columns(3)
c1.metric("原始记录数", total_rows)
c2.metric("有效记录数（参与分析）", after_clean_rows)
c3.metric("异常/被剔除记录数", invalid_rows)

if invalid_rows > 0:
    with st.expander("查看被清洗/剔除的异常数据（仅供排查，不参与分析）"):
        st.dataframe(df_invalid, use_container_width=True)

df = df_valid  # 后续分析都基于 df（已清洗）

# ============= 五、筛选器 =============
st.sidebar.header("筛选条件")

months = sorted(df["YearMonth"].astype(str).unique())
selected_months = st.sidebar.multiselect("选择月份", months, default=months)

depts = sorted(df["Dept"].astype(str).unique())
selected_depts = st.sidebar.multiselect("选择分销站", depts, default=depts)

channels = sorted(df["Channel"].astype(str).unique())
selected_channels = st.sidebar.multiselect("选择渠道", channels, default=channels)

stores = sorted(df["Store"].astype(str).unique())
selected_stores = st.sidebar.multiselect("选择门店", stores, default=stores)

df_filtered = df[
    df["YearMonth"].astype(str).isin(selected_months)
    & df["Dept"].astype(str).isin(selected_depts)
    & df["Channel"].astype(str).isin(selected_channels)
    & df["Store"].astype(str).isin(selected_stores)
].copy()

if df_filtered.empty:
    st.warning("当前筛选条件下没有数据，请调整左侧筛选条件。")
    st.stop()

# ============= 六、整体 KPI =============
st.subheader("整体业绩概览（KPI）")

kpi_month = df_filtered.groupby("YearMonth").agg(
    GMV=("Sales", "sum"),
    Orders=("OrderID", "nunique"),
    Qty=("Quantity", "sum"),
    Returns=("ReturnAmount", "sum"),
    Target=("TargetSales", "sum"),
).reset_index()

kpi_month = kpi_month.sort_values("YearMonth")

kpi_month["ATV"] = kpi_month["GMV"] / kpi_month["Orders"].replace(0, pd.NA)
kpi_month["UPT"] = kpi_month["Qty"] / kpi_month["Orders"].replace(0, pd.NA)
kpi_month["ReturnRate"] = kpi_month["Returns"] / kpi_month["GMV"].replace(0, pd.NA)
kpi_month["TargetAch"] = kpi_month["GMV"] / kpi_month["Target"].replace(0, pd.NA)
kpi_month["YearMonth_str"] = kpi_month["YearMonth"].astype(str)

latest = kpi_month.iloc[-1]

c1, c2, c3, c4, c5, c6 = st.columns(6)
c1.metric("GMV 总销售额", f"{latest['GMV']:.2f}")
c2.metric("客单价 ATV", f"{latest['ATV']:.2f}" if pd.notna(latest["ATV"]) else "N/A")
c3.metric("件单价 UPT", f"{latest['UPT']:.2f}" if pd.notna(latest["UPT"]) else "N/A")
c4.metric("返货率", f"{latest['ReturnRate']:.2%}" if pd.notna(latest["ReturnRate"]) else "N/A")
c5.metric("目标达成率", f"{latest['TargetAch']:.2%}" if pd.notna(latest["TargetAch"]) else "N/A")
c6.metric("订单数", int(latest["Orders"]))

# ============= 七、线路所属部门 + 渠道 KPI =============
st.subheader("按线路所属部门 + 渠道 KPI（最新月份）")

dept_df = df_filtered.groupby(["Dept", "Channel", "YearMonth"]).agg(
    GMV=("Sales", "sum"),
    Return=("ReturnAmount", "sum"),
    Target=("TargetSales", "sum"),
).reset_index()

if not dept_df.empty:
    dept_df["ReturnRate"] = dept_df["Return"] / dept_df["GMV"].replace(0, pd.NA)
    dept_df["TargetAch"] = dept_df["GMV"] / dept_df["Target"].replace(0, pd.NA)

    latest_month = dept_df["YearMonth"].max()
    current = dept_df[dept_df["YearMonth"] == latest_month].copy()

    def pct_fmt(x):
        return "" if pd.isna(x) else f"{x * 100:.2f}%"

    current["ReturnRate%"] = current["ReturnRate"].apply(pct_fmt)
    current["TargetAch%"] = current["TargetAch"].apply(pct_fmt)

    st.dataframe(
        current[["Dept", "Channel", "GMV", "ReturnRate%", "TargetAch%"]]
        .rename(columns={
            "Dept": "线路所属部门",
            "Channel": "渠道",
            "GMV": "GMV（销售额）",
            "ReturnRate%": "返货率",
            "TargetAch%": "目标达成率",
        }),
        use_container_width=True,
    )

# ============= 八、趋势图 =============
st.subheader("GMV 与 ATV 趋势")

fig = go.Figure()
fig.add_trace(go.Scatter(x=kpi_month["YearMonth_str"], y=kpi_month["GMV"], name="GMV"))
fig.add_trace(
    go.Scatter(
        x=kpi_month["YearMonth_str"],
        y=kpi_month["ATV"],
        name="ATV",
        yaxis="y2",
    )
)
fig.update_layout(
    xaxis_title="月份",
    yaxis_title="GMV",
    yaxis2=dict(title="ATV", overlaying="y", side="right"),
    legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
)
st.plotly_chart(fig, use_container_width=True)

# ============= 九、渠道饼图 / 门店排行 =============
st.subheader("“场”分析：渠道 / 门店")

col1, col2 = st.columns(2)
with col1:
    st.markdown("**各渠道销售额占比**")
    channel_sales = df_filtered.groupby("Channel")["Sales"].sum().reset_index()
    fig_pie = px.pie(channel_sales, values="Sales", names="Channel", title="")
    st.plotly_chart(fig_pie, use_container_width=True)

with col2:
    st.markdown("**TOP5 门店销售额**")
    store_sales = (
        df_filtered.groupby("Store")["Sales"].sum().sort_values(ascending=False).head(5)
    )
    fig_bar = px.bar(
        x=store_sales.index,
        y=store_sales.values,
        labels={"x": "门店", "y": "销售额"},
        title="",
    )
    st.plotly_chart(fig_bar, use_container_width=True)
