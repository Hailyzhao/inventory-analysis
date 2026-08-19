import io
import re
import pandas as pd
import numpy as np
import streamlit as st
import plotly.express as px

# =========================================================
# 页面设置
# =========================================================

st.set_page_config(
    page_title="库存 & 90天动销分析",
    page_icon="📦",
    layout="wide"
)

st.title("📦 库存库位 & SKU 90天动销分析系统")
st.caption(
    "上传 Excel → 自动清洗 → 按客户筛选 → 查看库位、库存、低库存、"
    "动销、滞销及库容占用"
)


# =========================================================
# Helpers
# =========================================================

def norm(x):
    """
    标准化字段名称：
    去除空格、下划线、横线、括号、冒号等
    """
    if pd.isna(x):
        return ""

    return re.sub(
        r"[\s_\-（）()：:]+",
        "",
        str(x).strip().lower()
    )


# Excel 字段别名
ALIASES = {

    "client": [
        "客户",
        "客户名称",
        "customer",
        "customername",
        "client",
        "clientname",
        "账号",
        "店铺"
    ],

    "location": [
        "库位",
        "库位号",
        "库位编码",
        "location",
        "locationcode",
        "bin",
        "binlocation",
        "货位"
    ],

    "sku": [
        "sku",
        "skucode",
        "sku编码",
        "商品编码",
        "货号",
        "item",
        "itemcode"
    ],

    "inventory": [
        "库存",
        "库存数量",
        "现有库存",
        "可用库存",
        "qty",
        "quantity",
        "inventory",
        "onhand",
        "available"
    ],

    "sales90": [
        "90天动销",
        "90天销量",
        "90天销售量",
        "90daysales",
        "sales90",
        "sales90d",
        "90d",
        "销量"
    ],

    "unit_volume": [
        "单品体积",
        "sku体积",
        "单位体积",
        "unitvolume",
        "volume",
        "skuvolume",
        "单件体积"
    ],

    "location_volume": [
        "库位体积",
        "库位容量",
        "locationvolume",
        "capacity",
        "库容"
    ],

    "min_stock": [
        "最低库存",
        "安全库存",
        "最小库存",
        "minstock",
        "safetystock",
        "minimumstock"
    ],
}


def find_col(df, key):
    """
    根据 ALIASES 自动寻找 Excel 中对应字段
    """

    mapping = {
        norm(c): c
        for c in df.columns
    }

    for alias in ALIASES[key]:

        alias_norm = norm(alias)

        if alias_norm in mapping:
            return mapping[alias_norm]

    return None


def auto_map(df):
    """
    自动识别所有字段
    """

    return {
        key: find_col(df, key)
        for key in ALIASES
    }


def numeric(s):
    """
    将 Excel 中的数字字段转换成数字。

    可以处理：
    1,200
    $1,200
    1200
    1200.5
    空白
    """
    return pd.to_numeric(
        s.astype(str)
        .str.replace(",", "", regex=False)
        .str.replace("$", "", regex=False)
        .str.replace(" ", "", regex=False),
        errors="coerce"
    ).fillna(0)


# =========================================================
# 清洗库存数据
# =========================================================

def clean_inventory(df, mapping):

    out = pd.DataFrame(index=df.index)

    fields = [
        "client",
        "location",
        "sku",
        "inventory",
        "unit_volume",
        "location_volume",
        "min_stock"
    ]

    for key in fields:

        col = mapping.get(key)

        if col and col in df.columns:

            out[key] = df[col]

        else:

            if key in [
                "client",
                "location",
                "sku"
            ]:
                out[key] = ""

            else:
                out[key] = 0

    # 文字字段
    out["client"] = (
        out["client"]
        .astype(str)
        .str.strip()
    )

    out["location"] = (
        out["location"]
        .astype(str)
        .str.strip()
    )

    out["sku"] = (
        out["sku"]
        .astype(str)
        .str.strip()
    )

    # 数字字段
    for c in [
        "inventory",
        "unit_volume",
        "location_volume",
        "min_stock"
    ]:

        out[c] = numeric(out[c])

    return out


# =========================================================
# 清洗90天销售数据
# =========================================================

def clean_sales(df, mapping):

    out = pd.DataFrame(index=df.index)

    fields = [
        "client",
        "sku",
        "sales90"
    ]

    for key in fields:

        col = mapping.get(key)

        if col and col in df.columns:

            out[key] = df[col]

        else:

            if key in [
                "client",
                "sku"
            ]:
                out[key] = ""

            else:
                out[key] = 0

    out["client"] = (
        out["client"]
        .astype(str)
        .str.strip()
    )

    out["sku"] = (
        out["sku"]
        .astype(str)
        .str.strip()
    )

    out["sales90"] = numeric(
        out["sales90"]
    )

    return out


# =========================================================
# 上传 Excel
# =========================================================

uploaded = st.file_uploader(
    "上传 Excel 文件（.xlsx / .xls）",
    type=["xlsx", "xls"]
)


if not uploaded:

    st.info(
        "建议 Excel 至少包含：\n\n"
        "1）库存/库位数据：客户、库位、SKU、库存数量；\n\n"
        "2）90天动销数据：客户、SKU、90天销量；\n\n"
        "可选：单品体积、最低库存/安全库存、库位容量；\n\n"
        "如果有独立的库位主数据，也可以增加“库位”Sheet。"
    )

    st.stop()


# =========================================================
# 读取 Excel
# =========================================================

try:

    xls = pd.ExcelFile(uploaded)

except Exception as e:

    st.error(
        f"Excel 读取失败：{e}"
    )

    st.stop()


sheets = xls.sheet_names


# =========================================================
# Sidebar：数据源
# =========================================================

st.sidebar.header("① 数据源")

st.sidebar.write(
    "检测到 Sheet：",
    ", ".join(sheets)
)


# 默认库存 Sheet
default_inv = 0

for i, s in enumerate(sheets):

    if any(
        k in s.lower()
        for k in [
            "库存",
            "inventory",
            "stock",
            "库位"
        ]
    ):

        default_inv = i
        break


# 默认销售 Sheet
default_sales = 1 if len(sheets) > 1 else 0

for i, s in enumerate(sheets):

    if any(
        k in s.lower()
        for k in [
            "动销",
            "销售",
            "sales",
            "90"
        ]
    ):

        default_sales = i
        break


inv_sheet = st.sidebar.selectbox(
    "库存/库位 Sheet",
    sheets,
    index=default_inv
)


sales_sheet = st.sidebar.selectbox(
    "90天动销 Sheet",
    sheets,
    index=default_sales
)


# =========================================================
# 读取两个 Sheet
# =========================================================

try:

    inv_raw = pd.read_excel(
        uploaded,
        sheet_name=inv_sheet
    )

    sales_raw = pd.read_excel(
        uploaded,
        sheet_name=sales_sheet
    )

except Exception as e:

    st.error(
        f"Excel Sheet 读取失败：{e}"
    )

    st.stop()


# =========================================================
# 字段自动识别
# =========================================================

st.sidebar.header("② 字段自动识别")

inv_auto = auto_map(inv_raw)

sales_auto = auto_map(sales_raw)


st.subheader("字段识别结果")

c1, c2 = st.columns(2)


with c1:

    st.write("库存 / 库位数据")

    st.json(inv_auto)


with c2:

    st.write("90天动销数据")

    st.json(sales_auto)


# =========================================================
# 检查关键字段
# =========================================================

missing_inv = []

for key in [
    "client",
    "location",
    "sku",
    "inventory"
]:

    if not inv_auto.get(key):

        missing_inv.append(key)


missing_sales = []

for key in [
    "sku",
    "sales90"
]:

    if not sales_auto.get(key):

        missing_sales.append(key)


if missing_inv:

    st.warning(
        "库存 Sheet 未识别到以下字段："
        + ", ".join(missing_inv)
    )


if missing_sales:

    st.warning(
        "90天销售 Sheet 未识别到以下字段："
        + ", ".join(missing_sales)
    )


# =========================================================
# 分析参数
# =========================================================

st.sidebar.header("③ 分析参数")


low_days = st.sidebar.number_input(
    "低库存判断：库存可销售天数低于",
    min_value=1,
    max_value=180,
    value=15
)


slow_days = st.sidebar.number_input(
    "滞销判断：库存可销售天数高于",
    min_value=30,
    max_value=720,
    value=90
)


# =========================================================
# Clean data
# =========================================================

inv = clean_inventory(
    inv_raw,
    inv_auto
)


sales = clean_sales(
    sales_raw,
    sales_auto
)


# =========================================================
# 90天销售汇总
# =========================================================

sales_sum = (
    sales
    .groupby(
        ["client", "sku"],
        as_index=False
    )["sales90"]
    .sum()
)


# =========================================================
# 库存 + 销售 Merge
# =========================================================

df = inv.merge(
    sales_sum,
    on=["client", "sku"],
    how="left"
)


df["sales90"] = (
    df["sales90"]
    .fillna(0)
)


# =========================================================
# 如果客户字段无法对应
# 则使用 SKU 层级销售数据
# =========================================================

if (
    df["sales90"].sum() == 0
    and len(sales) > 0
):

    sku_sales = (
        sales
        .groupby(
            "sku",
            as_index=False
        )["sales90"]
        .sum()
    )

    df = (
        df
        .drop(
            columns=["sales90"]
        )
        .merge(
            sku_sales,
            on="sku",
            how="left"
        )
    )

    df["sales90"] = (
        df["sales90"]
        .fillna(0)
    )


# =========================================================
# 库存销售指标
# =========================================================

df["avg_daily_sales"] = (
    df["sales90"] / 90
)


df["days_of_stock"] = np.where(

    df["avg_daily_sales"] > 0,

    df["inventory"]
    / df["avg_daily_sales"],

    np.inf
)


# =========================================================
# 库存体积
# =========================================================

df["inventory_volume"] = (
    df["inventory"]
    * df["unit_volume"]
)


# =========================================================
# 库位状态
# =========================================================

df["occupied"] = (
    df["inventory"] > 0
)


# =========================================================
# SKU 汇总
# =========================================================

sku = (

    df
    .groupby(
        ["client", "sku"],
        as_index=False
    )
    .agg(
        inventory=("inventory", "sum"),

        sales90=("sales90", "max"),

        inventory_volume=(
            "inventory_volume",
            "sum"
        ),

        locations=(
            "location",
            lambda x:
                x[
                    x.astype(str)
                    .str.strip() != ""
                ].nunique()
        ),

        unit_volume=(
            "unit_volume",
            "max"
        ),

        min_stock=(
            "min_stock",
            "max"
        ),
    )
)


# =========================================================
# SKU 指标
# =========================================================

sku["avg_daily_sales"] = (
    sku["sales90"] / 90
)


sku["days_of_stock"] = np.where(

    sku["avg_daily_sales"] > 0,

    sku["inventory"]
    / sku["avg_daily_sales"],

    np.inf
)


sku["active_90d"] = (
    sku["sales90"] > 0
)


sku["low_stock"] = (

    (sku["sales90"] > 0)
    &
    (sku["days_of_stock"] < low_days)

)


sku["slow_stock"] = (

    (sku["inventory"] > 0)
    &
    (sku["days_of_stock"] > slow_days)

)


sku["no_sales_stock"] = (

    (sku["inventory"] > 0)
    &
    (sku["sales90"] <= 0)

)


# =========================================================
# 客户筛选
# =========================================================

clients = sorted(
    set(
        df["client"]
        .dropna()
        .astype(str)
    )
    - {""}
)


selected = st.multiselect(
    "客户筛选（可多选）",
    clients,
    default=clients
)


if selected:

    f = df[
        df["client"].isin(selected)
    ].copy()

    s = sku[
        sku["client"].isin(selected)
    ].copy()

else:

    f = df.copy()

    s = sku.copy()


# =========================================================
# KPI
# =========================================================

total_locations = (
    f["location"]
    .replace("", np.nan)
    .nunique()
)


occupied_locations = (
    f.loc[
        f["inventory"] > 0,
        "location"
    ]
    .replace("", np.nan)
    .nunique()
)


empty_locations = max(
    total_locations
    - occupied_locations,
    0
)


total_inventory = (
    f["inventory"].sum()
)


active_skus = int(
    s["active_90d"].sum()
)


total_skus = (
    s["sku"]
    .replace("", np.nan)
    .nunique()
)


low_skus = int(
    s["low_stock"].sum()
)


slow_skus = int(
    s["slow_stock"].sum()
)


no_sales_skus = int(
    s["no_sales_stock"].sum()
)


sales90_total = (
    s["sales90"].sum()
)


inventory_volume = (
    f["inventory_volume"].sum()
)


# =========================================================
# KPI 显示
# =========================================================

k = st.columns(8)


k[0].metric(
    "总库位",
    f"{total_locations:,}"
)


k[1].metric(
    "空库位",
    f"{empty_locations:,}"
)


k[2].metric(
    "占用库位",
    f"{occupied_locations:,}"
)


k[3].metric(
    "总库存",
    f"{total_inventory:,.0f}"
)


k[4].metric(
    "SKU数",
    f"{total_skus:,}"
)


k[5].metric(
    "90天动销SKU",
    f"{active_skus:,}"
)


k[6].metric(
    "低库存SKU",
    f"{low_skus:,}"
)


k[7].metric(
    "90天销量",
    f"{sales90_total:,.0f}"
)


st.divider()


# =========================================================
# Tabs
# =========================================================

tab1, tab2, tab3, tab4, tab5 = st.tabs(
    [
        "📊 总览",
        "📍 库位分析",
        "📦 SKU分析",
        "🚨 库存预警",
        "👥 客户对比"
    ]
)


# =========================================================
# Tab 1：总览
# =========================================================

with tab1:

    left, right = st.columns(2)


    # -----------------------------------------------------
    # 客户 KPI
    # -----------------------------------------------------

    client_kpi = (

        s
        .groupby(
            "client",
            as_index=False
        )
        .agg(

            SKU数=(
                "sku",
                "nunique"
            ),

            动销SKU=(
                "active_90d",
                "sum"
            ),

            总库存=(
                "inventory",
                "sum"
            ),

            **{
                "90天销量": (
                    "sales90",
                    "sum"
                )
            },

            低库存SKU=(
                "low_stock",
                "sum"
            ),

            滞销SKU=(
                "slow_stock",
                "sum"
            ),

            无动销库存SKU=(
                "no_sales_stock",
                "sum"
            ),
        )
    )


    with left:

        st.subheader(
            "客户库存 / 动销"
        )

        st.dataframe(
            client_kpi,
            use_container_width=True
        )


    with right:

        if not client_kpi.empty:

            fig = px.bar(

                client_kpi,

                x="client",

                y=[
                    "总库存",
                    "90天销量"
                ],

                barmode="group",

                title="客户库存 vs 90天销量"
            )

            st.plotly_chart(
                fig,
                use_container_width=True
            )


    # -----------------------------------------------------
    # 库存可销售天数
    # -----------------------------------------------------

    st.subheader(
        "SKU库存可销售天数分布"
    )


    dist = s.copy()


    dist["days_plot"] = (
        dist["days_of_stock"]
        .replace(
            np.inf,
            slow_days * 2
        )
        .clip(
            upper=slow_days * 2
        )
    )


    fig = px.histogram(

        dist,

        x="days_plot",

        nbins=40,

        title="库存可销售天数"
    )


    fig.add_vline(
        x=low_days,
        line_dash="dash",
        annotation_text="低库存线"
    )


    fig.add_vline(
        x=slow_days,
        line_dash="dash",
        annotation_text="滞销线"
    )


    st.plotly_chart(
        fig,
        use_container_width=True
    )


# =========================================================
# Tab 2：库位分析
# =========================================================

with tab2:

    st.subheader(
        "库位状态"
    )


    loc = (

        f
        .groupby(
            [
                "client",
                "location"
            ],
            as_index=False
        )
        .agg(

            库存=(
                "inventory",
                "sum"
            ),

            SKU数=(
                "sku",
                "nunique"
            ),

            库位体积=(
                "location_volume",
                "max"
            ),

            货物体积=(
                "inventory_volume",
                "sum"
            ),
        )
    )


    loc["状态"] = np.where(

        loc["库存"] > 0,

        "占用",

        "空库位"
    )


    a, b, c = st.columns(3)


    a.metric(
        "总库位",
        f"{len(loc):,}"
    )


    b.metric(
        "空库位",
        f"{(loc['状态'] == '空库位').sum():,}"
    )


    c.metric(
        "占用库位",
        f"{(loc['状态'] == '占用').sum():,}"
    )


    st.dataframe(

        loc.sort_values(
            [
                "状态",
                "库存"
            ]
        ),

        use_container_width=True,

        height=500
    )


    # -----------------------------------------------------
    # Top 20 库位
    # -----------------------------------------------------

    st.subheader(
        "库位库存 Top 20"
    )


    top_loc = (
        loc[
            loc["库存"] > 0
        ]
        .nlargest(
            20,
            "库存"
        )
    )


    if not top_loc.empty:

        fig = px.bar(

            top_loc,

            x="location",

            y="库存",

            color="client",

            title="库存最多的20个库位"
        )

        st.plotly_chart(
            fig,
            use_container_width=True
        )


# =========================================================
# Tab 3：SKU 分析
# =========================================================

with tab3:

    st.subheader(
        "SKU占库体积 & 动销分析"
    )


    sku_show = s.copy()


    sku_show["动销状态"] = np.select(

        [

            sku_show["no_sales_stock"],

            sku_show["low_stock"],

            sku_show["slow_stock"],

            sku_show["active_90d"]

        ],

        [

            "有库存但90天无销售",

            "低库存",

            "滞销库存",

            "正常动销"

        ],

        default="无库存"
    )


    columns = [

        "client",

        "sku",

        "inventory",

        "sales90",

        "days_of_stock",

        "inventory_volume",

        "locations",

        "动销状态"
    ]


    st.dataframe(

        sku_show[
            columns
        ]
        .sort_values(
            "inventory_volume",
            ascending=False
        ),

        use_container_width=True,

        height=550
    )


    # -----------------------------------------------------
    # Top 20 SKU
    # -----------------------------------------------------

    st.subheader(
        "占库体积最大的 SKU Top 20"
    )


    top_vol = (
        s.nlargest(
            20,
            "inventory_volume"
        )
    )


    if not top_vol.empty:

        fig = px.bar(

            top_vol,

            x="sku",

            y="inventory_volume",

            color="client",

            title="SKU库存体积 Top 20"
        )

        st.plotly_chart(
            fig,
            use_container_width=True
        )


# =========================================================
# Tab 4：库存预警
# =========================================================

with tab4:

    st.subheader(
        "🚨 库存预警"
    )


    low = s[
        s["low_stock"]
    ].copy()


    slow = s[
        s["slow_stock"]
    ].copy()


    dead = s[
        s["no_sales_stock"]
    ].copy()


    # -----------------------------------------------------
    # 低库存
    # -----------------------------------------------------

    st.write(
        f"**低库存：{len(low):,} 个 SKU**"
    )


    if low.empty:

        st.success(
            "暂无低库存 SKU"
        )

    else:

        st.dataframe(

            low[
                [
                    "client",
                    "sku",
                    "inventory",
                    "sales90",
                    "days_of_stock",
                    "locations"
                ]
            ]
            .sort_values(
                "days_of_stock"
            ),

            use_container_width=True
        )


    # -----------------------------------------------------
    # 滞销
    # -----------------------------------------------------

    st.write(
        f"**滞销库存：{len(slow):,} 个 SKU**"
    )


    if slow.empty:

        st.success(
            "暂无超过设定天数的滞销库存"
        )

    else:

        st.dataframe(

            slow[
                [
                    "client",
                    "sku",
                    "inventory",
                    "sales90",
                    "days_of_stock",
                    "inventory_volume"
                ]
            ]
            .sort_values(
                "days_of_stock",
                ascending=False
            ),

            use_container_width=True
        )


    # -----------------------------------------------------
    # 90天无动销
    # -----------------------------------------------------

    st.write(
        f"**90天无动销但有库存：{len(dead):,} 个 SKU**"
    )


    if dead.empty:

        st.success(
            "暂无90天无动销库存"
        )

    else:

        st.dataframe(

            dead[
                [
                    "client",
                    "sku",
                    "inventory",
                    "inventory_volume",
                    "locations"
                ]
            ]
            .sort_values(
                "inventory",
                ascending=False
            ),

            use_container_width=True
        )


# =========================================================
# Tab 5：客户对比
# =========================================================

with tab5:

    st.subheader(
        "👥 客户经营 / 库存效率对比"
    )


    comp = (

        s
        .groupby(
            "client",
            as_index=False
        )
        .agg(

            SKU数=(
                "sku",
                "nunique"
            ),

            动销SKU=(
                "active_90d",
                "sum"
            ),

            总库存=(
                "inventory",
                "sum"
            ),

            **{
                "90天销量": (
                    "sales90",
                    "sum"
                )
            },

            库存体积=(
                "inventory_volume",
                "sum"
            ),

            低库存SKU=(
                "low_stock",
                "sum"
            ),

            滞销SKU=(
                "slow_stock",
                "sum"
            ),

            无动销库存SKU=(
                "no_sales_stock",
                "sum"
            ),
        )
    )


    # -----------------------------------------------------
    # 各类比例
    # -----------------------------------------------------

    comp["动销率"] = np.where(

        comp["SKU数"] > 0,

        comp["动销SKU"]
        / comp["SKU数"],

        0
    )


    comp["低库存率"] = np.where(

        comp["SKU数"] > 0,

        comp["低库存SKU"]
        / comp["SKU数"],

        0
    )


    comp["滞销率"] = np.where(

        comp["SKU数"] > 0,

        comp["滞销SKU"]
        / comp["SKU数"],

        0
    )


    comp["无动销率"] = np.where(

        comp["SKU数"] > 0,

        comp["无动销库存SKU"]
        / comp["SKU数"],

        0
    )


    st.dataframe(

        comp.style.format({

            "动销率": "{:.1%}",

            "低库存率": "{:.1%}",

            "滞销率": "{:.1%}",

            "无动销率": "{:.1%}",

        }),

        use_container_width=True
    )


    # -----------------------------------------------------
    # 客户库存 vs 销量
    # -----------------------------------------------------

    if not comp.empty:

        fig = px.scatter(

            comp,

            x="总库存",

            y="90天销量",

            size="库存体积",

            color="client",

            hover_name="client",

            title="客户库存 vs 90天销量"
        )


        st.plotly_chart(

            fig,

            use_container_width=True
        )


# =========================================================
# 导出 Excel
# =========================================================

st.divider()

st.subheader(
    "📥 导出分析结果"
)


output = io.BytesIO()


with pd.ExcelWriter(
    output,
    engine="openpyxl"
) as writer:

    # -----------------------------------------------------
    # 总览
    # -----------------------------------------------------

    pd.DataFrame({

        "指标": [

            "总库位",

            "空库位",

            "占用库位",

            "总库存",

            "SKU数",

            "90天动销SKU",

            "低库存SKU",

            "90天销量",

            "库存体积"

        ],

        "数值": [

            total_locations,

            empty_locations,

            occupied_locations,

            total_inventory,

            total_skus,

            active_skus,

            low_skus,

            sales90_total,

            inventory_volume

        ]

    }).to_excel(

        writer,

        sheet_name="总览",

        index=False
    )


    # 客户
    client_kpi.to_excel(
        writer,
        sheet_name="客户分析",
        index=False
    )


    # 库位
    loc.to_excel(
        writer,
        sheet_name="库位分析",
        index=False
    )


    # SKU
    sku_show.to_excel(
        writer,
        sheet_name="SKU分析",
        index=False
    )


    # 低库存
    low.to_excel(
        writer,
        sheet_name="低库存",
        index=False
    )


    # 滞销
    slow.to_excel(
        writer,
        sheet_name="滞销库存",
        index=False
    )


    # 90天无动销
    dead.to_excel(
        writer,
        sheet_name="90天无动销",
        index=False
    )


# =========================================================
# 下载按钮
# =========================================================

st.download_button(

    "⬇️ 下载完整分析结果 Excel",

    data=output.getvalue(),

    file_name="inventory_90d_analysis_result.xlsx",

    mime=(
        "application/vnd.openxmlformats-officedocument."
        "spreadsheetml.sheet"
    )
)


# =========================================================
# 说明
# =========================================================

st.caption(

    "说明：空库位统计的准确性取决于库存 Sheet 是否包含全部物理库位。"

    "如果库存表只包含有货库位，需要额外提供“库位主数据”Sheet "
    "才能准确统计空库位。"
)
