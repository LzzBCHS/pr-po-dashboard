import io
import os
import hmac
from dataclasses import dataclass

import pandas as pd
import plotly.express as px
import streamlit as st


EXCLUDE_PROCUREMENT_REGEX = r"史泰博商城|集团目录库采购"


@dataclass
class DataModel:
    pr_detail: pd.DataFrame           # 过滤后的PR明细（行级）
    pr_level: pd.DataFrame            # PR级汇总（用于看板）
    rel: pd.DataFrame                 # PR-PO关系
    amount_source_col: str | None     # 选用的金额源列


def _find_sheet(xl: pd.ExcelFile, keywords: list[str]) -> str | None:
    for name in xl.sheet_names:
        hit = all(k in name for k in keywords)
        if hit:
            return name
    # fallback：只要包含第一个关键词
    for name in xl.sheet_names:
        if keywords[0] in name:
            return name
    return None


def _one_or_multi(s: pd.Series) -> str | None:
    vals = [v for v in s.dropna().astype(str).unique().tolist() if v.strip() != ""]
    if not vals:
        return None
    if len(vals) == 1:
        return vals[0]
    return "多值"


def build_model(uploaded_file) -> DataModel:
    xl = pd.ExcelFile(uploaded_file)

    pr_sheet = _find_sheet(xl, ["pr", "明细表"]) or _find_sheet(xl, ["PR", "明细表"]) or _find_sheet(xl, ["pr明细表"])
    rel_sheet = _find_sheet(xl, ["pr", "po", "关系"]) or _find_sheet(xl, ["PR", "PO", "关系"]) or _find_sheet(xl, ["pr和po关系表"])

    if not pr_sheet or not rel_sheet:
        raise ValueError(f"未能识别工作表：PR明细表={pr_sheet}，PR-PO关系表={rel_sheet}。请确认文件包含这两张sheet。")

    pr = xl.parse(pr_sheet)
    rel = xl.parse(rel_sheet)

    if "PR申请日期" in pr.columns:
        pr["PR申请日期"] = pd.to_datetime(pr["PR申请日期"], errors="coerce")
    if "PR申请日期" in rel.columns:
        rel["PR申请日期"] = pd.to_datetime(rel["PR申请日期"], errors="coerce")

    if "采购类型" not in pr.columns:
        raise ValueError("PR明细表中缺少“采购类型”列")
    if "PR申请单号" not in pr.columns or "PR申请单号" not in rel.columns:
        raise ValueError("缺少“PR申请单号”列（PR明细表或关系表）")
    if "PO单号" not in rel.columns:
        raise ValueError("关系表中缺少“PO单号”列")

    # 剔除指定采购类型
    pr_f = pr.loc[~pr["采购类型"].astype(str).str.contains(EXCLUDE_PROCUREMENT_REGEX, na=False)].copy()
    pr_f["PR申请单号"] = pr_f["PR申请单号"].astype(str)

    rel_f = rel.copy()
    rel_f["PR申请单号"] = rel_f["PR申请单号"].astype(str)
    has_po_pr = set(rel_f.loc[rel_f["PO单号"].notna(), "PR申请单号"])

    pr_f["是否生成PO"] = pr_f["PR申请单号"].map(lambda x: "已生成" if x in has_po_pr else "未生成")
    pr_f["月份"] = pr_f["PR申请日期"].dt.to_period("M").astype(str)

    # 金额字段选择
    amount_source = None
    for c in ["明细表预估金额(RMB)", "预估金额(RMB)", "寻源金额(RMB)", "采购明细金额(RMB)"]:
        if c in pr_f.columns:
            amount_source = c
            break
    if amount_source:
        pr_f["_金额RMB"] = pd.to_numeric(pr_f[amount_source], errors="coerce").fillna(0.0)
    else:
        pr_f["_金额RMB"] = 0.0

    # PR级汇总
    dims = {}
    for k in ["申请人", "市场", "采购类型"]:
        if k in pr_f.columns:
            dims[k] = k
    if "明细表品类" in pr_f.columns:
        dims["品类"] = "明细表品类"

    g = pr_f.groupby("PR申请单号", dropna=False)
    pr_level = pd.DataFrame(
        {
            "PR申请单号": g.size().index,
            "PR申请日期": g["PR申请日期"].min().values,
            "月份": g["月份"].min().values,
            "是否生成PO": g["是否生成PO"].max().values,
            "金额(RMB)": g["_金额RMB"].sum().values,
            "PR数量": 1,
        }
    )
    for out_col, src_col in dims.items():
        pr_level[out_col] = g[src_col].apply(_one_or_multi).values

    pr_level = pr_level.sort_values(["PR申请日期", "PR申请单号"])
    return DataModel(pr_detail=pr_f, pr_level=pr_level, rel=rel_f, amount_source_col=amount_source)


def to_xlsx_bytes(sheets: dict[str, pd.DataFrame]) -> bytes:
    bio = io.BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as w:
        for name, df in sheets.items():
            df.to_excel(w, sheet_name=name[:31], index=False)
    return bio.getvalue()


st.set_page_config(page_title="PR→PO 数据看板", layout="wide")
st.title("PR→PO 数据看板（网页版）")

def _require_password():
    """
    简单密码保护：
    - Streamlit Cloud：在 Secrets 中设置 DASH_PASSWORD
    - 其他平台：设置环境变量 DASH_PASSWORD
    未设置密码时，不启用保护。
    """
    pwd = None
    try:
        pwd = st.secrets.get("DASH_PASSWORD", None)
    except Exception:
        pwd = None
    pwd = pwd or os.environ.get("DASH_PASSWORD")
    if not pwd:
        return

    st.sidebar.subheader("访问验证")
    entered = st.sidebar.text_input("请输入访问密码", type="password")
    if not entered:
        st.warning("此看板已启用密码保护，请在左侧输入访问密码。")
        st.stop()
    if not hmac.compare_digest(str(entered), str(pwd)):
        st.error("密码错误，请重试。")
        st.stop()


_require_password()

with st.expander("口径与规则（点击展开）", expanded=False):
    st.markdown(
        f"""
- **是否生成PO**：以“PR-PO关系表”存在 **PO单号** 为准  
- **剔除规则**：采购类型匹配 `{EXCLUDE_PROCUREMENT_REGEX}` 的记录会被剔除  
- **月份**：取 **PR申请日期** 的年月（YYYY-MM）  
"""
    )

uploaded = st.file_uploader("上传 Excel（包含：PR明细表 + PR-PO关系表）", type=["xlsx"])

if not uploaded:
    st.info("请先上传 Excel 文件。上传后会实时生成并刷新看板。")
    st.stop()

try:
    model = build_model(uploaded)
except Exception as e:
    st.error(str(e))
    st.stop()

df_pr = model.pr_level.copy()

# 侧边栏筛选
st.sidebar.header("筛选条件")
all_months = sorted([m for m in df_pr["月份"].dropna().unique().tolist() if m != "NaT"])
default_months = all_months[-12:] if len(all_months) > 12 else all_months
months = st.sidebar.multiselect("月份", options=all_months, default=default_months)
status = st.sidebar.multiselect("是否生成PO", options=["未生成", "已生成"], default=["未生成", "已生成"])

def _ms(col):
    if col not in df_pr.columns:
        return []
    opts = sorted(df_pr[col].fillna("(空)").astype(str).unique().tolist())
    return st.sidebar.multiselect(col, options=opts, default=opts)

f_applicant = _ms("申请人")
f_market = _ms("市场")
f_type = _ms("采购类型")
f_cat = _ms("品类") if "品类" in df_pr.columns else []

f = df_pr.copy()
if months:
    f = f[f["月份"].isin(months)]
if status:
    f = f[f["是否生成PO"].isin(status)]
if f_applicant and "申请人" in f.columns:
    f = f[f["申请人"].fillna("(空)").astype(str).isin(f_applicant)]
if f_market and "市场" in f.columns:
    f = f[f["市场"].fillna("(空)").astype(str).isin(f_market)]
if f_type and "采购类型" in f.columns:
    f = f[f["采购类型"].fillna("(空)").astype(str).isin(f_type)]
if f_cat and "品类" in f.columns:
    f = f[f["品类"].fillna("(空)").astype(str).isin(f_cat)]

# KPI
total = int(f["PR数量"].sum()) if len(f) else 0
gen = int((f["是否生成PO"] == "已生成").sum()) if len(f) else 0
ungen = int((f["是否生成PO"] == "未生成").sum()) if len(f) else 0
ratio = (ungen / total) if total else 0

c1, c2, c3, c4 = st.columns(4)
c1.metric("PR总数", f"{total:,}")
c2.metric("已生成PO PR数", f"{gen:,}")
c3.metric("未生成PO PR数", f"{ungen:,}")
c4.metric("未生成占比", f"{ratio:.1%}")

st.divider()

tab1, tab2, tab3 = st.tabs(["总览", "未生成PO明细", "数据预览/下载"])

with tab1:
    # 月度趋势
    trend = (
        f.pivot_table(index="月份", columns="是否生成PO", values="PR数量", aggfunc="sum", fill_value=0)
        .reset_index()
        .sort_values("月份")
    )
    for c in ["已生成", "未生成"]:
        if c not in trend.columns:
            trend[c] = 0
    fig = px.line(trend, x="月份", y=["已生成", "未生成"], markers=True, title="月度PR数量趋势（已生成 vs 未生成）")
    st.plotly_chart(fig, use_container_width=True)

    # 未生成Top分布
    un = f.loc[f["是否生成PO"] == "未生成"].copy()

    def top_bar(dim: str, topn=15):
        if dim not in un.columns:
            return None
        t = (
            un.groupby(un[dim].fillna("(空)").astype(str), dropna=False)[["PR数量", "金额(RMB)"]]
            .sum()
            .reset_index()
            .rename(columns={dim: "维度"})
            .sort_values(["PR数量", "金额(RMB)"], ascending=False)
            .head(topn)
        )
        return t

    cc1, cc2 = st.columns(2)
    with cc1:
        t = top_bar("申请人")
        if t is not None and len(t):
            st.subheader("未生成PO：按申请人（Top15）")
            st.plotly_chart(px.bar(t, x="维度", y="PR数量", hover_data=["金额(RMB)"]), use_container_width=True)
        t = top_bar("市场")
        if t is not None and len(t):
            st.subheader("未生成PO：按市场（Top15）")
            st.plotly_chart(px.bar(t, x="维度", y="PR数量", hover_data=["金额(RMB)"]), use_container_width=True)

    with cc2:
        t = top_bar("采购类型")
        if t is not None and len(t):
            st.subheader("未生成PO：按采购类型（Top15）")
            st.plotly_chart(px.bar(t, x="维度", y="PR数量", hover_data=["金额(RMB)"]), use_container_width=True)
        if "品类" in un.columns:
            t = top_bar("品类")
            if t is not None and len(t):
                st.subheader("未生成PO：按品类（Top15）")
                st.plotly_chart(px.bar(t, x="维度", y="PR数量", hover_data=["金额(RMB)"]), use_container_width=True)

with tab2:
    st.subheader("未生成PO：PR级明细（可筛选）")
    ungen_df = f.loc[f["是否生成PO"] == "未生成"].copy()
    show_cols = [c for c in ["PR申请日期", "月份", "PR申请单号", "申请人", "市场", "采购类型", "品类", "金额(RMB)"] if c in ungen_df.columns]
    st.dataframe(ungen_df[show_cols], use_container_width=True, height=520)

with tab3:
    st.subheader("下载（按当前筛选结果）")
    xlsx_bytes = to_xlsx_bytes(
        {
            "PR级汇总(筛选后)": f.drop(columns=[], errors="ignore"),
            "未生成PO(PR级)": f.loc[f["是否生成PO"] == "未生成"].drop(columns=[], errors="ignore"),
        }
    )
    st.download_button(
        "下载PR级汇总与未生成明细（Excel）",
        data=xlsx_bytes,
        file_name="PR_PO看板_筛选结果.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    st.subheader("源数据预览（过滤后PR明细）")
    st.caption(f"金额字段来源：{model.amount_source_col or '未找到金额列，金额视为0'}")
    preview_cols = [c for c in ["PR申请日期", "月份", "PR申请单号", "是否生成PO", "申请人", "市场", "采购类型", "明细表品类", "商品名称"] if c in model.pr_detail.columns]
    st.dataframe(model.pr_detail[preview_cols].head(200), use_container_width=True, height=420)
