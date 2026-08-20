from io import BytesIO
from zipfile import ZIP_DEFLATED, ZipFile

import altair as alt
import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils.dataframe import dataframe_to_rows


st.set_page_config(
    page_title="约稿平台",
    page_icon="✓",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    :root { --brand:#165DFF; --ink:#17233D; --muted:#667085; --line:#E8ECF3; }
    .stApp { background:#F5F7FA; color:var(--ink); }
    [data-testid="stSidebar"] { background:#102A56; }
    [data-testid="stSidebar"] * { color:#F5F8FF; }
    [data-testid="stSidebar"] .stRadio label { padding:7px 10px; border-radius:8px; }
    [data-testid="stMetric"] { background:white; border:1px solid var(--line); border-radius:12px; padding:18px; box-shadow:0 2px 8px #17233D0A; }
    .hero { background:linear-gradient(120deg,#123E82,#1677FF); padding:26px 30px; border-radius:16px; color:white; margin-bottom:20px; }
    .hero h1 { margin:0 0 7px; font-size:29px; }
    .hero p { margin:0; color:#DCEAFF; }
    .panel { background:white; border:1px solid var(--line); border-radius:12px; padding:20px; margin-bottom:14px; }
    .status { display:inline-block; padding:4px 10px; border-radius:20px; font-size:13px; font-weight:600; }
    .done { background:#E8F7EF; color:#12805C; }
    .warn { background:#FFF4E5; color:#B54708; }
    .flow { display:flex; gap:8px; align-items:stretch; flex-wrap:wrap; }
    .flow-step { flex:1; min-width:120px; background:#F7FAFF; border:1px solid #D7E5FF; border-radius:10px; padding:14px; }
    .flow-num { color:var(--brand); font-weight:700; }
    .file-row { display:flex; justify-content:space-between; padding:13px 3px; border-bottom:1px solid var(--line); }
    div.stButton > button, div.stDownloadButton > button { border-radius:8px; font-weight:600; }
    </style>
    """,
    unsafe_allow_html=True,
)


DETAILS = pd.DataFrame(
    [
        ["36氪汽车", "知乎", "图文", "A", "500万", 12, 5000, 60000, "完成"],
        ["懂车帝", "小红书", "图文", "A", "800万", 10, 4800, 48000, "完成"],
        ["汽车之家", "微博", "视频", "B", "300万", 8, 5500, 44000, "完成"],
        ["车云网", "微信", "图文", "B", "180万", 9, 3200, 28800, "完成"],
        ["新能源观察", "抖音", "视频", "A", "260万", 5, 6800, 34000, "待确认"],
        ["智驾前沿", "知乎", "图文", "C", "90万", 7, 2400, 16800, "完成"],
    ],
    columns=["媒体名称", "发布平台", "类型", "媒体等级", "粉丝量", "约稿数量", "单价", "金额", "状态"],
)

EXCEPTIONS = pd.DataFrame(
    [
        ["新能源观察", "账户信息缺失", "开户行信息为空，请补充后生成付款数据", "待补充"],
        ["出行研究所", "费用规则未匹配", "未找到对应媒体等级与稿件类型组合", "待确认"],
        ["汽车科技志", "媒体名称无法匹配", "建议核对媒体名称或补充媒体库别名", "待确认"],
    ],
    columns=["媒体", "校验事项", "处理建议", "状态"],
)

PAYMENT_ROWS = [
    [None, "6222000000000000001", "演示收款人A", "110101199001010011", "13800000001", 60000, "POC演示数据"],
    [None, "6222000000000000002", "演示收款人B", "110101199002020022", "13800000002", 48000, "POC演示数据"],
    [None, "6222000000000000003", "演示收款人C", "110101199003030033", "13800000003", 44000, "POC演示数据"],
]


def workbook_bytes(workbook: Workbook) -> bytes:
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def result_workbook_bytes() -> bytes:
    workbook = Workbook()
    detail_sheet = workbook.active
    detail_sheet.title = "约稿"
    detail_frame = DETAILS.rename(columns={"发布平台": "平台", "类型": "约稿类型"}).copy()
    detail_frame["发布形式"] = "原创"
    detail_frame["标题"] = "POC演示约稿内容"
    detail_frame["发布链接"] = "https://example.com/demo"
    detail_frame["作品截图"] = ""
    detail_frame["发布日期"] = "2026-08-18"
    detail_frame["基础金额"] = detail_frame["单价"]
    detail_frame["奖励金额"] = 0
    detail_frame["同步平台"] = "微博、小红书"
    detail_frame = detail_frame[[
        "媒体名称", "媒体等级", "粉丝量", "发布形式", "约稿类型", "平台", "标题", "发布链接",
        "作品截图", "发布日期", "约稿数量", "基础金额", "奖励金额", "金额", "同步平台", "状态"
    ]]
    for row in dataframe_to_rows(detail_frame, index=False, header=True):
        detail_sheet.append(row)

    summary_sheet = workbook.create_sheet("约稿费用合计")
    summary = DETAILS.groupby(["媒体名称", "媒体等级"], as_index=False).agg(
        约稿数量=("约稿数量", "sum"), 基础金额=("单价", "max"), 合计费用=("金额", "sum")
    )
    summary["发布形式"] = "原创"
    summary["约稿类型"] = "图文/视频"
    summary = summary[["媒体名称", "媒体等级", "发布形式", "约稿类型", "约稿数量", "基础金额", "合计费用"]]
    for row in dataframe_to_rows(summary, index=False, header=True):
        summary_sheet.append(row)

    header_fill = PatternFill("solid", fgColor="D9E8FF")
    thin = Side(style="thin", color="B8C4D6")
    for sheet in (detail_sheet, summary_sheet):
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="17365D")
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for row in sheet.iter_rows():
            for cell in row:
                cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
                cell.alignment = Alignment(vertical="center", wrap_text=True)
        for column in sheet.columns:
            letter = column[0].column_letter
            sheet.column_dimensions[letter].width = min(max(max(len(str(c.value or "")) for c in column) + 2, 12), 28)
    return workbook_bytes(workbook)


def payment_workbook_bytes() -> bytes:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "上传模板"
    sheet.merge_cells("B1:F1")
    sheet["A1"] = "TEMPLATE-BANK-YZH006"
    sheet["B1"] = "自助签约发起付款表格模板-银行卡(单个批次文件最大支持10000条订单,单笔订单最大支持金额可在『业务中心-合作信息』中查看,请勿修改此条信息)"
    sheet.append(["批次号(与文件名称一致，必填)", "总笔数", "总金额/元(以显示金额汇总)"])
    sheet.append(["6-付款", "=COUNTA(F5:F9420)", "=SUM(F5:F9420)"])
    sheet.append([
        "平台企业订单号(非必填)", "收款账号(个人银行卡号,必填)", "收款户名(真实姓名,必填)",
        "身份证号(必填)", "联系电话(签约手机号,必填)", "基础服务费金额/元(四舍五入至分,必填)",
        "备注(36个字符以内,非必填)"
    ])
    for row in PAYMENT_ROWS:
        sheet.append(row)

    dark_fill = PatternFill("solid", fgColor="1F4E78")
    light_fill = PatternFill("solid", fgColor="D9EAF7")
    thin = Side(style="thin", color="8EA9C1")
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = dark_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row_number in (2, 4):
        for cell in sheet[row_number]:
            cell.font = Font(bold=True, color="17365D")
            cell.fill = light_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row in sheet.iter_rows(min_row=1, max_row=4 + len(PAYMENT_ROWS), min_col=1, max_col=7):
        for cell in row:
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    sheet["C3"].number_format = '¥#,##0.00'
    for row_number in range(5, 5 + len(PAYMENT_ROWS)):
        sheet[f"B{row_number}"].number_format = "@"
        sheet[f"D{row_number}"].number_format = "@"
        sheet[f"E{row_number}"].number_format = "@"
        sheet[f"F{row_number}"].number_format = "0.00"
    widths = {"A": 22.4, "B": 41.5, "C": 14.4, "D": 21.6, "E": 18.5, "F": 20, "G": 29.5}
    for column, width in widths.items():
        sheet.column_dimensions[column].width = width
    sheet.freeze_panes = "A5"
    return workbook_bytes(workbook)


def output_files() -> dict[str, bytes]:
    return {
        "2-约稿资料_完成版.xlsx": result_workbook_bytes(),
        "6-付款.xlsx": payment_workbook_bytes(),
    }


def all_files_zip() -> bytes:
    output = BytesIO()
    with ZipFile(output, "w", ZIP_DEFLATED) as archive:
        for filename, content in output_files().items():
            archive.writestr(filename, content)
    return output.getvalue()


def hero(title: str, subtitle: str) -> None:
    st.markdown(f'<div class="hero"><h1>{title}</h1><p>{subtitle}</p></div>', unsafe_allow_html=True)


def cost_bar_chart(frame: pd.DataFrame, category: str, height: int = 330) -> None:
    chart = (
        alt.Chart(frame)
        .mark_bar(color="#165DFF", cornerRadiusTopLeft=4, cornerRadiusTopRight=4)
        .encode(
            x=alt.X(f"{category}:N", title=None, axis=alt.Axis(labelAngle=0, labelLimit=120)),
            y=alt.Y("金额:Q", title="费用（元）", axis=alt.Axis(format=",")),
            tooltip=[alt.Tooltip(f"{category}:N", title=category), alt.Tooltip("金额:Q", title="费用", format=",")],
        )
        .properties(height=height)
    )
    st.altair_chart(chart, use_container_width=True)


if "processed" not in st.session_state:
    st.session_state.processed = True
if "exception_data" not in st.session_state:
    st.session_state.exception_data = EXCEPTIONS.assign(修正内容="")
if "exception_editor_version" not in st.session_state:
    st.session_state.exception_editor_version = 0
if "exception_audit_message" not in st.session_state:
    st.session_state.exception_audit_message = ""

with st.sidebar:
    st.markdown("## 约稿平台")
    st.caption("POC · UI Demo v2")
    page = st.radio(
        "功能导航",
        ["首页概览", "数据处理", "约稿资料", "费用分析", "异常提醒", "文件输出"],
        label_visibility="collapsed",
    )
    st.divider()
    st.caption("演示数据状态")
    st.markdown('<span class="status done">● 数据正常</span>', unsafe_allow_html=True)
    st.caption("更新时间：2026-08-18 13:30")


if page == "首页概览":
    hero("约稿平台", "自动完成约稿资料整理、媒体信息匹配、费用计算及付款生成")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("任务状态", "已完成", "本次文件 1 / 1")
    c2.metric("媒体数量", "128", "已完成匹配")
    c3.metric("约稿数量", "256", "图文 + 视频")
    c4.metric("费用总额", "¥580,000", "3 项待确认", delta_color="inverse")
    st.subheader("业务处理流程")
    steps = ["链接解析", "资料整理", "媒体匹配", "账户补全", "费用计算", "付款生成"]
    cards = "".join(f'<div class="flow-step"><span class="flow-num">✓ {i}</span><br>{step}</div>' for i, step in enumerate(steps, 1))
    st.markdown(f'<div class="flow">{cards}</div>', unsafe_allow_html=True)
    st.subheader("本次处理摘要")
    left, right = st.columns([1.5, 1])
    with left:
        summary = DETAILS.groupby("发布平台", as_index=False)["金额"].sum()
        cost_bar_chart(summary, "发布平台", height=260)
    with right:
        st.markdown('<div class="panel"><b>数据校验提醒</b><br><br><span class="status warn">3 项待处理</span><br><br>账户信息、费用规则和媒体名称各有 1 项需要确认。</div>', unsafe_allow_html=True)

elif page == "数据处理":
    hero("数据处理", "上传本次链接表，系统自动生成约稿资料、费用汇总和付款文件")
    st.subheader("本次任务文件")
    st.caption("业务人员每次只需上传链接表")
    links_file = st.file_uploader("1-链接.xlsx", type=["xlsx"], key="task-links", help="本次约稿的全部发布及同步链接")

    st.markdown("#### 基础配置状态")
    s1, s2, s3 = st.columns(3)
    s1.success("约稿资料模板 · 已配置")
    s2.success("媒体库 · 已配置")
    s3.success("账户信息 · 已配置")
    s4, s5 = st.columns(2)
    s4.success("费用规则 · 已配置")
    s5.success("付款模板 · 已配置")

    with st.expander("首次初始化或配置变更时更新", expanded=False):
        st.caption("以下文件由管理员在后台维护，业务人员日常不需要上传。2-约稿资料仅保留两个 Sheet 的空白表头。")
        config_cols = st.columns(2)
        config_names = ["2-约稿资料_空白模板.xlsx", "3-媒体库.xlsx", "4-账户信息.xlsx", "5-费用.xlsx", "6-付款模板.xlsx"]
        for i, name in enumerate(config_names):
            with config_cols[i % 2]:
                st.file_uploader(name, type=["xlsx"], key=f"config-{name}")
        st.button("保存基础配置", use_container_width=True)

    st.info("当前为 UI 演示版本：未上传 1-链接.xlsx 时，点击处理将使用内置模拟链接数据。")
    if st.button("开始自动处理", type="primary", use_container_width=True):
        progress = st.progress(0)
        status = st.empty()
        for i, step in enumerate(["读取业务文件", "解析发布链接", "匹配媒体与账户", "执行费用规则", "完成数据校验", "生成付款文件"]):
            status.info(f"正在处理：{step}")
            progress.progress((i + 1) / 6)
        st.session_state.processed = True
        status.success("处理完成：1-链接.xlsx 已处理，约稿资料和付款文件已生成")
    if st.session_state.processed:
        st.success("最近一次任务已完成，可前往约稿资料、费用分析和文件输出查看结果。")

elif page == "约稿资料":
    hero("约稿资料", "查看、筛选本次处理后的约稿明细")
    f1, f2, f3 = st.columns(3)
    level = f1.selectbox("媒体等级", ["全部"] + sorted(DETAILS["媒体等级"].unique().tolist()))
    platform = f2.selectbox("发布平台", ["全部"] + sorted(DETAILS["发布平台"].unique().tolist()))
    state = f3.selectbox("状态", ["全部"] + sorted(DETAILS["状态"].unique().tolist()))
    filtered = DETAILS.copy()
    for column, value in [("媒体等级", level), ("发布平台", platform), ("状态", state)]:
        if value != "全部":
            filtered = filtered[filtered[column] == value]
    st.dataframe(
        filtered,
        use_container_width=True,
        hide_index=True,
        column_config={"单价": st.column_config.NumberColumn(format="¥%d"), "金额": st.column_config.NumberColumn(format="¥%d")},
    )
    st.caption(f"当前显示 {len(filtered)} 条演示记录；完整任务共 256 条约稿数据。")

elif page == "费用分析":
    hero("费用分析", "从约稿类型和媒体维度查看费用构成")
    c1, c2, c3 = st.columns(3)
    c1.metric("总费用", "¥580,000")
    c2.metric("图文费用", "¥350,000", "60.3%")
    c3.metric("视频费用", "¥230,000", "39.7%")
    st.subheader("TOP 媒体费用")
    top = DETAILS.nlargest(5, "金额")[["媒体名称", "金额"]]
    cost_bar_chart(top, "媒体名称")

elif page == "异常提醒":
    hero("数据校验提醒", "在线修正异常数据，并重新执行规则校对")
    exception_data = st.session_state.exception_data
    unresolved = exception_data[exception_data["状态"] != "已解决"]
    c1, c2, c3 = st.columns(3)
    c1.metric("待处理事项", str(len(unresolved)))
    c2.metric("待补充", str((exception_data["状态"] == "待补充").sum()))
    c3.metric("待确认", str((exception_data["状态"] == "待确认").sum()))

    st.subheader("异常数据在线处理")
    st.caption("在“修正内容”中填写正确数据，可同步调整状态；点击重新校对后，系统将再次执行校验规则。")
    edited_exceptions = st.data_editor(
        exception_data,
        use_container_width=True,
        hide_index=True,
        num_rows="fixed",
        disabled=["媒体", "校验事项", "处理建议"],
        key=f"exception-editor-{st.session_state.exception_editor_version}",
        column_config={
            "媒体": st.column_config.TextColumn("媒体", width="medium"),
            "校验事项": st.column_config.TextColumn("校验事项", width="medium"),
            "处理建议": st.column_config.TextColumn("处理建议", width="large"),
            "修正内容": st.column_config.TextColumn("修正内容", width="large", help="填写补充或确认后的正确数据"),
            "状态": st.column_config.SelectboxColumn(
                "状态", options=["待补充", "待确认", "已解决"], required=True, width="small"
            ),
        },
    )
    st.session_state.exception_data = edited_exceptions.copy()

    if st.button("重新校对", type="primary", use_container_width=True):
        checked = edited_exceptions.copy()
        original_status = dict(zip(EXCEPTIONS["媒体"], EXCEPTIONS["状态"]))
        for row_index, row in checked.iterrows():
            correction = str(row.get("修正内容", "") or "").strip()
            checked.at[row_index, "状态"] = "已解决" if correction else original_status.get(row["媒体"], "待确认")
        resolved_count = int((checked["状态"] == "已解决").sum())
        st.session_state.exception_data = checked
        st.session_state.exception_editor_version += 1
        st.session_state.exception_audit_message = f"重新校对完成：{resolved_count} 项已通过，{len(checked) - resolved_count} 项仍需处理。"
        st.rerun()

    if st.session_state.exception_audit_message:
        if len(unresolved) == 0:
            st.success(st.session_state.exception_audit_message)
        else:
            st.info(st.session_state.exception_audit_message)
    st.warning("演示说明：修正和重新校对为 UI 交互模拟；接入真实后台后将根据字段规则重新匹配和验证。")

else:
    hero("文件输出", "下载处理结果文件或一次性打包全部结果")
    st.subheader("处理结果文件")
    for filename, content in output_files().items():
        name_col, action_col = st.columns([5, 1])
        name_col.markdown(f'<div class="file-row"><span>✓ &nbsp; {filename}</span><span class="status done">已生成</span></div>', unsafe_allow_html=True)
        action_col.download_button("下载", content, filename, key=f"download-{filename}", use_container_width=True)
    st.divider()
    st.download_button("下载全部文件（ZIP）", all_files_zip(), "约稿费用验收_处理结果.zip", type="primary", use_container_width=True)

st.caption("POC UI Demo · 页面数据均为模拟数据，仅用于展示未来系统使用体验")
