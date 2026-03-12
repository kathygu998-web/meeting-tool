"""
会议纪要提取工具 - Streamlit 版
部署到 Streamlit Community Cloud 即可在线使用
"""

import io
import re

import streamlit as st
import pandas as pd
from docx import Document


def extract_meeting_info(file_bytes, filename):
    """从单个 Word 文档字节流中提取会议信息"""
    doc = Document(io.BytesIO(file_bytes))
    paragraphs = [p.text.strip() for p in doc.paragraphs]

    meeting_name = paragraphs[0] if len(paragraphs) > 0 else ""
    meeting_index = paragraphs[1] if len(paragraphs) > 1 else ""
    meeting_date = paragraphs[3] if len(paragraphs) > 3 else ""

    full_text = "\n".join(paragraphs)

    # 议题：提取 "如下：" 与 "参会人员" 之间的内容
    agenda_items = []
    agenda_match = re.search(r"如下：(.*?)参会人员", full_text, re.DOTALL)
    if agenda_match:
        agenda_block = agenda_match.group(1).strip()
        items = re.findall(r"([一二三四五六七八九十百]+、.+)", agenda_block)
        agenda_items = [item.strip() for item in items if item.strip()]
    if not agenda_items:
        agenda_items = [""]

    # 参会人员、列席人员、记录人员
    attendees = ""
    observers = ""
    recorder = ""
    participant_match = re.search(r"参会人员(.*)", full_text, re.DOTALL)
    if participant_match:
        p_text = participant_match.group(0).strip()
        att_match = re.search(r"参会人员[：:]\s*(.*?)(?:列席人员|记录人员|$)", p_text, re.DOTALL)
        if att_match:
            attendees = att_match.group(1).strip().rstrip("，,、 ")
        obs_match = re.search(r"列席人员[：:]\s*(.*?)(?:记录人员|$)", p_text, re.DOTALL)
        if obs_match:
            observers = obs_match.group(1).strip().rstrip("，,、 ")
        rec_match = re.search(r"记录人员[：:]\s*(.*?)$", p_text, re.DOTALL)
        if rec_match:
            recorder = rec_match.group(1).strip().rstrip(".,。，、 ")

    rows = []
    for item in agenda_items:
        rows.append({
            "会议名称": meeting_name,
            "会议序号": meeting_index,
            "时间": meeting_date,
            "会议议题和内容": item,
            "参会人员": attendees,
            "列席人员": observers,
            "记录人员": recorder,
        })
    return rows


# ——— 页面配置 ———
st.set_page_config(
    page_title="会议纪要提取工具",
    page_icon="📋",
    layout="centered",
)

# ——— 自定义样式 ———
st.markdown("""
<style>
    .block-container { max-width: 700px; padding-top: 2rem; }
    .stDownloadButton > button { width: 100%; }
</style>
""", unsafe_allow_html=True)

# ——— 标题 ———
st.title("📋 会议纪要提取工具")
st.caption("上传 Word 文档（.docx），自动提取会议信息，生成 Excel 汇总表")

# ——— 使用步骤 ———
with st.expander("📖 使用说明", expanded=False):
    st.markdown("""
    1. 点击下方「Browse files」选择 .docx 文件（可多选）
    2. 上传完成后自动提取信息
    3. 点击「下载 Excel」保存结果

    **输出列：** 会议名称 | 会议序号 | 时间 | 会议议题和内容 | 参会人员 | 列席人员 | 记录人员

    每个议题单独一行，同一会议的基本信息会重复显示。
    """)

# ——— 上传文件 ———
uploaded_files = st.file_uploader(
    "上传 .docx 文件",
    type=["docx"],
    accept_multiple_files=True,
    help="支持上传多个文件，每个文件不超过 200MB",
)

if uploaded_files:
    all_rows = []
    errors = []

    progress = st.progress(0, text="正在处理...")
    total = len(uploaded_files)

    for i, f in enumerate(uploaded_files):
        try:
            file_bytes = f.read()
            rows = extract_meeting_info(file_bytes, f.name)
            all_rows.extend(rows)
        except Exception as e:
            errors.append(f"{f.name}（{e}）")
        progress.progress((i + 1) / total, text=f"已处理 {i+1}/{total} 个文件")

    progress.empty()

    # 显示结果
    if all_rows:
        df = pd.DataFrame(all_rows)

        st.success(f"✅ 提取成功！共 {len(uploaded_files) - len(errors)} 个文件，{len(all_rows)} 条记录")

        if errors:
            st.warning(f"⚠️ {len(errors)} 个文件出错：" + "；".join(errors))

        # 预览表格
        st.dataframe(df, use_container_width=True, hide_index=True)

        # 生成 Excel 下载
        output = io.BytesIO()
        df.to_excel(output, index=False, engine="openpyxl")
        output.seek(0)

        st.download_button(
            label="📥 下载 Excel",
            data=output,
            file_name="会议信息汇总.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )
    else:
        st.error("❌ 未提取到任何数据。" + (" 错误: " + "；".join(errors) if errors else ""))

# ——— 页脚 ———
st.divider()
st.caption("会议纪要提取工具 v1.0 · 上传的文件不会被保存")
