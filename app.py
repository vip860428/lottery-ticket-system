import io
import pandas as pd
import streamlit as st

st.set_page_config(page_title="會員抽獎券數據整理系統", layout="wide")

st.title("🎟️ 會員銷售業績與抽獎券資料整理系統")
st.markdown(
    "請上傳 **會員銷售業績**、**會員管理** 以及 **抽獎券格式** 樣板檔案，"
    "設定條件一各組張數與對應產品編號後點擊確認，系統將自動比對並產出對應的抽獎券檔案。"
)

# 1. 上傳區按鈕樣式：淺藍色底色（不套用圓形）；精準限定只有「＋」按鈕為藍色圓底白色加號
st.markdown(
    """
    <style>
    div[data-testid="stFileUploader"] button {
        background-color: #E0F2FE !important;
        color: #0369A1 !important;
        border: 1px solid #7DD3FC !important;
        border-radius: 6px !important;
        font-weight: 600 !important;
    }
    div[data-testid="stFileUploader"] button:hover {
        background-color: #BAE6FD !important;
        color: #0C4A6E !important;
    }

    button[kind="secondary"].st-key-add_rule_btn,
    div.st-key-add_rule_btn button {
        border-radius: 50% !important;
        width: 42px !important;
        height: 42px !important;
        min-width: 42px !important;
        padding: 0 !important;
        background-color: #2563EB !important;
        color: #FFFFFF !important;
        border: none !important;
        font-size: 24px !important;
        font-weight: bold !important;
        line-height: 1 !important;
        display: flex !important;
        align-items: center !important;
        justify-content: center !important;
        box-shadow: 0 2px 6px rgba(37, 99, 235, 0.35) !important;
        transition: 0.2s !important;
    }
    button[kind="secondary"].st-key-add_rule_btn:hover,
    div.st-key-add_rule_btn button:hover {
        background-color: #1D4ED8 !important;
        color: #FFFFFF !important;
        transform: scale(1.05);
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# 2. 檔案上傳區塊
col1, col2, col3 = st.columns(3)
with col1:
    uploaded_sales = st.file_uploader("1️⃣ 上傳【會員銷售業績】(.xls / .xlsx)", type=["xls", "xlsx"])
with col2:
    uploaded_members = st.file_uploader("2️⃣ 上傳【會員管理】(.xls / .xlsx)", type=["xls", "xlsx"])
with col3:
    uploaded_template = st.file_uploader("3️⃣ 上傳【抽獎券格式】樣板(.xlsx)", type=["xlsx"])

# 3. 條件設定：動態雙欄規則列（張數 + 對應產品編號）+ 藍色圓形白色加號按鈕
st.subheader("⚙️ 條件設定")
st.markdown(
    "【條件一】設定每組產品對應的抽獎券張數（每單位數量 × 設定張數；"
    "多個產品編號可用逗號、半形分號或換行分隔）："
)

if "pid_rules" not in st.session_state:
    st.session_state.pid_rules = [{"tickets": 1, "pids": ""}]

for idx, rule in enumerate(st.session_state.pid_rules):
    r_col1, r_col2, r_col3 = st.columns([1.2, 6.8, 1.2])
    with r_col1:
        ticket_val = st.number_input(
            f"第 {idx + 1} 組張數",
            min_value=1,
            step=1,
            value=int(rule.get("tickets", 1)),
            key=f"rule_tickets_{idx}",
            help="此組產品每 1 單位數量對應的抽獎券張數（例如輸入 1 或 7）",
        )
        st.session_state.pid_rules[idx]["tickets"] = int(ticket_val)

    with r_col2:
        pids_val = st.text_input(
            f"第 {idx + 1} 組對應產品編號",
            value=rule.get("pids", ""),
            placeholder="請輸入產品編號",
            key=f"rule_pids_{idx}",
            help="可輸入單一或多組產品編號（以逗號、分號或換行分隔）",
        )
        st.session_state.pid_rules[idx]["pids"] = pids_val

    with r_col3:
        st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
        if len(st.session_state.pid_rules) > 1:
            if st.button("移除", key=f"remove_rule_{idx}"):
                st.session_state.pid_rules.pop(idx)
                st.rerun()

add_col_btn, add_col_hint = st.columns([0.8, 10])
with add_col_btn:
    add_clicked = st.button("＋", key="add_rule_btn", help="點擊新增一組張數與產品編號設定列")
with add_col_hint:
    st.markdown(
        "<div style='padding-top: 8px; color: #4B5563; font-size: 14px;'>"
        "點擊左側 <b>＋</b> 新增一列張數與產品編號設定</div>",
        unsafe_allow_html=True,
    )

if add_clicked:
    st.session_state.pid_rules.append({"tickets": 1, "pids": ""})
    st.rerun()

# 解析所有有效規則，並檢查是否至少有一組輸入了產品編號
pid_to_mult = {}
all_rule_pids = set()
valid_rule_count = 0

for rule in st.session_state.pid_rules:
    mult = int(rule.get("tickets", 1))
    raw_pids = rule.get("pids", "")
    parsed = [
        p.strip()
        for p in str(raw_pids).replace("\n", ",").replace(";", ",").split(",")
        if p.strip()
    ]
    if parsed:
        valid_rule_count += 1
        for p in parsed:
            pid_to_mult[p] = mult
            all_rule_pids.add(p)

has_input = valid_rule_count > 0

if not has_input:
    btn_bg = "#EF4444"
    btn_hover = "#DC2626"
    btn_cursor = "not-allowed"
    btn_opacity = "0.7"
else:
    btn_bg = "#10B981"
    btn_hover = "#059669"
    btn_cursor = "pointer"
    btn_opacity = "1.0"

primary_btn_css = (
    "<style>"
    "div.stButton > button[kind=\"primary\"] {"
    "background-color: " + btn_bg + " !important;"
    "color: white !important;"
    "font-size: 15px !important;"
    "font-weight: bold !important;"
    "padding: 8px 20px !important;"
    "border-radius: 8px !important;"
    "border: none !important;"
    "cursor: " + btn_cursor + " !important;"
    "opacity: " + btn_opacity + " !important;"
    "box-shadow: 0 2px 4px rgba(0,0,0,0.1);"
    "transition: 0.3s;"
    "width: auto !important;"
    "}"
    "div.stButton > button[kind=\"primary\"]:hover {"
    "background-color: " + btn_hover + " !important;"
    "}"
    "</style>"
)

st.markdown(primary_btn_css, unsafe_allow_html=True)
st.markdown("<div style='height: 8px;'></div>", unsafe_allow_html=True)
run_clicked = st.button("🚀 確認並開始彙整", type="primary", disabled=not has_input)


def safe_read_file(uploaded_file):
    try:
        uploaded_file.seek(0)
        dfs = pd.read_html(uploaded_file)
        if dfs and len(dfs) > 0:
            return dfs[0]
    except Exception:
        pass
    try:
        uploaded_file.seek(0)
        return pd.read_excel(uploaded_file, engine="openpyxl")
    except Exception:
        pass
    try:
        uploaded_file.seek(0)
        return pd.read_excel(uploaded_file, engine="xlrd")
    except Exception:
        pass
    uploaded_file.seek(0)
    content = uploaded_file.read()
    return pd.read_html(content.decode("utf-8", errors="ignore"))[0]


if uploaded_sales is not None and uploaded_members is not None and uploaded_template is not None:
    if run_clicked:
        try:
            df_sales = safe_read_file(uploaded_sales)
            df_members = safe_read_file(uploaded_members)
            df_template = pd.read_excel(uploaded_template, engine="openpyxl")
            template_columns = df_template.columns.tolist()

            df_sales["會員編號"] = (
                df_sales["會員編號"].astype(str).str.replace('="', "").str.replace('"', "").str.strip()
            )
            df_sales["產品編號"] = (
                df_sales["產品編號"].astype(str).str.replace('="', "").str.replace('"', "").str.strip()
            )
            df_sales["會員名稱"] = df_sales["會員名稱"].astype(str).str.strip()
            df_sales["訂購單號"] = (
                df_sales["訂購單號"].astype(str).str.replace('="', "").str.replace('"', "").str.strip()
            )
            df_sales["數量"] = pd.to_numeric(
                df_sales["數量"].astype(str).str.replace(",", ""), errors="coerce"
            ).fillna(0)
            df_sales["單價"] = pd.to_numeric(
                df_sales["單價"].astype(str).str.replace(",", ""), errors="coerce"
            ).fillna(0)
            df_sales["金額小計"] = pd.to_numeric(
                df_sales["金額小計"].astype(str).str.replace(",", ""), errors="coerce"
            ).fillna(0)
            df_sales["訂單總金額"] = pd.to_numeric(
                df_sales["訂單總金額"].astype(str).str.replace(",", ""), errors="coerce"
            ).fillna(0)

            df_members["會員編號"] = (
                df_members["會員編號"].astype(str).str.replace('="', "").str.replace('"', "").str.strip()
            )

            id_col = next((c for c in df_members.columns if "身份證" in c or "身分證" in c), None)
            phone_col = next((c for c in df_members.columns if "手機" in c or "電話" in c), None)

            member_info_map = {}
            for _, row in df_members.iterrows():
                m_id = row["會員編號"]
                m_id_card = (
                    str(row[id_col]).replace('="', "").replace('"', "").strip()
                    if id_col and pd.notna(row[id_col])
                    else ""
                )
                m_phone = (
                    str(row[phone_col]).replace('="', "").replace('"', "").strip()
                    if phone_col and pd.notna(row[phone_col])
                    else ""
                )
                member
