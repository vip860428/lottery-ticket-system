import pandas as pd
import streamlit as st
import io

# 設定頁面資訊
st.set_page_config(page_title="會員抽獎券數據整理系統", layout="wide")

st.title("🎟️ 會員銷售業績與抽獎券資料整理系統")
st.markdown("請上傳 **會員銷售業績**、**會員管理** 以及 **抽獎券格式** 樣板檔案，設定條件一各組張數與對應產品編號後點擊確認，系統將自動比對並產出對應的抽獎券檔案。")

# 上傳區按鈕樣式：淺藍色底色（不套用圓形）
st.markdown("""
<style>
/* 上傳檔案按鈕維持淺藍色底色 */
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

/* 精準限定：只有「新增列（＋）」按鈕才是藍色圓底白色加號 */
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
""", unsafe_allow_html=True)

# 1. 檔案上傳區塊
col1, col2, col3 = st.columns(3)
with col1:
    uploaded_sales = st.file_uploader("1️⃣ 上傳【會員銷售業績】(.xls / .xlsx)", type=["xls", "xlsx"])
with col2:
    uploaded_members = st.file_uploader("2️⃣ 上傳【會員管理】(.xls / .xlsx)", type=["xls", "xlsx"])
with col3:
    uploaded_template = st.file_uploader("3️⃣ 上傳【抽獎券格式】樣板(.xlsx)", type=["xlsx"])

# 2. 條件設定：動態雙欄規則列（張數 + 對應產品編號）+ 藍色圓形白色加號按鈕
st.subheader("⚙️ 條件設定")
st.markdown("【條件一】設定每組產品對應的抽獎券張數（每單位數量 × 設定張數；多個產品編號可用逗號、半形分號或換行分隔）：")

if "pid_rules" not in st.session_state:
    st.session_state.pid_rules = [
        {"tickets": 1, "pids": ""}
    ]

# 逐列渲染「設定張數」與「對應產品編號」
for idx, rule in enumerate(st.session_state.pid_rules):
    r_col1, r_col2, r_col3 = st.columns([1.2, 6.8, 1.2])
    with r_col1:
        ticket_val = st.number_input(
            f"第 {idx + 1} 組張數",
            min_value=1,
            step=1,
            value=int(rule.get("tickets", 1)),
            key=f"rule_tickets_{idx}",
            help="此組產品每 1 單位數量對應的抽獎券張數（例如輸入 1 或 7）"
        )
        st.session_state.pid_rules[idx]["tickets"] = int(ticket_val)

    with r_col2:
        pids_val = st.text_input(
            f"第 {idx + 1} 組對應產品編號",
            value=rule.get("pids", ""),
            placeholder="請輸入產品編號",
            key=f"rule_pids_{idx}",
            help="可輸入單一或多組產品編號（以逗號、分號或換行分隔）"
        )
        st.session_state.pid_rules[idx]["pids"] = pids_val

    with r_col3:
        st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
        if len(st.session_state.pid_rules) > 1:
            if st.button("移除", key=f"remove_rule_{idx}"):
                st.session_state.pid_rules.pop(idx)
                st.rerun()

# 藍色圓底白色「＋」號按鈕（新增一列）
add_col_btn, add_col_hint = st.columns([0.8, 10])
with add_col_btn:
    add_clicked = st.button("＋", key="add_rule_btn", help="點擊新增一組張數與產品編號設定列")
with add_col_hint:
    st.markdown("<div style='padding-top: 8px; color: #4B5563; font-size: 14px;'>點擊左側 <b>＋</b> 新增一列張數與產品編號設定</div>", unsafe_allow_html=True)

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
    parsed = [p.strip() for p in str(raw_pids).replace("\n", ",").replace(";", ",").split(",") if p.strip()]
    if parsed:
        valid_rule_count += 1
        for p in parsed:
            pid_to_mult[p] = mult
            all_rule_pids.add(p)

has_input = valid_rule_count > 0

# 動態 CSS：未輸入為紅色不可點選；已輸入為綠色可點選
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

primary_btn_css = """
<style>
div.stButton > button[kind="primary"] {
    background-color: __BG__ !important;
    color: white !important;
    font-size: 15px !important;
    font-weight: bold !important;
    padding: 8px 20px !important;
    border-radius: 8px !important;
    border: none !important;
    cursor: __CURSOR__ !important;
    opacity: __OPACITY__ !important;
    box-shadow: 0 2px 4px rgba(0,0,0,0.1);
    transition: 0.3s;
    width: auto !important;
}
div.stButton > button[kind="primary"]:hover {
    background-color: __HOVER__ !important;
}
</style>
""".replace("__BG__", btn_bg).replace("__CURSOR__", btn_cursor).replace("__OPACITY__", btn_opacity).replace("__HOVER__", btn_hover)

st.markdown(primary_btn_css, unsafe_allow_html=True)

st.markdown("<div style='height: 8px;'></div>", unsafe_allow_html=True)
run_clicked = st.button("🚀 確認並開始彙整", type="primary", disabled=not has_input)

# 只有在三個檔案皆已上傳，且使用者點擊了確認按鈕後才執行彙整
if uploaded_sales is not None and uploaded_members is not None and uploaded_template is not None:
    if run_clicked:
        try:
            # 通用檔案讀取函數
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
                    return pd.read_excel(uploaded_file, engine='openpyxl')
                except Exception:
                    pass
                try:
                    uploaded_file.seek(0)
                    return pd.read_excel(uploaded_file, engine='xlrd')
                except Exception:
                    pass
                uploaded_file.seek(0)
                content = uploaded_file.read()
                return pd.read_html(content.decode('utf-8', errors='ignore'))[0]

            # 讀取三個檔案
            df_sales = safe_read_file(uploaded_sales)
            df_members = safe_read_file(uploaded_members)
            df_template = pd.read_excel(uploaded_template, engine='openpyxl')

            template_columns = df_template.columns.tolist()

            # 清理銷售資料
            df_sales['會員編號'] = df_sales['會員編號'].astype(str).str.replace('="', '').str.replace('"', '').str.strip()
            df_sales['產品編號'] = df_sales['產品編號'].astype(str).str.replace('="', '').str.replace
