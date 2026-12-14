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


def clean_val(v):
    s = str(v).strip()
    if s.startswith('="') and s.endswith('"') and len(s) >= 3:
        s = s[2:-1]
    return s.replace('"', "").strip()


def clean_series(series):
    return series.map(clean_val)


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

            df_sales["會員編號"] = clean_series(df_sales["會員編號"])
            df_sales["產品編號"] = clean_series(df_sales["產品編號"])
            df_sales["會員名稱"] = df_sales["會員名稱"].astype(str).str.strip()
            df_sales["訂購單號"] = clean_series(df_sales["訂購單號"])
            df_sales["數量"] = pd.to_numeric(
                df_sales["數量"].astype(str).str.replace(",", "", regex=False), errors="coerce"
            ).fillna(0)
            df_sales["單價"] = pd.to_numeric(
                df_sales["單價"].astype(str).str.replace(",", "", regex=False), errors="coerce"
            ).fillna(0)
            df_sales["金額小計"] = pd.to_numeric(
                df_sales["金額小計"].astype(str).str.replace(",", "", regex=False), errors="coerce"
            ).fillna(0)
            df_sales["訂單總金額"] = pd.to_numeric(
                df_sales["訂單總金額"].astype(str).str.replace(",", "", regex=False), errors="coerce"
            ).fillna(0)

            df_members["會員編號"] = clean_series(df_members["會員編號"])

            id_col = next((c for c in df_members.columns if "身份證" in c or "身分證" in c), None)
            phone_col = next((c for c in df_members.columns if "手機" in c or "電話" in c), None)

            member_info_map = {}
            for _, row in df_members.iterrows():
                m_id = row["會員編號"]
                m_id_card = clean_val(row[id_col]) if id_col and pd.notna(row[id_col]) else ""
                m_phone = clean_val(row[phone_col]) if phone_col and pd.notna(row[phone_col]) else ""
                member_info_map[m_id] = {
                    "身份證字號": m_id_card if m_id_card != "nan" else "",
                    "手機號碼": m_phone if m_phone != "nan" else "",
                }

            # 1. 【條件一】：依各列設定之張數倍率計算（數量 × 對應設定張數）
            df_cond1 = df_sales[df_sales["產品編號"].isin(all_rule_pids)].copy()
            df_cond1["rule_tickets"] = df_cond1["數量"] * df_cond1["產品編號"].map(pid_to_mult).fillna(0)

            summary_cond1 = df_cond1.groupby(["會員編號", "會員名稱"])["rule_tickets"].sum().reset_index()
            summary_cond1.rename(columns={"rule_tickets": "cond1_tickets"}, inplace=True)

            # 2. 同單金額扣除規則：從「訂購單號」的「訂單總金額」扣除條件一產品的「金額小計」總和
            order_base = df_sales.groupby("訂購單號").agg(
                {"會員編號": "first", "會員名稱": "first", "訂單總金額": "first"}
            ).reset_index()

            order_cond1_subtotal = df_cond1.groupby("訂購單號")["金額小計"].sum().reset_index()
            order_cond1_subtotal.rename(columns={"金額小計": "excluded_subtotal"}, inplace=True)

            order_merged = pd.merge(order_base, order_cond1_subtotal, on="訂購單號", how="left")
            order_merged["excluded_subtotal"] = order_merged["excluded_subtotal"].fillna(0)
            order_merged["剩餘訂單金額"] = order_merged["訂單總金額"] - order_merged["excluded_subtotal"]

            # 3. 依照剩餘金額跑條件二與條件三級距計算
            def calc_remaining_tickets(amt):
                if amt >= 12800:
                    return int(amt // 12800) * 2
                if amt >= 6800:
                    return 1
                return 0

            order_merged["other_tickets"] = order_merged["剩餘訂單金額"].apply(calc_remaining_tickets)
            summary_other = order_merged.groupby(["會員編號", "會員名稱"])["other_tickets"].sum().reset_index()

            # 4. 合併所有條件結果
            all_members = df_sales[["會員編號", "會員名稱"]].drop_duplicates()
            merged = pd.merge(all_members, summary_cond1, on=["會員編號", "會員名稱"], how="left")
            merged = pd.merge(merged, summary_other, on=["會員編號", "會員名稱"], how="left")
            merged["cond1_tickets"] = merged["cond1_tickets"].fillna(0).astype(int)
            merged["other_tickets"] = merged["other_tickets"].fillna(0).astype(int)
            merged["抽獎券總共張數"] = merged["cond1_tickets"] + merged["other_tickets"]

            df_summary_export = merged[["會員編號", "會員名稱", "抽獎券總共張數"]].copy()
            df_summary_export = df_summary_export[df_summary_export["抽獎券總共張數"] > 0].reset_index(drop=True)

            # 5. 展開為【抽獎券格式】對應檔
            ticket_rows = []
            ticket_counter = 1

            for _, row in df_summary_export.iterrows():
                total_cnt = int(row["抽獎券總共張數"])
                m_id = row["會員編號"]
                m_name = row["會員名稱"]
                extra_info = member_info_map.get(m_id, {"身份證字號": "", "手機號碼": ""})

                for _ in range(total_cnt):
                    ticket_code = f"TH{ticket_counter:04d}"
                    row_dict = {col: None for col in template_columns}
                    row_dict["摸彩券編號"] = ticket_code
                    row_dict["會員編號"] = m_id
                    row_dict["會員姓名"] = m_name
                    if "身份證字號" in row_dict:
                        row_dict["身份證字號"] = extra_info["身份證字號"]
                    if "手機號碼" in row_dict:
                        row_dict["手機號碼"] = extra_info["手機號碼"]

                    ticket_rows.append(row_dict)
                    ticket_counter += 1

            df_ticket_export = pd.DataFrame(ticket_rows)

            st.success("✅ 資料比對與整理完成！")
            st.subheader("📥 檔案下載專區")

            st.markdown(
                """
                <style>
                div.stDownloadButton > button {
                    background-color: #E0F2FE !important;
                    color: #0369A1 !important;
                    font-size: 18px !important;
                    font-weight: bold !important;
                    padding: 14px 28px !important;
                    border-radius: 10px !important;
                    border: 2px solid #38BDF8 !important;
                    width: 100% !important;
                    box-shadow: 0 4px 6px rgba(0,0,0,0.05);
                    transition: 0.3s;
                }
                div.stDownloadButton > button:hover {
                    background-color: #BAE6FD !important;
                    border-color: #0284C7 !important;
                    color: #0C4A6E !important;
                }
                </style>
                """,
                unsafe_allow_html=True,
            )

            output_summary = io.BytesIO()
            with pd.ExcelWriter(output_summary, engine="openpyxl") as writer:
                df_summary_export.to_excel(writer, index=False, sheet_name="抽獎券彙總")
            output_summary.seek(0)

            output_tickets = io.BytesIO()
            with pd.ExcelWriter(output_tickets, engine="openpyxl") as writer:
                df_ticket_export.to_excel(writer, index=False, sheet_name="摸彩券明細")
            output_tickets.seek(0)

            d_col1, d_col2 = st.columns(2)
            with d_col1:
                st.download_button(
                    label="⬇️ 下載【會員抽獎券統計表.xlsx】",
                    data=output_summary,
                    file_name="會員抽獎券統計表.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            with d_col2:
                st.download_button(
                    label="⬇️ 下載【抽獎券明細表 (含身份證與手機).xlsx】",
                    data=output_tickets,
                    file_name="抽獎券明細表.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )

            st.markdown("---")
            st.subheader("📊 會員抽獎券統計預覽")
            st.dataframe(df_summary_export.head(10), use_container_width=True)

            st.subheader("🎟️ 抽獎券展開明細預覽")
            st.dataframe(df_ticket_export.head(10), use_container_width=True)

        except Exception as e:
            st.error(f"❌ 處理過程發生錯誤：{str(e)}")
    else:
        if not has_input:
            st.warning("⚠️ 請先在上方至少一組輸入產品編號，按鈕解鎖後即可點擊彙整資料。")
        else:
            st.info("💡 已設定張數與產品編號，請點擊左下方的 **「🚀 確認並開始彙整」** 按鈕開始計算。")
else:
    st.info("💡 請先上傳全部三個檔案（會員銷售業績、會員管理、抽獎券格式樣板）。")
