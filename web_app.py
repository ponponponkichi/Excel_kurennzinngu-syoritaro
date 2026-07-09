import streamlit as st
import pandas as pd
import numpy as np
import io
import datetime
import unicodedata
import re
import traceback

# --------------------------------------------------------------------
# ■ ページ基本設定
# --------------------------------------------------------------------
st.set_page_config(
    page_title="Excel_クレンジング処理太郎 Web版",
    layout="centered"
)

st.markdown("""
    <div style="margin-top: 5px; margin-bottom: 0px;">
        <h1 style="font-size: 2.0rem; color: var(--text-color); font-weight: 700; border: none; padding: 0; margin: 0;">
            Excel_クレンジング処理太郎 Web版
        </h1>
    </div>
""", unsafe_allow_html=True)
st.caption("Excel/CSVデータを読み込み、空白処理・全角半角統一・外れ値・欠損値の自動クレンジングを行います。")

# --------------------------------------------------------------------
# ■ 1. ファイル選択セクション
# --------------------------------------------------------------------
st.markdown("""
    <div style="border-left: 5px solid #107C41; padding-left: 10px; margin-top: 25px; margin-bottom: 10px;">
        <h2 style="font-size: 1.3rem; color: var(--text-color); font-weight: 700; margin: 0; padding: 0; border: none;">
            1. 対象ファイルのアップロード
        </h2>
    </div>
""", unsafe_allow_html=True)

uploaded_file = st.file_uploader(
    "クレンジング対象のExcel（.xlsx, .xls）またはCSVファイルを選択してください",
    type=["xlsx", "xls", "csv"],
    accept_multiple_files=False
)

if uploaded_file is not None:
    # データの読み込み
    try:
        if uploaded_file.name.lower().endswith('.csv'):
            df_raw = pd.read_csv(uploaded_file)
        else:
            df_raw = pd.read_excel(uploaded_file)
        
        st.success(f"読み込み成功: {uploaded_file.name} (総行数: {len(df_raw)}行, 総列数: {len(df_raw.columns)}列)")
    except Exception as e:
        st.error(f"ファイルの読み込みに失敗しました: {e}")
        st.stop()

    # --------------------------------------------------------------------
    # ■ 2. クレンジング条件の設定セクション
    # --------------------------------------------------------------------
    st.markdown("<hr style='border:0;border-top:1px solid var(--text-color);opacity:0.15;margin:20px 0;'>", unsafe_allow_html=True)
    st.markdown("""
        <div style="border-left: 5px solid #107C41; padding-left: 10px; margin-top: 0px; margin-bottom: 10px;">
            <h2 style="font-size: 1.3rem; color: var(--text-color); font-weight: 700; margin: 0; padding: 0; border: none;">
                2. クレンジング条件の設定
            </h2>
        </div>
    """, unsafe_allow_html=True)

    # ブロック1: セル内空白の処理
    with st.container(border=True):
        st.markdown("<b>【セル内空白の処理】</b>", unsafe_allow_html=True)
        blank_mode = st.radio(
            "空白の削除範囲",
            options=["セル内空白削除（データ前後のみ）", "セル内空白削除（すべて）"],
            index=0
        )

    st.markdown("<div style='margin-top: 10px;'></div>", unsafe_allow_html=True)

    # ブロック2: 文字列・型の整理
    with st.container(border=True):
        st.markdown("<b>【文字列・型の整理】</b>", unsafe_allow_html=True)
        unify_chars_var = st.checkbox("全角半角統一（英数字記号→半角、文字→全角）", value=True)
        convert_num_var = st.checkbox("数字列の自動数値化（カンマ等除去）", value=True)

    st.markdown("<div style='margin-top: 10px;'></div>", unsafe_allow_html=True)

    # ブロック3: 外れ値の処理
    with st.container(border=True):
        st.markdown("<b>【外れ値(IQR法)の処理（数値列のみ対象）】</b>", unsafe_allow_html=True)
        OUTLIER_LABELS = {
            "何もしない": "none",
            "欠損値(NaN)に変え、欠損値と同じ処理を行う": "nan",
            "境界値でクリッピング（数値列のみ対象）": "clip",
            "行削除（外れ値を含む行をすべて捨てる）": "drop"
        }
        outlier_selection = st.radio("外れ値の処理方法", options=list(OUTLIER_LABELS.keys()), index=0)
        outlier_mode = OUTLIER_LABELS[outlier_selection]

        # 数値列の取得
        num_cols = df_raw.select_dtypes(include=[np.number]).columns.tolist()

        protect_type_var = "batch"
        global_min_val, global_max_val = None, None
        column_settings = {}

        if num_cols:
            st.markdown("<div style='font-size: 0.9rem; color: #000080; font-weight: bold; margin-top: 10px;'>▼外れ値処理からの除外範囲（保護範囲）指定</div>", unsafe_allow_html=True)
            protect_type_label = st.radio("保護範囲の設定方法", options=["全数値列へ一括設定", "列ごとに設定"], index=0)
            protect_type_var = "batch" if protect_type_label == "全数値列へ一括設定" else "column"

            if protect_type_var == "batch":
                col1, col2 = st.columns(2)
                with col1:
                    g_min_input = st.text_input("最小値 (一括)", value="")
                with col2:
                    g_max_input = st.text_input("最大値 (一括)", value="")
                try:
                    global_min_val = float(g_min_input) if g_min_input else None
                    global_max_val = float(g_max_input) if g_max_input else None
                except ValueError:
                    st.warning("最小値・最大値には数値を入力してください。")
            else:
                st.markdown("<div style='font-size: 0.9rem;'>各列の保護範囲（空欄は制限なし）</div>", unsafe_allow_html=True)
                for col in num_cols:
                    c1, c2, c3 = st.columns([2, 1, 1])
                    with c1:
                        st.write(str(col)[:20])
                    with c2:
                        min_val = st.text_input(f"最小値 ({col})", key=f"min_{col}")
                    with c3:
                        max_val = st.text_input(f"最大値 ({col})", key=f"max_{col}")
                    
                    c_min = float(min_val) if min_val else None
                    c_max = float(max_val) if max_val else None
                    column_settings[col] = {"min": c_min, "max": c_max}

    st.markdown("<div style='margin-top: 10px;'></div>", unsafe_allow_html=True)

    # ブロック4: 欠損値の処理
    with st.container(border=True):
        st.markdown("<b>【欠損値(NaN)の処理（数値列のみ対象）】</b>", unsafe_allow_html=True)
        MISSING_LABELS = {
            "何もしない": "none",
            "中央値で埋める": "median",
            "平均値で埋める": "mean",
            "最頻値で埋める": "mode",
            "0で埋める": "zero",
            "行削除（欠損がある行をすべて捨てる）": "drop"
        }
        missing_selection = st.radio("欠損値の処理方法", options=list(MISSING_LABELS.keys()), index=0)
        missing_mode = MISSING_LABELS[missing_selection]

    # --------------------------------------------------------------------
    # ■ 3. 処理実行 & ダウンロード
    # --------------------------------------------------------------------
    st.markdown("<div style='margin-top: 25px;'></div>", unsafe_allow_html=True)

    if st.button("クレンジングを実行する", type="primary", use_container_width=True):
        try:
            with st.spinner("処理を実行中..."):
                df_cleaned = df_raw.copy()
                stats = {1: 0, 2: 0, 3: 0, 4: 0, 5: 0, 6: 0}
                change_map = pd.DataFrame(0, index=df_raw.index, columns=df_raw.columns)
                applied_protection_log = {}

                # 1. 文字列整理
                b_mode = "all" if blank_mode == "セル内空白削除（すべて）" else "strip"
                for col in df_cleaned.columns:
                    if df_cleaned[col].dtype == 'object':
                        for idx, val in df_cleaned[col].items():
                            if pd.isnull(val): continue
                            s_orig = str(val)
                            s = s_orig
                            if unify_chars_var:
                                s = unicodedata.normalize('NFKC', s)
                                if s != s_orig:
                                    stats[2] += 1
                                    change_map.at[idx, col] = 2
                            s_pre_space = s
                            s = re.sub(r'\s+', '', s) if b_mode == "all" else s.strip()
                            if s != s_pre_space:
                                stats[1] += 1
                                change_map.at[idx, col] = 1
                            df_cleaned.at[idx, col] = s

                # 2. 自動数値化
                if convert_num_var:
                    for col in df_cleaned.columns:
                        if df_cleaned[col].dtype == 'object':
                            temp = df_cleaned[col].astype(str).str.replace(',', '')
                            converted = pd.to_numeric(temp, errors='coerce')
                            if converted.notnull().sum() > len(df_cleaned) * 0.5:
                                mask = (df_cleaned[col].astype(str) != converted.astype(str)) & converted.notnull()
                                stats[2] += mask.sum()
                                change_map.loc[mask, col] = 2
                                df_cleaned[col] = converted

                num_cols_updated = df_cleaned.select_dtypes(include=[np.number]).columns.tolist()

                # 3. 外れ値処理
                is_batch = (protect_type_var == "batch")
                for col in num_cols_updated:
                    q1, q3 = df_cleaned[col].quantile(0.25), df_cleaned[col].quantile(0.75)
                    iqr = q3 - q1; low, high = q1 - 1.5 * iqr, q3 + 1.5 * iqr
                    p_min, p_max = (global_min_val, global_max_val) if is_batch else (None, None)
                    
                    if not is_batch and col in column_settings:
                        p_min = column_settings[col]["min"]
                        p_max = column_settings[col]["max"]
                    
                    f_min = p_min if p_min is not None else -np.inf
                    f_max = p_max if p_max is not None else np.inf
                    applied_protection_log[col] = f"{f_min} 〜 {f_max}"

                    outlier_mask = ((df_cleaned[col] < low) | (df_cleaned[col] > high)) & ~((df_cleaned[col] >= f_min) & (df_cleaned[col] <= f_max))
                    stats[5] += outlier_mask.sum()

                    if outlier_mode != "none":
                        if outlier_mask.any():
                            stats[6] += outlier_mask.sum()
                            if outlier_mode == "drop":
                                df_cleaned = df_cleaned[~outlier_mask]
                            else:
                                change_map.loc[outlier_mask, col] = 6
                                if outlier_mode == "clip": df_cleaned[col] = df_cleaned[col].clip(low, high)
                                elif outlier_mode == "nan": df_cleaned.loc[outlier_mask, col] = np.nan

                # 4. 欠損値処理
                stats[3] = df_cleaned[num_cols_updated].isnull().sum().sum()
                if missing_mode != "none":
                    if missing_mode == "drop":
                        null_rows = df_cleaned[num_cols_updated].isnull().any(axis=1)
                        stats[4] += df_cleaned.loc[null_rows, num_cols_updated].isnull().sum().sum()
                        df_cleaned = df_cleaned.dropna(subset=num_cols_updated)
                    else:
                        for col in num_cols_updated:
                            null_m = df_cleaned[col].isnull()
                            if null_m.any():
                                stats[4] += null_m.sum()
                                mask_to_mark = null_m & (change_map[col] == 0)
                                change_map.loc[mask_to_mark, col] = 4
                                if missing_mode == "zero": df_cleaned[col] = df_cleaned[col].fillna(0)
                                elif missing_mode == "mode":
                                    mv = df_cleaned[col].mode()
                                    if not mv.empty: df_cleaned[col] = df_cleaned[col].fillna(mv[0])
                                elif missing_mode in ["mean", "median"]:
                                    val = df_cleaned[col].mean() if missing_mode == "mean" else df_cleaned[col].median()
                                    if not pd.isnull(val): df_cleaned[col] = df_cleaned[col].fillna(val)

                # --- Excelデータ書き出し準備 ---
                excel_buffer = io.BytesIO()
                with pd.ExcelWriter(excel_buffer, engine='xlsxwriter') as writer:
                    df_cleaned.to_excel(writer, sheet_name='データクレンジング後', index=False)
                    wb = writer.book
                    ws_c = wb.add_worksheet('比較用_元データ')
                    
                    f1 = wb.add_format({'bg_color': '#CCEEFF', 'border': 1}) # 空白
                    f2 = wb.add_format({'bg_color': '#E2EFDA', 'border': 1}) # 文字・型
                    f4 = wb.add_format({'bg_color': '#C6EFCE', 'border': 1}) # 欠損
                    f6 = wb.add_format({'bg_color': '#FFD9E1', 'border': 1}) # 外れ値
                    h_fmt = wb.add_format({'bold': 1, 'bg_color': '#D9E1F2', 'border': 1})
                    n_fmt = wb.add_format({'border': 1})
                    
                    cols = df_raw.columns
                    for c, col in enumerate(cols): ws_c.write(0, c, col, h_fmt)
                    
                    cleaned_indices = set(df_cleaned.index)
                    for r, (idx, row) in enumerate(df_raw.iterrows()):
                        row_del = idx not in cleaned_indices
                        for c, col_name in enumerate(cols):
                            v_raw = row[col_name]
                            c_type = change_map.at[idx, col_name]
                            fmt = n_fmt
                            if row_del: fmt = f6
                            elif c_type == 1: fmt = f1
                            elif c_type == 2: fmt = f2
                            elif c_type == 4: fmt = f4
                            elif c_type == 6: fmt = f6
                            ws_c.write(r+1, c, v_raw if pd.notnull(v_raw) else "", fmt)
                    
                    ws_l = wb.add_worksheet('CleaningLog')
                    ws_l.set_column(0, 0, 45)
                    ws_l.set_column(1, 1, 55)
                    t_fmt = wb.add_format({'bold': 1, 'bg_color': '#4F81BD', 'font_color': 'white', 'border': 1})
                    v_fmt = wb.add_format({'border': 1, 'text_wrap': True, 'valign': 'top'})

                    ws_l.write(0, 0, "■ 処理設定・条件まとめ", t_fmt)
                    ws_l.write(0, 1, "", t_fmt)
                    base_data = [
                        ("処理日時", datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')),
                        ("元の行数", f"{len(df_raw)} 行"),
                        ("処理後の行数", f"{len(df_cleaned)} 行"),
                        ("空白除去モード", blank_mode),
                        ("全角半角統一", "実行" if unify_chars_var else "未実行"),
                        ("数字列の自動数値化", "実行" if convert_num_var else "未実行"),
                        ("外れ値(IQR法)処理設定", outlier_selection),
                        ("欠損値(NaN)処理設定", missing_selection),
                        ("外れ値保護モード", protect_type_label),
                    ]
                    for i, (k, v) in enumerate(base_data):
                        ws_l.write(i+1, 0, k, v_fmt)
                        ws_l.write(i+1, 1, str(v), v_fmt)

                    curr = len(base_data) + 2
                    ws_l.write(curr, 0, "■ 各数値列の最終適用保護範囲", t_fmt)
                    ws_l.write(curr, 1, "適用された範囲 (min 〜 max)", t_fmt)
                    for i, (col, r_str) in enumerate(applied_protection_log.items()):
                        ws_l.write(curr+i+1, 0, f"  - 列: {col}", v_fmt)
                        ws_l.write(curr+i+1, 1, r_str, v_fmt)

                    curr = curr + len(applied_protection_log) + 2
                    ws_l.write(curr, 0, "■ 処理統計（集計結果）", t_fmt)
                    ws_l.write(curr, 1, "数（セル単位）", t_fmt)
                    stats_rows = [
                        ("① セル内空白の処理数 (水色)", stats[1]),
                        ("② 文字列・型の整理数 (黄緑)", stats[2]),
                        ("③ 外れ値(IQR法)の検出数", stats[5]),
                        ("④ 外れ値(IQR法)処理での修正セル数 (ピンク)", stats[6]),
                        ("⑤ 欠損値の総数 (初期/外れ値由来含む)", stats[3]),
                        ("⑥ 欠損値処理での修正セル数 (緑)", stats[4]),
                    ]
                    for i, (k, v) in enumerate(stats_rows):
                        ws_l.write(curr+i+1, 0, k, v_fmt)
                        ws_l.write(curr+i+1, 1, str(v), v_fmt)

                download_data = excel_buffer.getvalue()
                now_str = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
                filename = f"cleansed_{now_str}.xlsx"

                st.success("処理が完了しました！以下のボタンから結果をダウンロードしてください。")
                
                st.download_button(
                    label="クレンジング結果をダウンロードする",
                    data=download_data,
                    file_name=filename,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )

        except Exception as e:
            st.error(f"処理中にエラーが発生しました。データ形式や設定を見直してください:\n{e}")
            st.code(traceback.format_exc())

# --------------------------------------------------------------------
# ■ 説明インフォメーション
# --------------------------------------------------------------------
st.markdown("<div style='margin-top: 15px;'></div>", unsafe_allow_html=True)
with st.expander("詳細な仕様・前提条件を確認する"):
    st.markdown("""
    **【処理の前提条件】**
    * 処理対象は1行目を見出しとした表形式データです。
    * 欠損値・外れ値処理は「数値」として認識された列にのみ適用されます。
    * 結果のExcelには「クレンジング後データ」「元のデータとの比較（色付け）」「処理ログ」の3シートが含まれます。
    """)