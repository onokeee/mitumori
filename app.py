import io
import os
import time
import streamlit as st
from streamlit_cookies_controller import CookieController
from concurrent.futures import ThreadPoolExecutor, as_completed
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from extractor import extract_quote_info

# ───────────────────────────────────────────
# ページ設定
# ───────────────────────────────────────────
st.set_page_config(
    page_title="見積書まとめツール",
    page_icon="📋",
    layout="wide",
)

# ───────────────────────────────────────────
# Cookie初期化
# ───────────────────────────────────────────
controller = CookieController()

# ───────────────────────────────────────────
# APIキー自動保存コールバック
# ───────────────────────────────────────────
def save_api_key():
    key = st.session_state.get("api_key_input", "")
    controller.set("openai_api_key", key)
    if key:
        os.environ["OPENAI_API_KEY"] = key

# ───────────────────────────────────────────
# タイトル
# ───────────────────────────────────────────
st.title("📋 見積書まとめツール")
st.caption("複数メーカーのPDF見積書をアップロードして、Excel一覧表に変換します。")

# ───────────────────────────────────────────
# サイドバー：APIキー管理
# ───────────────────────────────────────────
with st.sidebar:
    st.header("⚙️ 設定")

    saved_key = controller.get("openai_api_key") or ""

    api_key = st.text_input(
        "OpenAI API Key",
        type="password",
        value=saved_key,
        placeholder="sk-...",
        help="入力内容は自動的にブラウザに保存されます。",
        key="api_key_input",
        on_change=save_api_key,
    )

    if api_key:
        os.environ["OPENAI_API_KEY"] = api_key
        st.success("APIキー設定済み ✅（自動保存）")
    else:
        st.warning("OpenAI APIキーを入力してください")

    st.divider()

    # 並列数の設定
    max_workers = st.slider(
        "同時処理数",
        min_value=1,
        max_value=5,
        value=3,
        help="同時に処理するPDF数。多いほど速いですが、APIレート制限に引っかかりやすくなります。",
    )

    st.divider()
    st.markdown("### 使い方")
    st.markdown("""
1. APIキーを入力（自動保存されます）
2. 次回以降は自動入力されます
3. PDFをアップロード（複数可）
4. 「解析してExcelを生成」をクリック
5. Excelをダウンロード
""")

# ───────────────────────────────────────────
# ファイルアップロード
# ───────────────────────────────────────────
st.header("① PDFをアップロード")

uploaded_files = st.file_uploader(
    "見積書PDFをアップロード（複数選択可、最大50件）",
    type=["pdf"],
    accept_multiple_files=True,
)

if uploaded_files and len(uploaded_files) > 50:
    st.warning("一度に処理できるのは50件までです。最初の50件のみ処理します。")
    uploaded_files = uploaded_files[:50]

# ───────────────────────────────────────────
# 解析 & Excel生成
# ───────────────────────────────────────────
if uploaded_files:
    st.header("② 解析・出力")
    st.info(f"📂 {len(uploaded_files)} 件のPDFをアップロード済み　／　同時処理数：{max_workers if 'max_workers' in dir() else 3}")

    if st.button("🔍 解析してExcelを生成", type="primary", disabled=not api_key):
        # PDFのバイトデータを事前に全部読み込む
        file_data = [(f.name, f.read()) for f in uploaded_files]

        all_items = []
        errors = []
        results_map = {}

        progress = st.progress(0, text="解析を開始します...")
        status_placeholder = st.empty()
        completed_count = 0
        start_time = time.time()

        def process_file(name, pdf_bytes):
            items = extract_quote_info(pdf_bytes)
            return name, items

        with ThreadPoolExecutor(max_workers=max_workers) as executor:
            futures = {
                executor.submit(process_file, name, pdf_bytes): name
                for name, pdf_bytes in file_data
            }

            for future in as_completed(futures):
                name = futures[future]
                completed_count += 1
                elapsed = time.time() - start_time
                remaining = (elapsed / completed_count) * (len(file_data) - completed_count)

                progress.progress(
                    completed_count / len(file_data),
                    text=f"解析中... {completed_count}/{len(file_data)} 完了　残り約{int(remaining)}秒"
                )

                try:
                    _, items = future.result()
                    results_map[name] = items
                    maker = items[0]["メーカー名"] if items else "不明"
                    status_placeholder.success(f"✅ {name}　→　**{maker}**　/ {len(items)} 件")
                except Exception as e:
                    errors.append(f"{name}: {e}")
                    status_placeholder.error(f"❌ {name}：{e}")

        # 元のファイル順に並べ直す
        for name, _ in file_data:
            if name in results_map:
                all_items.extend(results_map[name])

        progress.progress(1.0, text=f"解析完了！　{len(file_data) - len(errors)} 件成功 / {len(errors)} 件失敗")

        if all_items:
            df = pd.DataFrame(all_items, columns=["メーカー名", "商品名", "数量", "金額"])

            # ───── Excel生成 ─────
            wb = Workbook()
            ws = wb.active
            ws.title = "見積まとめ"

            header_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
            header_fill = PatternFill("solid", start_color="2E5EAA")
            center = Alignment(horizontal="center", vertical="center")
            left = Alignment(horizontal="left", vertical="center")
            right_align = Alignment(horizontal="right", vertical="center")
            thin = Side(style="thin", color="AAAAAA")
            border = Border(left=thin, right=thin, top=thin, bottom=thin)

            headers = ["メーカー名", "商品名", "数量", "金額（円）"]
            for col, h in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col, value=h)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = center
                cell.border = border

            for row_idx, item in enumerate(all_items, 2):
                row_fill = PatternFill("solid", start_color="F0F4FA") if row_idx % 2 == 0 else PatternFill("solid", start_color="FFFFFF")

                ws.cell(row=row_idx, column=1, value=item["メーカー名"]).alignment = left
                ws.cell(row=row_idx, column=2, value=item["商品名"]).alignment = left

                qty_cell = ws.cell(row=row_idx, column=3, value=item["数量"])
                qty_cell.alignment = center
                qty_cell.number_format = "#,##0.##"

                price_cell = ws.cell(row=row_idx, column=4, value=item["金額"])
                price_cell.alignment = right_align
                price_cell.number_format = "#,##0"

                for col in range(1, 5):
                    c = ws.cell(row=row_idx, column=col)
                    c.fill = row_fill
                    c.border = border
                    c.font = Font(name="Arial", size=10)

            total_row = len(all_items) + 2
            ws.cell(row=total_row, column=1, value="合計").font = Font(name="Arial", bold=True, size=11)
            ws.cell(row=total_row, column=1).fill = PatternFill("solid", start_color="D9E1F2")
            ws.cell(row=total_row, column=1).alignment = center

            total_cell = ws.cell(row=total_row, column=4, value=f"=SUM(D2:D{total_row-1})")
            total_cell.font = Font(name="Arial", bold=True, size=11)
            total_cell.number_format = "#,##0"
            total_cell.alignment = right_align
            total_cell.fill = PatternFill("solid", start_color="D9E1F2")

            for col in range(1, 5):
                ws.cell(row=total_row, column=col).border = border

            ws.column_dimensions["A"].width = 22
            ws.column_dimensions["B"].width = 40
            ws.column_dimensions["C"].width = 10
            ws.column_dimensions["D"].width = 16

            ws.row_dimensions[1].height = 22
            for r in range(2, total_row + 1):
                ws.row_dimensions[r].height = 18

            buf = io.BytesIO()
            wb.save(buf)
            buf.seek(0)

            st.subheader("📊 抽出結果プレビュー")
            st.dataframe(
                df.style.format({"数量": "{:,.2f}", "金額": "¥{:,.0f}"}),
                use_container_width=True,
                hide_index=True,
            )

            total_amount = df["金額"].sum()
            col1, col2, col3 = st.columns(3)
            col1.metric("総件数", f"{len(df)} 件")
            col2.metric("メーカー数", f"{df['メーカー名'].nunique()} 社")
            col3.metric("合計金額", f"¥{total_amount:,.0f}")

            st.download_button(
                label="📥 Excelをダウンロード",
                data=buf,
                file_name="見積まとめ.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )
        else:
            st.error("抽出できたデータがありませんでした。PDFの内容を確認してください。")

        if errors:
            with st.expander(f"⚠️ エラー詳細（{len(errors)} 件）"):
                for e in errors:
                    st.text(e)

elif not uploaded_files:
    st.info("👆 PDFファイルをアップロードしてください。")
