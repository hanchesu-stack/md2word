import os
import re
import subprocess
import tempfile
import streamlit as st

st.set_page_config(
    page_title="Markdown 轉 Word 互動轉換器 (Pandoc)",
    page_icon="📄",
    layout="wide",
)

SAMPLE_MARKDOWN = """# 數學公式與方程式範例

本工具使用 **Pandoc** 將 Markdown 轉換為標準 Word（`.docx`）檔案，並支援 LaTeX 數學式。

## 1. 一元二次方程式

對於一般形式的一元二次方程式 $ax^2 + bx + c = 0$（其中 $a \\neq 0$），公式解為：

$$x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}$$

- 當 $\\Delta > 0$ 時，有兩個相異實根。
- 當 $\\Delta = 0$ 時，有重根 $x = -\\frac{b}{2a}$。
- 當 $\\Delta < 0$ 時，有一對共軛複數根。

## 2. 微積分與極限

$$\\int_{a}^{b} f(x)\\,dx = F(b) - F(a)$$

$$e = \\lim_{n \\to \\infty} \\left(1 + \\frac{1}{n}\\right)^n = \\sum_{k=0}^{\\infty} \\frac{1}{k!}$$

## 3. 常用公式對照表

| 公式名稱 | 數學算式 | 適用領域 |
| :--- | :---: | :--- |
| 畢氏定理 | $a^2 + b^2 = c^2$ | 幾何學 |
| 歐拉恆等式 | $e^{i\\pi} + 1 = 0$ | 複變分析 |
| 質能互換公式 | $E = mc^2$ | 相對論物理 |
| 圓面積公式 | $A = \\pi r^2$ | 基礎數學 |
"""

FONT_OPTIONS = {
    "微軟正黑體": "Microsoft JhengHei",
    "標楷體": "DFKai-SB",
    "新細明體": "PMingLiU",
    "Calibri / Arial": "Calibri",
}


def sanitize_filename(name: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|]+', "_", (name or "").strip())
    return cleaned or "markdown_export"


def convert_markdown_to_docx_with_pandoc(markdown_text: str, font_family: str) -> bytes:
    """呼叫系統 pandoc 將 Markdown 轉為 .docx 位元組資料"""
    with tempfile.TemporaryDirectory() as tmpdir:
        md_path = os.path.join(tmpdir, "input.md")
        docx_path = os.path.join(tmpdir, "output.docx")

        with open(md_path, "w", encoding="utf-8") as f:
            f.write(markdown_text)

        cmd = [
            "pandoc",
            md_path,
            "-f",
            "markdown+tex_math_dollars+tex_math_single_backslash+pipe_tables",
            "-t",
            "docx",
            "-o",
            docx_path,
            "-V",
            f"mainfont={font_family}",
            "-V",
            f"CJKmainfont={font_family}",
        ]

        try:
            subprocess.run(cmd, check=True, capture_output=True, text=True)
        except FileNotFoundError as exc:
            raise RuntimeError(
                "找不到系統指令 `pandoc`。請確認專案根目錄已包含 `packages.txt` 且內容為 `pandoc`。"
            ) from exc
        except subprocess.CalledProcessError as exc:
            err_msg = exc.stderr.strip() or exc.stdout.strip() or "未知錯誤"
            raise RuntimeError(f"Pandoc 轉換失敗：{err_msg}") from exc

        with open(docx_path, "rb") as f:
            return f.read()


if "md_content" not in st.session_state:
    st.session_state.md_content = SAMPLE_MARKDOWN

st.title("📄 Markdown 轉 Word 互動轉換器")
st.caption("使用 Pandoc 匯出 `.docx` 文件，支援即時 Markdown 與 LaTeX 預覽")

# 頂部設定列
col_fn, col_font, col_actions = st.columns([2, 1.5, 2.5])

with col_fn:
    raw_filename = st.text_input("輸出檔名（不含副檔名）", value="數學算式與方程式範例")

with col_font:
    selected_font_label = st.selectbox("匯出字體", list(FONT_OPTIONS.keys()), index=0)
    selected_font_value = FONT_OPTIONS[selected_font_label]

with col_actions:
    st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
    btn_col1, btn_col2, btn_col3 = st.columns(3)
    with btn_col1:
        if st.button("載入範例", use_container_width=True):
            st.session_state.md_content = SAMPLE_MARKDOWN
            st.rerun()
    with btn_col2:
        if st.button("清空內容", use_container_width=True):
            st.session_state.md_content = ""
            st.rerun()
    with btn_col3:
        uploaded_file = st.file_uploader(
            "上傳 .md",
            type=["md", "markdown", "txt"],
            label_visibility="collapsed",
        )

if uploaded_file is not None:
    st.session_state.md_content = uploaded_file.getvalue().decode("utf-8", errors="replace")

# 左右雙欄：編輯與預覽
left_col, right_col = st.columns(2, gap="large")

with left_col:
    st.subheader("編輯 Markdown")
    edited_text = st.text_area(
        "Markdown 內容",
        value=st.session_state.md_content,
        height=520,
        label_visibility="collapsed",
        placeholder="請在此貼上或輸入 Markdown 語法...",
    )
    st.session_state.md_content = edited_text

    char_count = len(edited_text)
    line_count = len(edited_text.splitlines()) if edited_text else 0
    st.caption(f"字元數：{char_count} ｜ 行數：{line_count}")

with right_col:
    st.subheader(f"即時預覽（字體：{selected_font_label}）")
    with st.container(border=True, height=520):
        st.markdown(
            f"""
            <style>
                .preview-box, .preview-box * {{
                    font-family: "{selected_font_value}", "Noto Sans TC", sans-serif !important;
                }}
            </style>
            <div class="preview-box">
            """,
            unsafe_allow_html=True,
        )
        if edited_text.strip():
            st.markdown(edited_text)
        else:
            st.info("目前尚無內容，請在左側輸入 Markdown 或載入範例。")
        st.markdown("</div>", unsafe_allow_html=True)

# 匯出 Word (.docx)
safe_name = sanitize_filename(raw_filename)
output_filename = f"{safe_name}.docx"

if edited_text.strip():
    try:
        docx_bytes = convert_markdown_to_docx_with_pandoc(
            edited_text, selected_font_value
        )
        st.download_button(
            label=f"⬇️ 下載 Word（{output_filename}）",
            data=docx_bytes,
            file_name=output_filename,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
            use_container_width=True,
        )
    except RuntimeError as e:
        st.error(str(e))
else:
    st.button("⬇️ 下載 Word（請先輸入內容）", disabled=True, use_container_width=True)