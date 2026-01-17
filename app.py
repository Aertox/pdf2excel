import streamlit as st
import pdfplumber
import pandas as pd
import fitz  # PyMuPDF
from PIL import Image
import io
from streamlit_drawable_canvas import st_canvas
from collections import defaultdict

st.set_page_config(page_title="PDF表格提取工具", layout="wide")
st.title("PDF 表格提取工具")
st.markdown("上传PDF → 框选表格区域 → 导出Excel")


def extract_table_by_coordinates(cropped_page, row_tolerance=5, col_tolerance=10):
    """
    基于文本坐标智能分割表格（核心算法）
    适用于无边框或边框不完整的表格
    """
    # 提取所有文字及其坐标
    chars = cropped_page.chars
    if not chars:
        # 尝试提取 words
        words = cropped_page.extract_words(
            x_tolerance=3,
            y_tolerance=3,
            keep_blank_chars=True,
            use_text_flow=False
        )
        if not words:
            return None
        chars = words

    # 按 y 坐标（top）聚类分行
    rows_dict = defaultdict(list)
    for char in chars:
        y = char.get('top', char.get('y0', 0))
        x = char.get('x0', char.get('left', 0))
        text = char.get('text', '')

        # 找到最近的行
        matched_row = None
        for row_y in rows_dict.keys():
            if abs(y - row_y) <= row_tolerance:
                matched_row = row_y
                break

        if matched_row is not None:
            rows_dict[matched_row].append({'x': x, 'text': text, 'y': y})
        else:
            rows_dict[y].append({'x': x, 'text': text, 'y': y})

    if not rows_dict:
        return None

    # 按 y 排序行
    sorted_rows = sorted(rows_dict.items(), key=lambda x: x[0])

    # 收集所有 x 坐标，用于确定列边界
    all_x_coords = []
    for _, items in sorted_rows:
        for item in items:
            all_x_coords.append(item['x'])

    if not all_x_coords:
        return None

    # 聚类 x 坐标确定列
    all_x_coords = sorted(set(all_x_coords))
    col_boundaries = [all_x_coords[0]]
    for x in all_x_coords[1:]:
        if x - col_boundaries[-1] > col_tolerance:
            col_boundaries.append(x)

    # 构建表格
    table = []
    for row_y, items in sorted_rows:
        # 合并同一行中相邻的文字
        items_sorted = sorted(items, key=lambda x: x['x'])

        # 将文字分配到列
        row_cells = [''] * len(col_boundaries)
        for item in items_sorted:
            # 找到最近的列
            col_idx = 0
            min_dist = float('inf')
            for i, col_x in enumerate(col_boundaries):
                dist = abs(item['x'] - col_x)
                if dist < min_dist:
                    min_dist = dist
                    col_idx = i

            if row_cells[col_idx]:
                row_cells[col_idx] += ' ' + item['text']
            else:
                row_cells[col_idx] = item['text']

        # 清理单元格
        row_cells = [cell.strip() for cell in row_cells]
        if any(cell for cell in row_cells):
            table.append(row_cells)

    return table if table else None


def extract_table_by_words(cropped_page, row_tolerance=8, col_tolerance=15):
    """
    基于词组坐标分割（更适合英文和有空格分隔的文本）
    """
    words = cropped_page.extract_words(
        x_tolerance=3,
        y_tolerance=3,
        keep_blank_chars=False,
        use_text_flow=False
    )

    if not words:
        return None

    # 按 y 坐标聚类分行
    rows_dict = defaultdict(list)
    for word in words:
        y = word['top']
        matched_row = None
        for row_y in rows_dict.keys():
            if abs(y - row_y) <= row_tolerance:
                matched_row = row_y
                break
        if matched_row is not None:
            rows_dict[matched_row].append(word)
        else:
            rows_dict[y].append(word)

    # 按 y 排序
    sorted_rows = sorted(rows_dict.items(), key=lambda x: x[0])

    # 收集所有词的 x0 坐标
    all_x0 = []
    for _, words_in_row in sorted_rows:
        for w in words_in_row:
            all_x0.append(w['x0'])

    if not all_x0:
        return None

    # 聚类确定列边界
    all_x0 = sorted(set(all_x0))
    col_starts = [all_x0[0]]
    for x in all_x0[1:]:
        if x - col_starts[-1] > col_tolerance:
            col_starts.append(x)

    # 构建表格
    table = []
    for _, words_in_row in sorted_rows:
        words_sorted = sorted(words_in_row, key=lambda w: w['x0'])
        row_cells = [''] * len(col_starts)

        for w in words_sorted:
            col_idx = 0
            min_dist = float('inf')
            for i, col_x in enumerate(col_starts):
                dist = abs(w['x0'] - col_x)
                if dist < min_dist:
                    min_dist = dist
                    col_idx = i

            if row_cells[col_idx]:
                row_cells[col_idx] += ' ' + w['text']
            else:
                row_cells[col_idx] = w['text']

        row_cells = [cell.strip() for cell in row_cells]
        if any(cell for cell in row_cells):
            table.append(row_cells)

    return table if table else None


# 初始化 session state
if "pdf_bytes" not in st.session_state:
    st.session_state.pdf_bytes = None
if "current_page" not in st.session_state:
    st.session_state.current_page = 1

# 侧边栏：上传和设置
with st.sidebar:
    st.header("设置")
    uploaded_pdf = st.file_uploader("上传 PDF 文件", type="pdf")

    if uploaded_pdf:
        st.session_state.pdf_bytes = uploaded_pdf.read()

    st.subheader("提取方式")
    extract_method = st.selectbox(
        "选择提取方式",
        ["坐标智能分割（推荐）", "词组坐标分割", "传统线条识别", "传统文本识别"],
        help="坐标智能分割适用于无边框表格"
    )

    st.subheader("分割参数")
    row_tolerance = st.slider(
        "行间距容差",
        min_value=1, max_value=30, value=8,
        help="同一行文字的y坐标差异容许值，增大可合并多行文字"
    )
    col_tolerance = st.slider(
        "列间距容差",
        min_value=5, max_value=50, value=15,
        help="同一列文字的x坐标差异容许值，增大可合并相邻列"
    )

    st.subheader("显示设置")
    canvas_width = st.slider("预览宽度", 400, 1200, 800, 50)
    stroke_width = st.slider("框选线宽", 1, 5, 2)
    stroke_color = st.color_picker("框选颜色", "#FF0000")

if st.session_state.pdf_bytes:
    pdf_bytes = st.session_state.pdf_bytes
    pdf_doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    total_pages = len(pdf_doc)

    # 页面选择
    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        page_num = st.number_input(
            f"选择页面 (共 {total_pages} 页)",
            min_value=1,
            max_value=total_pages,
            value=st.session_state.current_page
        )
        st.session_state.current_page = page_num

    # 获取页面并转换为图像
    page = pdf_doc[page_num - 1]

    # 计算缩放比例
    original_width = page.rect.width
    original_height = page.rect.height
    scale = canvas_width / original_width
    canvas_height = int(original_height * scale)

    # 渲染图像
    mat = fitz.Matrix(scale * 2, scale * 2)
    pix = page.get_pixmap(matrix=mat)
    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
    img = img.resize((canvas_width, canvas_height), Image.Resampling.LANCZOS)

    st.markdown("### 在下方图片上框选表格区域")
    st.info("使用鼠标拖拽绘制矩形框选需要提取的表格区域")

    # 可绘制画布
    canvas_result = st_canvas(
        fill_color="rgba(255, 0, 0, 0.1)",
        stroke_width=stroke_width,
        stroke_color=stroke_color,
        background_image=img,
        drawing_mode="rect",
        height=canvas_height,
        width=canvas_width,
        key=f"canvas_{page_num}",
    )

    # 处理框选结果
    if canvas_result.json_data is not None:
        objects = canvas_result.json_data.get("objects", [])
        rects = [obj for obj in objects if obj.get("type") == "rect"]

        if rects:
            st.markdown(f"### 已框选 {len(rects)} 个区域")

            for i, rect in enumerate(rects):
                left = rect["left"] / scale
                top = rect["top"] / scale
                width = rect["width"] * rect.get("scaleX", 1) / scale
                height = rect["height"] * rect.get("scaleY", 1) / scale
                st.text(f"区域 {i+1}: ({left:.0f}, {top:.0f}) → ({left+width:.0f}, {top+height:.0f})")

            if st.button("提取表格并生成 Excel", type="primary"):
                with st.spinner("正在提取表格..."):
                    all_tables = []

                    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
                        plumber_page = pdf.pages[page_num - 1]

                        for i, rect in enumerate(rects):
                            left = rect["left"] / scale
                            top = rect["top"] / scale
                            width = rect["width"] * rect.get("scaleX", 1) / scale
                            height = rect["height"] * rect.get("scaleY", 1) / scale
                            bbox = (left, top, left + width, top + height)

                            try:
                                cropped = plumber_page.crop(bbox)
                                table = None

                                if extract_method == "坐标智能分割（推荐）":
                                    table = extract_table_by_coordinates(
                                        cropped,
                                        row_tolerance=row_tolerance,
                                        col_tolerance=col_tolerance
                                    )
                                elif extract_method == "词组坐标分割":
                                    table = extract_table_by_words(
                                        cropped,
                                        row_tolerance=row_tolerance,
                                        col_tolerance=col_tolerance
                                    )
                                elif extract_method == "传统线条识别":
                                    tables = cropped.extract_tables(table_settings={
                                        "vertical_strategy": "lines",
                                        "horizontal_strategy": "lines",
                                    })
                                    if tables:
                                        table = tables[0]
                                else:  # 传统文本识别
                                    tables = cropped.extract_tables(table_settings={
                                        "vertical_strategy": "text",
                                        "horizontal_strategy": "text",
                                    })
                                    if tables:
                                        table = tables[0]

                                if table:
                                    # 清理数据
                                    cleaned = [
                                        [("" if cell is None else str(cell).strip()) for cell in row]
                                        for row in table
                                    ]
                                    cleaned = [row for row in cleaned if any(cell for cell in row)]

                                    if cleaned:
                                        all_tables.append({
                                            "area": i + 1,
                                            "data": cleaned
                                        })
                                else:
                                    st.warning(f"区域 {i+1} 未识别到表格内容")

                            except Exception as e:
                                st.error(f"区域 {i+1} 提取失败: {e}")

                    if all_tables:
                        output = io.BytesIO()
                        with pd.ExcelWriter(output, engine="openpyxl") as writer:
                            for item in all_tables:
                                data = item["data"]

                                # 处理表头
                                if len(data) > 1:
                                    headers = data[0]
                                    seen = {}
                                    unique_headers = []
                                    for h in headers:
                                        h = str(h).strip() if h else ""
                                        if not h:
                                            h = "未命名"
                                        if h in seen:
                                            seen[h] += 1
                                            unique_headers.append(f"{h}_{seen[h]}")
                                        else:
                                            seen[h] = 0
                                            unique_headers.append(h)
                                    df = pd.DataFrame(data[1:], columns=unique_headers)
                                else:
                                    df = pd.DataFrame(data)
                                    df.columns = [f"列_{i+1}" for i in range(len(df.columns))]

                                sheet_name = f"区域{item['area']}"
                                df.to_excel(writer, sheet_name=sheet_name, index=False)

                                st.markdown(f"**{sheet_name}** ({df.shape[0]}行 × {df.shape[1]}列)")
                                st.dataframe(df, use_container_width=True)

                        output.seek(0)
                        st.download_button(
                            label="下载 Excel 文件",
                            data=output.getvalue(),
                            file_name="extracted_tables.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            type="primary"
                        )
                        st.success(f"成功提取 {len(all_tables)} 个表格！")
                    else:
                        st.warning("未在框选区域内找到表格内容")
        else:
            st.info("请在上方图片上拖拽鼠标框选表格区域")

    pdf_doc.close()
else:
    st.info("请在左侧上传 PDF 文件开始使用")

    st.markdown("""
    ### 使用说明
    1. 在左侧边栏上传 PDF 文件
    2. 选择要提取表格的页面
    3. 在预览图上用鼠标拖拽框选表格区域
    4. 点击"提取表格并生成 Excel"按钮
    5. 预览提取结果并下载 Excel 文件

    ### 提取方式说明
    - **坐标智能分割（推荐）**：基于文字坐标自动识别行列，适用于无边框表格
    - **词组坐标分割**：按词组分割，适合英文或空格分隔的内容
    - **传统线条识别**：依赖表格边框线条
    - **传统文本识别**：按文本间距推断表格结构
    """)
