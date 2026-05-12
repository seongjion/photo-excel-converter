import streamlit as st
import os
import io
import math
import re
import datetime
from PIL import Image, ImageEnhance
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter

A4_W_MM = 210
A4_H_MM = 297
MM_TO_PX = 96 / 25.4
COL_WIDTH_UNIT = 7.5

def natural_sort_key(s):
    return [int(c) if c.isdigit() else c.lower() for c in re.split(r'(\d+)', s)]

def mm_to_col_width(mm):
    return (mm * MM_TO_PX) / COL_WIDTH_UNIT

def mm_to_row_height(mm):
    return mm * (72 / 25.4)

def auto_brighten(img, threshold=100):
    gray = img.convert('L')
    avg = sum(gray.getdata()) / (gray.width * gray.height)
    if avg < threshold:
        factor = min(threshold / avg, 2.5)
        img = ImageEnhance.Brightness(img).enhance(factor)
    return img

def sort_files(uploaded_files, sort_mode, sort_reverse):
    files = list(uploaded_files)
    if sort_mode == "이름 (가나다순)":
        files.sort(key=lambda f: natural_sort_key(f.name), reverse=sort_reverse)
    elif sort_mode == "파일 크기":
        files.sort(key=lambda f: f.size, reverse=sort_reverse)
    elif sort_mode == "확장자":
        files.sort(key=lambda f: (os.path.splitext(f.name)[1].lower(), natural_sort_key(f.name)), reverse=sort_reverse)
    return files

def generate_excel(files, cols, rows, padding_mm, title, show_page_num, rotation):
    wb = Workbook()
    margin_mm = 10
    gap_mm = 1
    title_h_mm = 12 if title else 0
    footer_h_mm = 8 if show_page_num else 0

    usable_w_mm = A4_W_MM - 2 * margin_mm - gap_mm * (cols - 1)
    usable_h_mm = A4_H_MM - 2 * margin_mm - title_h_mm - footer_h_mm - gap_mm * (rows - 1)
    cell_w_mm = usable_w_mm / cols
    cell_h_mm = usable_h_mm / rows
    img_w_mm = cell_w_mm - 2 * padding_mm
    img_h_mm = cell_h_mm - 2 * padding_mm

    photos_per_page = cols * rows
    total_pages = math.ceil(len(files) / photos_per_page)

    for page_idx in range(total_pages):
        page_files = files[page_idx * photos_per_page: (page_idx + 1) * photos_per_page]

        if page_idx == 0:
            ws = wb.active
            ws.title = "페이지 1"
        else:
            ws = wb.create_sheet(title=f"페이지 {page_idx + 1}")

        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.orientation = 'portrait'
        ws.page_setup.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1
        m = margin_mm / 25.4 * 0.03937
        ws.page_margins.left = m
        ws.page_margins.right = m
        ws.page_margins.top = m
        ws.page_margins.bottom = m

        col_offset = 1
        row_offset = 1

        ws.column_dimensions[get_column_letter(col_offset)].width = mm_to_col_width(margin_mm)
        cur_col = col_offset + 1
        for c in range(cols):
            ws.column_dimensions[get_column_letter(cur_col)].width = mm_to_col_width(cell_w_mm)
            cur_col += 1
            if c < cols - 1:
                ws.column_dimensions[get_column_letter(cur_col)].width = mm_to_col_width(gap_mm)
                cur_col += 1
        ws.column_dimensions[get_column_letter(cur_col)].width = mm_to_col_width(margin_mm)

        ws.row_dimensions[row_offset].height = mm_to_row_height(margin_mm)
        r_cur = row_offset + 1

        if title:
            ws.row_dimensions[r_cur].height = mm_to_row_height(title_h_mm)
            last_col = col_offset + 1 + (cols - 1) * 2
            title_cell = ws.cell(row=r_cur, column=col_offset + 1, value=title)
            title_cell.font = Font(name='맑은 고딕', size=16, bold=True)
            title_cell.alignment = Alignment(horizontal='center', vertical='center')
            ws.merge_cells(start_row=r_cur, start_column=col_offset + 1,
                           end_row=r_cur, end_column=last_col)
            r_cur += 1

        photo_start_row = r_cur

        for r in range(rows):
            ws.row_dimensions[photo_start_row + r * 2].height = mm_to_row_height(cell_h_mm)
            if r < rows - 1:
                ws.row_dimensions[photo_start_row + r * 2 + 1].height = mm_to_row_height(gap_mm)

        for idx, uploaded_file in enumerate(page_files):
            r = idx // cols
            c = idx % cols
            img_row = photo_start_row + r * 2
            img_col = col_offset + 1 + c * 2

            try:
                pil_img = Image.open(uploaded_file).convert('RGB')
                if rotation != 0:
                    pil_img = pil_img.rotate(-rotation, expand=True)
                pil_img = auto_brighten(pil_img)

                img_w_px = int(img_w_mm * MM_TO_PX)
                img_h_px = int(img_h_mm * MM_TO_PX)
                pil_img.thumbnail((img_w_px, img_h_px), Image.LANCZOS)

                buf = io.BytesIO()
                pil_img.save(buf, format='PNG')
                buf.seek(0)

                xl_img = XLImage(buf)
                xl_img.width = pil_img.width
                xl_img.height = pil_img.height
                pad_px = int(padding_mm * MM_TO_PX)
                xl_img.left = pad_px
                xl_img.top = pad_px
                ws.add_image(xl_img, ws.cell(row=img_row, column=img_col).coordinate)

            except Exception as e:
                ws.cell(row=img_row, column=img_col, value=f"[오류: {uploaded_file.name}]")

        r_footer = photo_start_row + rows * 2 - 1

        if show_page_num:
            ws.row_dimensions[r_footer].height = mm_to_row_height(footer_h_mm)
            last_col = col_offset + 1 + (cols - 1) * 2
            footer_cell = ws.cell(row=r_footer, column=col_offset + 1,
                                  value=f"- {page_idx + 1} / {total_pages} -")
            footer_cell.font = Font(name='맑은 고딕', size=10)
            footer_cell.alignment = Alignment(horizontal='center', vertical='center')
            ws.merge_cells(start_row=r_footer, start_column=col_offset + 1,
                           end_row=r_footer, end_column=last_col)
            r_footer += 1

        ws.row_dimensions[r_footer].height = mm_to_row_height(margin_mm)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output


# ── Streamlit UI ──────────────────────────────────────────

st.set_page_config(page_title="사진 → 엑셀 변환기", page_icon="🖼️", layout="centered")

st.title("🖼️ 사진 → 엑셀 변환기")
st.caption("사진을 업로드하면 A4 인쇄용 엑셀 파일로 만들어드립니다.")

# ① 사진 업로드
st.subheader("① 사진 업로드")
uploaded_files = st.file_uploader(
    "이미지 파일을 선택하세요 (여러 장 동시 선택 가능)",
    type=["jpg", "jpeg", "png", "bmp", "gif", "webp"],
    accept_multiple_files=True
)

if uploaded_files:
    st.success(f"✅ {len(uploaded_files)}장 업로드됨")

# ② 파일 정렬
st.subheader("② 파일 정렬 순서")
col_s1, col_s2 = st.columns([2, 1])
with col_s1:
    sort_mode = st.selectbox("정렬 기준", ["이름 (가나다순)", "파일 크기", "확장자"])
with col_s2:
    sort_reverse = st.checkbox("역순 (내림차순)", value=False)

if uploaded_files:
    sorted_files = sort_files(uploaded_files, sort_mode, sort_reverse)
    with st.expander(f"📋 파일 순서 미리보기 ({len(sorted_files)}개)"):
        for i, f in enumerate(sorted_files, 1):
            size_kb = f.size // 1024
            ext = os.path.splitext(f.name)[1].upper()
            st.text(f"{i:3d}.  {f.name:<40}  {size_kb:>5} KB  {ext}")
else:
    sorted_files = []

# ③ 배치 설정
st.subheader("③ 배치 설정")
col1, col2, col3 = st.columns(3)
with col1:
    cols = st.number_input("가로 (열 수)", min_value=1, max_value=8, value=3)
with col2:
    rows = st.number_input("세로 (행 수)", min_value=1, max_value=10, value=4)
with col3:
    padding_mm = st.number_input("셀 안쪽 여백 (mm)", min_value=0.0, max_value=20.0,
                                  value=2.0, step=0.5)

st.caption(f"📄 페이지당 사진 {int(cols) * int(rows)}장 / "
           f"총 {math.ceil(len(sorted_files) / (int(cols) * int(rows))) if sorted_files else 0}페이지 예상")

# ④ 사진 회전
st.subheader("④ 사진 회전 (전체 일괄)")
rotation_label = st.radio("회전 방향", ["회전 없음 (0°)", "오른쪽 90°", "180°", "왼쪽 90°"],
                           horizontal=True)
rotation_map = {"회전 없음 (0°)": 0, "오른쪽 90°": 90, "180°": 180, "왼쪽 90°": 270}
rotation = rotation_map[rotation_label]

# ⑤ 제목 / 쪽번호
st.subheader("⑤ 제목 / 쪽번호")
title = st.text_input("상단 제목 (비워두면 제목 없음)", value="")
show_page_num = st.checkbox("하단 쪽번호 표시", value=True)

# ⑥ 생성 버튼
st.divider()
if st.button("▶ 엑셀 파일 생성", type="primary", use_container_width=True):
    if not sorted_files:
        st.error("사진을 먼저 업로드해주세요.")
    else:
        with st.spinner("엑셀 파일 생성 중... 잠시만 기다려주세요"):
            try:
                excel_buf = generate_excel(
                    files=sorted_files,
                    cols=int(cols),
                    rows=int(rows),
                    padding_mm=float(padding_mm),
                    title=title.strip(),
                    show_page_num=show_page_num,
                    rotation=rotation
                )
                st.success("✅ 완료! 아래 버튼으로 다운로드하세요.")
                st.download_button(
                    label="⬇️ 엑셀 파일 다운로드",
                    data=excel_buf,
                    file_name=f"사진출력_{datetime.datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
            except Exception as e:
                st.error(f"오류 발생: {e}")
