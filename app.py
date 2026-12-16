
import hashlib
import html
import re
from datetime import datetime, timezone
from pathlib import Path

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import (
    coordinate_from_string,
    column_index_from_string
)
from supabase import create_client


# ============================================================
# 1. APP 基本設定
# ============================================================

st.set_page_config(
    page_title="倉儲儲位地圖",
    page_icon="📦",
    layout="wide"
)

BASE_DIR = Path(__file__).resolve().parent

MAP_CANDIDATES = [
    "地圖.xlsx",
    "地圖(1).xlsx"
]

COLOR_PALETTE = [
    "#F4A261", "#2A9D8F", "#E76F51", "#457B9D",
    "#9B5DE5", "#F15BB5", "#00A896", "#F4D35E",
    "#90BE6D", "#FF9F1C", "#A8DADC", "#B56576"
]


def now_utc():
    return datetime.now(timezone.utc).isoformat()


def get_color(cargo_code):

    number = int(
        hashlib.md5(
            cargo_code.encode("utf-8")
        ).hexdigest(),
        16
    )

    return COLOR_PALETTE[
        number % len(COLOR_PALETTE)
    ]


# ============================================================
# 2. Supabase 連線
# ============================================================

@st.cache_resource
def get_supabase():

    url = st.secrets.get("SUPABASE_URL", "").strip()
    key = st.secrets.get("SUPABASE_KEY", "").strip()

    if not url or not key:

        st.error(
            "找不到 Supabase 連線設定，"
            "請檢查 Streamlit Secrets。"
        )

        st.stop()

    return create_client(url, key)


sb = get_supabase()


def get_rows(table):

    return (
        sb.table(table)
        .select("*")
        .execute()
        .data or []
    )


# ============================================================
# 3. 讀取 Excel 地圖
# ============================================================

@st.cache_resource
def load_excel_map():

    selected_file = None

    for filename in MAP_CANDIDATES:

        file_path = BASE_DIR / filename

        if file_path.exists():
            selected_file = file_path
            break

    if selected_file is None:

        raise FileNotFoundError(
            "找不到 Excel 地圖，請確認 Repository 根目錄"
            "有地圖.xlsx 或地圖(1).xlsx。"
        )

    workbook = load_workbook(
        selected_file,
        data_only=True
    )

    worksheet = (
        workbook["工作表1"]
        if "工作表1" in workbook.sheetnames
        else workbook.active
    )

    return selected_file.name, workbook, worksheet


try:

    MAP_FILE, WORKBOOK, WS = load_excel_map()

except Exception as exc:

    st.error(f"讀取 Excel 地圖失敗：{exc}")
    st.stop()


MAX_ROW = WS.max_row
MAX_COL = WS.max_column


# ============================================================
# 4. 讀取 Excel 儲位名稱
# ============================================================

def read_excel_labels(ws):

    result = {}

    for row in ws.iter_rows():

        for cell in row:

            value = cell.value

            if (
                isinstance(value, str)
                and re.fullmatch(
                    r"[A-Z]\d{3}",
                    value.strip()
                )
            ):

                result[value.strip()] = cell.coordinate

    return result


LABEL_POSITIONS = read_excel_labels(WS)

LABEL_CODES = sorted(LABEL_POSITIONS.keys())


if not LABEL_CODES:

    st.error(
        "Excel 中找不到儲位名稱，請檢查地圖檔案。"
    )

    st.stop()


# ============================================================
# 5. 儲位延伸方向
# ============================================================

def get_direction(label_code):

    # E 開頭：向左
    # D 開頭：向右

    if label_code.startswith("E"):
        return -1

    if label_code.startswith("D"):
        return 1

    raise ValueError(
        "目前系統尚未設定此儲位的延伸方向。"
    )


def get_target_cells(label_code, board_count):

    if label_code not in LABEL_POSITIONS:

        raise ValueError(
            "找不到指定的儲位名稱。"
        )

    start_coordinate = LABEL_POSITIONS[label_code]

    col_letter, row_number = coordinate_from_string(
        start_coordinate
    )

    start_col = column_index_from_string(
        col_letter
    )

    direction = get_direction(label_code)

    target_cells = []

    for index in range(int(board_count)):

        # 儲位標籤本身不占用格數。
        # 第一板從標籤旁邊第一格開始。

        col_number = (
            start_col + direction * (index + 1)
        )

        if col_number < 1 or col_number > MAX_COL:

            raise ValueError(
                f"板數超出地圖範圍，"
                f"第 {index + 1} 格已超出 Excel 地圖。"
            )

        coordinate = (
            f"{get_column_letter(col_number)}"
            f"{row_number}"
        )

        target_cells.append(coordinate)

    return target_cells


# ============================================================
# 6. 資料庫讀取
# ============================================================

def get_all_cargo():

    return get_rows("cargo")


def get_all_occupancy():

    return get_rows("cargo_occupancy")


def get_occupied_cells(exclude_cargo_id=None):

    rows = get_all_occupancy()

    return {
        row["cell_id"]
        for row in rows
        if row.get("cargo_id") != exclude_cargo_id
    }


# ============================================================
# 7. 新增貨物
# ============================================================

def add_cargo(
    cargo_code,
    label_code,
    board_count
):

    cargo_code = cargo_code.strip()

    if not cargo_code:

        raise ValueError("請輸入貨號。")

    existing = get_all_cargo()

    if any(
        str(item.get("cargo_code", "")).casefold()
        == cargo_code.casefold()
        for item in existing
    ):

        raise ValueError(
            "這個貨號已經存在。"
        )

    target_cells = get_target_cells(
        label_code,
        board_count
    )

    occupied = get_occupied_cells()

    conflicts = [
        cell
        for cell in target_cells
        if cell in occupied
    ]

    if conflicts:

        raise ValueError(
            "指定位置已有其他貨物占用："
            + ", ".join(conflicts)
        )

    cargo_data = {
        "cargo_code": cargo_code,
        "start_label": label_code,
        "cell_count": int(board_count),
        "notes": "",
        "color": get_color(cargo_code),
        "status": "active"
    }

    inserted = (
        sb.table("cargo")
        .insert(cargo_data)
        .execute()
        .data or []
    )

    if not inserted:

        raise RuntimeError(
            "新增貨物失敗。"
        )

    cargo = inserted[0]
    cargo_id = cargo["id"]

    try:

        occupancy_data = [
            {
                "cargo_id": cargo_id,
                "cell_id": cell,
                "sequence_no": index + 1
            }
            for index, cell in enumerate(target_cells)
        ]

        sb.table("cargo_occupancy").insert(
            occupancy_data
        ).execute()

    except Exception:

        sb.table("cargo").delete().eq(
            "id", cargo_id
        ).execute()

        raise

    return cargo


# ============================================================
# 8. 修改貨物
# ============================================================

def update_cargo(
    cargo,
    new_code,
    new_label,
    new_count
):

    cargo_id = cargo["id"]

    new_code = new_code.strip()

    if not new_code:

        raise ValueError(
            "貨號不可空白。"
        )

    all_cargo = get_all_cargo()

    if any(
        item["id"] != cargo_id
        and str(
            item.get("cargo_code", "")
        ).casefold() == new_code.casefold()
        for item in all_cargo
    ):

        raise ValueError(
            "另一筆貨物已經使用這個貨號。"
        )

    new_cells = get_target_cells(
        new_label,
        new_count
    )

    conflicts = (
        set(new_cells)
        & get_occupied_cells(
            exclude_cargo_id=cargo_id
        )
    )

    if conflicts:

        raise ValueError(
            "新位置已有其他貨物占用："
            + ", ".join(sorted(conflicts))
        )

    old_rows = (
        sb.table("cargo_occupancy")
        .select("*")
        .eq("cargo_id", cargo_id)
        .execute()
        .data or []
    )

    old_rows = sorted(
        old_rows,
        key=lambda item: item.get("sequence_no", 0)
    )

    old_cells = [
        item["cell_id"]
        for item in old_rows
    ]

    # 刪除舊位置

    sb.table("cargo_occupancy").delete().eq(
        "cargo_id", cargo_id
    ).execute()

    try:

        # 寫入新位置

        sb.table("cargo_occupancy").insert(
            [
                {
                    "cargo_id": cargo_id,
                    "cell_id": cell,
                    "sequence_no": index + 1
                }
                for index, cell in enumerate(new_cells)
            ]
        ).execute()

        # 更新貨物資料

        sb.table("cargo").update(
            {
                "cargo_code": new_code,
                "start_label": new_label,
                "cell_count": int(new_count),
                "color": get_color(new_code),
                "updated_at": now_utc()
            }
        ).eq(
            "id", cargo_id
        ).execute()

    except Exception:

        # 嘗試還原舊位置

        try:

            sb.table("cargo_occupancy").delete().eq(
                "cargo_id", cargo_id
            ).execute()

            if old_cells:

                sb.table("cargo_occupancy").insert(
                    [
                        {
                            "cargo_id": cargo_id,
                            "cell_id": cell,
                            "sequence_no": index + 1
                        }
                        for index, cell in enumerate(old_cells)
                    ]
                ).execute()

        except Exception:

            st.error(
                "舊位置還原失敗，請檢查 Supabase 資料。"
            )

        raise


# ============================================================
# 9. 刪除貨物
# ============================================================

def delete_cargo(cargo):

    cargo_id = cargo["id"]

    sb.table("cargo_occupancy").delete().eq(
        "cargo_id", cargo_id
    ).execute()

    sb.table("cargo").delete().eq(
        "id", cargo_id
    ).execute()


# ============================================================
# 10. Excel 地圖尺寸（優化版）
# ============================================================

def get_column_width(col):

    letter = get_column_letter(col)

    width = WS.column_dimensions[letter].width

    return float(
        width if width else 8.43
    )


def get_row_height(row):

    height = WS.row_dimensions[row].height

    return float(
        height if height else 20
    )


def build_map_geometry():

    x_edges = [0.0]
    y_edges = [0.0]

    # --------------------------------------------------------
    # A. 找出儲位名稱所在欄位
    # 直接讀取 Excel，避免 LABEL_POSITIONS 執行順序問題
    # --------------------------------------------------------

    label_cols = set()

    for row in range(1, MAX_ROW + 1):

        for col in range(1, MAX_COL + 1):

            value = WS.cell(row, col).value

            if (
                isinstance(value, str)
                and re.fullmatch(
                    r"[A-Z]\d{3}",
                    value.strip()
                )
            ):

                label_cols.add(col)

    # 儲位名稱右側緊鄰的欄位
    right_neighbor_cols = {
        col + 1
        for col in label_cols
        if col + 1 <= MAX_COL
    }

    # 一般存放格標準寬度
    normal_width = 8.43 * 0.5

    # --------------------------------------------------------
    # B. 計算每一欄的寬度
    # --------------------------------------------------------

    for col in range(1, MAX_COL + 1):

        original_width = max(
            1.0,
            get_column_width(col)
        )

        if col in label_cols:

            # 儲位名稱格保留較大的寬度
            new_width = max(
                original_width,
                8.43
            )

        else:

            # 一般存放格縮小為原本的一半
            new_width = original_width * 0.5

            # 儲位名稱右側窄格恢復標準寬度
            if col in right_neighbor_cols:

                new_width = max(
                    new_width,
                    normal_width
                )

        x_edges.append(
            x_edges[-1] + new_width
        )

    # --------------------------------------------------------
    # C. 整體高度縮小 10%
    # --------------------------------------------------------

    for row in range(1, MAX_ROW + 1):

        original_height = max(
            8.0,
            get_row_height(row) / 1.5
        )

        new_height = original_height * 0.9

        y_edges.append(
            y_edges[-1] + new_height
        )

    return x_edges, y_edges


X_EDGES, Y_EDGES = build_map_geometry()


# ============================================================
# 11. SVG 地圖繪製
# ============================================================

def get_cell_fill(cell):

    try:

        fg = cell.fill.fgColor

        if (
            cell.fill.fill_type
            and fg.type == "rgb"
            and fg.rgb
        ):

            return "#" + fg.rgb[-6:]

    except Exception:
        pass

    return "#FFFFFF"


def get_cell_border(cell):

    try:

        if (
            cell.border.left.style
            or cell.border.right.style
            or cell.border.top.style
            or cell.border.bottom.style
        ):

            return "#777777"

    except Exception:
        pass

    return "#D0D0D0"


def svg_text(
    x,
    y,
    value,
    size=3.5,
    color="#222222",
    angle=0,
    weight="normal",
    max_width=None
):

    value = html.escape(str(value))

    transform = ""

    if angle:

        transform = (
            f' transform="rotate({angle} {x} {y})"'
        )

    text_length = ""

    if max_width and max_width > 0:

        text_length = (
            f' textLength="{max_width}"'
            f' lengthAdjust="spacingAndGlyphs"'
        )

    return (
        f'<text x="{x}" y="{y}" '
        f'text-anchor="middle" '
        f'dominant-baseline="middle" '
        f'font-family="Arial, sans-serif" '
        f'font-size="{size}" '
        f'font-weight="{weight}" '
        f'fill="{color}"'
        f'{text_length}'
        f'{transform}>'
        f'{value}</text>'
    )


def render_map():

    # 讀取資料庫

    cargos = get_all_cargo()
    occupancies = get_all_occupancy()

    cargo_by_id = {
        item["id"]: item
        for item in cargos
    }

    occupancy_map = {}

    for item in occupancies:

        cargo = cargo_by_id.get(
            item.get("cargo_id")
        )

        if cargo:

            occupancy_map[item["cell_id"]] = cargo

    width = X_EDGES[-1]
    height = Y_EDGES[-1]

    parts = []

    parts.append(
        f'<svg xmlns="http://www.w3.org/2000/svg" '
        f'viewBox="0 0 {width} {height}" '
        f'width="100%" height="auto" '
        f'preserveAspectRatio="xMidYMid meet">'
    )

    parts.append(
        '<rect width="100%" height="100%" fill="#FFFFFF"/>'
    )

    # --------------------------------------------------------
    # A. Excel 原始格線及底色
    # --------------------------------------------------------

    for row in range(1, MAX_ROW + 1):

        for col in range(1, MAX_COL + 1):

            cell = WS.cell(row, col)

            x0 = X_EDGES[col - 1]
            x1 = X_EDGES[col]

            y0 = Y_EDGES[row - 1]
            y1 = Y_EDGES[row]

            cell_width = x1 - x0
            cell_height = y1 - y0

            fill = get_cell_fill(cell)
            border = get_cell_border(cell)

            parts.append(
                f'<rect x="{x0}" y="{y0}" '
                f'width="{cell_width}" '
                f'height="{cell_height}" '
                f'fill="{fill}" '
                f'stroke="{border}" '
                f'stroke-width="0.6"/>'
            )

            value = (
                str(cell.value).strip()
                if cell.value is not None
                else ""
            )

            if value and value != "走道":

                font_size = min(
                    4.0,
                    cell_width * 0.30,
                    cell_height * 0.42
                )

                font_size = max(
                    2.2,
                    font_size
                )

                parts.append(
                    svg_text(
                        (x0 + x1) / 2,
                        (y0 + y1) / 2,
                        value,
                        size=font_size,
                        max_width=cell_width * 0.86
                    )
                )

    # --------------------------------------------------------
    # B. 合併儲存格
    # --------------------------------------------------------

    for merged in WS.merged_cells.ranges:

        min_col, min_row, max_col, max_row = merged.bounds

        x0 = X_EDGES[min_col - 1]
        x1 = X_EDGES[max_col]

        y0 = Y_EDGES[min_row - 1]
        y1 = Y_EDGES[max_row]

        parts.append(
            f'<rect x="{x0}" y="{y0}" '
            f'width="{x1-x0}" '
            f'height="{y1-y0}" '
            f'fill="#E9ECEF" '
            f'stroke="#AAB2BD" '
            f'stroke-width="1"/>'
        )

        merged_value = str(
            WS.cell(min_row, min_col).value or ""
        ).strip()

        if merged_value:

            angle = (
                -90
                if merged_value == "走道"
                else 0
            )

            parts.append(
                svg_text(
                    (x0 + x1) / 2,
                    (y0 + y1) / 2,
                    merged_value,
                    size=3.8,
                    color="#555555",
                    angle=angle,
                    max_width=min(
                        (x1 - x0) * 0.85,
                        (y1 - y0) * 0.85
                    )
                )
            )

    # --------------------------------------------------------
    # C. 已登記貨物
    # --------------------------------------------------------

    for cell_id, cargo in occupancy_map.items():

        try:

            col_letter, row_number = coordinate_from_string(
                cell_id
            )

            col_number = column_index_from_string(
                col_letter
            )

            if not (
                1 <= row_number <= MAX_ROW
                and 1 <= col_number <= MAX_COL
            ):

                continue

            x0 = X_EDGES[col_number - 1]
            x1 = X_EDGES[col_number]

            y0 = Y_EDGES[row_number - 1]
            y1 = Y_EDGES[row_number]

        except Exception:

            continue

        cell_width = x1 - x0
        cell_height = y1 - y0

        color = cargo.get("color") or "#F4A261"

        parts.append(
            f'<rect x="{x0+0.3}" y="{y0+0.3}" '
            f'width="{max(0, cell_width-0.6)}" '
            f'height="{max(0, cell_height-0.6)}" '
            f'fill="{color}" '
            f'fill-opacity="0.88" '
            f'stroke="#333333" '
            f'stroke-width="1"/>'
        )

        cargo_code = str(
            cargo.get("cargo_code", "")
        )

        cargo_font_size = min(
            3.4,
            cell_width * 0.25,
            cell_height * 0.36
        )

        cargo_font_size = max(
            2.0,
            cargo_font_size
        )

        parts.append(
            svg_text(
                (x0 + x1) / 2,
                (y0 + y1) / 2,
                cargo_code,
                size=cargo_font_size,
                color="#111111",
                weight="bold",
                max_width=cell_width * 0.88
            )
        )

    parts.append("</svg>")

    svg_content = "".join(parts)

    # --------------------------------------------------------
    # D. 顯示地圖
    # --------------------------------------------------------

    display_width = 1600

    display_height = int(
        display_width * height / width
    )

    display_height = max(
        700,
        display_height
    )

    html_content = f"""
    <!DOCTYPE html>
    <html>
    <head>
    <meta charset="UTF-8">
    <style>
        html, body {{
            margin: 0;
            padding: 0;
            width: 100%;
            background: white;
            overflow-x: auto;
        }}

        .map-container {{
            width: 100%;
            overflow-x: auto;
            overflow-y: auto;
            background: white;
        }}

        .map-container svg {{
            display: block;
            width: 100%;
            height: auto;
            min-width: 1000px;
        }}
    </style>
    </head>
    <body>
        <div class="map-container">
            {svg_content}
        </div>
    </body>
    </html>
    """

    component_height = min(
        1800,
        max(750, display_height + 30)
    )

    components.html(
        html_content,
        height=component_height,
        scrolling=True
    )


# ============================================================
# 12. APP 主畫面
# ============================================================

st.title("📦 倉儲儲位地圖")

st.caption(
    "輸入貨號、板數及指定儲位，系統自動更新地圖。"
)

page = st.sidebar.radio(
    "功能選單",
    [
        "儲位地圖",
        "新增貨物",
        "貨物清單／管理"
    ]
)


# ============================================================
# 13. 儲位地圖
# ============================================================

if page == "儲位地圖":

    st.subheader("倉儲位置分布")

    render_map()

    st.caption(
        "同一批貨物會使用相同顏色。"
        "貨物跨越空白區域時，空白格也會一起上色。"
    )


# ============================================================
# 14. 新增貨物
# ============================================================

elif page == "新增貨物":

    st.subheader("新增貨物")

    st.info(
        "1 板代表地圖上的 1 格。"
        "儲位名稱本身不占用板數，"
        "從儲位旁邊第一格開始計算。"
    )

    with st.form("add_cargo_form"):

        cargo_code = st.text_input(
            "貨號",
            placeholder="例如：80006S1"
        )

        board_count = st.number_input(
            "板數",
            min_value=1,
            max_value=100,
            value=1,
            step=1
        )

        start_label = st.selectbox(
            "起始儲位名稱",
            LABEL_CODES
        )

        direction = (
            "向左"
            if get_direction(start_label) == -1
            else "向右"
        )

        st.caption(
            f"此儲位從標籤旁邊開始：{direction}延伸"
        )

        submitted = st.form_submit_button(
            "新增貨物並更新地圖",
            type="primary"
        )

    if submitted:

        try:

            result = add_cargo(
                cargo_code,
                start_label,
                int(board_count)
            )

            st.success(
                f"貨物 {result['cargo_code']} 已新增，"
                f"共占用 {board_count} 格。"
            )

            st.rerun()

        except Exception as exc:

            st.error(
                f"新增失敗：{exc}"
            )


# ============================================================
# 15. 貨物清單與管理
# ============================================================

elif page == "貨物清單／管理":

    st.subheader("貨物清單")

    cargos = get_all_cargo()
    occupancies = get_all_occupancy()

    if not cargos:

        st.info(
            "目前尚未登記貨物。"
        )

    else:

        occupancy_by_cargo = {}

        for item in occupancies:

            cargo_id = item.get("cargo_id")

            occupancy_by_cargo.setdefault(
                cargo_id,
                []
            ).append(item)

        display_data = []

        for cargo in cargos:

            cells = [
                item["cell_id"]
                for item in occupancy_by_cargo.get(
                    cargo["id"],
                    []
                )
            ]

            cells = sorted(
                cells,
                key=lambda item: (
                    int(
                        re.search(
                            r"\d+",
                            item
                        ).group()
                    ),
                    item
                )
            )

            display_data.append({
                "貨號": cargo.get("cargo_code"),
                "板數": cargo.get("cell_count"),
                "起始儲位": cargo.get("start_label"),
                "占用位置": ", ".join(cells)
            })

        df = pd.DataFrame(display_data)

        keyword = st.text_input(
            "搜尋貨號"
        )

        if keyword:

            df = df[
                df["貨號"].astype(str).str.contains(
                    keyword,
                    case=False,
                    na=False
                )
            ]

        st.dataframe(
            df,
            use_container_width=True,
            hide_index=True
        )

        st.divider()

        st.subheader("修改或刪除貨物")

        options = {
            (
                f"{item.get('cargo_code')}"
                f"（{item.get('start_label')}）"
            ): item
            for item in cargos
        }

        selected_text = st.selectbox(
            "選擇貨物",
            list(options.keys())
        )

        cargo = options[selected_text]

        with st.form("edit_cargo_form"):

            new_code = st.text_input(
                "貨號",
                value=cargo.get("cargo_code", "")
            )

            new_label = st.selectbox(
                "起始儲位",
                LABEL_CODES,
                index=(
                    LABEL_CODES.index(
                        cargo["start_label"]
                    )
                    if cargo.get("start_label") in LABEL_CODES
                    else 0
                )
            )

            new_count = st.number_input(
                "板數",
                min_value=1,
                max_value=100,
                value=max(
                    1,
                    int(
                        cargo.get(
                            "cell_count",
                            1
                        )
                    )
                ),
                step=1
            )

            save = st.form_submit_button(
                "儲存修改",
                type="primary"
            )

        if save:

            try:

                update_cargo(
                    cargo,
                    new_code,
                    new_label,
                    int(new_count)
                )

                st.success(
                    "貨物資料已更新。"
                )

                st.rerun()

            except Exception as exc:

                st.error(
                    f"修改失敗：{exc}"
                )

        st.divider()

        with st.expander("刪除這筆貨物"):

            st.warning(
                "刪除後，這筆貨物占用的地圖格子會恢復原狀。"
            )

            confirm = st.checkbox(
                f"確認刪除 {cargo.get('cargo_code')}",
                key=f"delete_{cargo['id']}"
            )

            if st.button(
                "確認刪除貨物",
                disabled=not confirm
            ):

                try:

                    delete_cargo(cargo)

                    st.success(
                        "貨物已刪除，地圖位置已釋放。"
                    )

                    st.rerun()

                except Exception as exc:

                    st.error(
                        f"刪除失敗：{exc}"
                    )


# ============================================================
# 16. 頁尾
# ============================================================

st.divider()

st.caption(
    f"目前地圖：{MAP_FILE}｜"
    f"{MAX_ROW} 列 × {MAX_COL} 欄"
)

st.caption(
    "資料儲存於 Supabase。"
)
