import json
import re
from datetime import datetime, timezone
from pathlib import Path

import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from openpyxl import load_workbook
from supabase import create_client


# ============================================================
# 1. APP 基本設定
# ============================================================

st.set_page_config(
    page_title="倉儲儲位地圖管理系統",
    page_icon="📦",
    layout="wide"
)

MAP_CANDIDATES = ["地圖.xlsx", "地圖(1).xlsx"]
CONFIG_KEY = "warehouse_map_config"

COLOR_PALETTE = [
    "#F4A261", "#2A9D8F", "#E76F51", "#457B9D",
    "#9B5DE5", "#F15BB5", "#00A896", "#F4D35E",
    "#6C757D", "#90BE6D"
]


def now_utc():
    return datetime.now(timezone.utc).isoformat()


# ============================================================
# 2. Supabase 連線
# ============================================================

def get_supabase():

    url = st.secrets.get("SUPABASE_URL", "").strip()
    key = st.secrets.get("SUPABASE_KEY", "").strip()

    if not url or not key:
        st.error(
            "尚未設定 Supabase 連線資料。"
            "請到 Streamlit Cloud → Settings → Secrets 設定。"
        )
        st.stop()

    try:
        return create_client(url, key)

    except Exception as exc:
        st.error(f"Supabase 連線失敗：{exc}")
        st.stop()


sb = get_supabase()


def get_rows(table, columns="*"):

    return (
        sb.table(table)
        .select(columns)
        .execute()
        .data or []
    )


# ============================================================
# 3. 系統設定讀取與儲存
# ============================================================

def get_config():

    rows = (
        sb.table("map_config")
        .select("config_key,config_value")
        .eq("config_key", CONFIG_KEY)
        .limit(1)
        .execute()
        .data or []
    )

    if rows:
        value = rows[0].get("config_value") or {}

        if isinstance(value, dict):
            return value

    return {
        "physical_cells": [],
        "map_file": "",
        "map_sheet": "工作表1"
    }


def save_config(config):

    sb.table("map_config").upsert(
        {
            "config_key": CONFIG_KEY,
            "config_value": config,
            "updated_at": now_utc()
        },
        on_conflict="config_key"
    ).execute()


CONFIG = get_config()


# ============================================================
# 4. 讀取原始 Excel 地圖
# ============================================================

def load_excel_map():

    selected_file = None

    for filename in MAP_CANDIDATES:

        if Path(filename).exists():
            selected_file = filename
            break

    if not selected_file:

        st.error(
            "找不到地圖 Excel 檔案。"
            "請將原始地圖檔上傳到 GitHub Repository 根目錄，"
            "檔名使用 地圖.xlsx 或 地圖(1).xlsx。"
        )

        st.stop()

    try:

        workbook = load_workbook(
            selected_file,
            data_only=True
        )

        if "工作表1" in workbook.sheetnames:
            worksheet = workbook["工作表1"]
        else:
            worksheet = workbook.active

        return selected_file, workbook, worksheet

    except Exception as exc:

        st.error(f"讀取 Excel 地圖失敗：{exc}")
        st.stop()


MAP_FILE, WORKBOOK, WS = load_excel_map()


# ============================================================
# 5. Excel 地圖座標計算
# ============================================================

def get_column_width(ws, col):

    from openpyxl.utils import get_column_letter

    letter = get_column_letter(col)

    width = ws.column_dimensions[letter].width

    return float(width if width else 8.43)


def get_row_height(ws, row):

    height = ws.row_dimensions[row].height

    return float(height if height else 20)


def build_map_geometry(ws):

    max_row = ws.max_row
    max_col = ws.max_column

    x_edges = [0.0]

    for col in range(1, max_col + 1):

        width = max(1.0, get_column_width(ws, col))

        x_edges.append(x_edges[-1] + width)

    y_edges = [0.0]

    for row in range(1, max_row + 1):

        height = max(8.0, get_row_height(ws, row) / 1.5)

        y_edges.append(y_edges[-1] + height)

    return (
        max_row,
        max_col,
        x_edges,
        y_edges
    )


MAX_ROW, MAX_COL, X_EDGES, Y_EDGES = build_map_geometry(WS)


def coordinate_position(coordinate):

    from openpyxl.utils.cell import (
        coordinate_from_string,
        column_index_from_string
    )

    col_letter, row = coordinate_from_string(
        str(coordinate).upper().strip()
    )

    col = column_index_from_string(col_letter)

    if row < 1 or row > MAX_ROW:
        raise ValueError("Excel 列座標超出地圖範圍。")

    if col < 1 or col > MAX_COL:
        raise ValueError("Excel 欄座標超出地圖範圍。")

    x0 = X_EDGES[col - 1]
    x1 = X_EDGES[col]

    y0 = Y_EDGES[row - 1]
    y1 = Y_EDGES[row]

    return (
        (x0 + x1) / 2,
        (y0 + y1) / 2,
        x0,
        x1,
        y0,
        y1
    )


# ============================================================
# 6. 自動讀取 Excel 儲位標籤
# ============================================================

def read_excel_labels(ws):

    labels = []

    for row in ws.iter_rows():

        for cell in row:

            value = cell.value

            if (
                isinstance(value, str)
                and re.fullmatch(r"[A-Z]\d{3}", value.strip())
            ):

                labels.append(value.strip())

    return sorted(set(labels))


EXCEL_LABELS = read_excel_labels(WS)


def initialize_labels():

    existing = {
        row.get("label_code")
        for row in get_rows("storage_labels", "label_code")
    }

    missing = [
        label
        for label in EXCEL_LABELS
        if label not in existing
    ]

    for label in missing:

        sb.table("storage_labels").upsert(
            {
                "label_code": label,
                "direction": "pending",
                "start_cell_id": None,
                "route_cells": [],
                "enabled": False
            },
            on_conflict="label_code",
            ignore_duplicates=True
        ).execute()


try:

    initialize_labels()

except Exception as exc:

    st.warning(f"初始化儲位標籤時發生問題：{exc}")


# ============================================================
# 7. 資料庫讀取工具
# ============================================================

def get_all_cargo():

    return get_rows("cargo")


def get_all_occupancy():

    return get_rows("cargo_occupancy")


def get_all_labels():

    return get_rows("storage_labels")


def get_label(label_code):

    rows = (
        sb.table("storage_labels")
        .select("*")
        .eq("label_code", label_code)
        .limit(1)
        .execute()
        .data or []
    )

    return rows[0] if rows else None


def get_occupied_cells(exclude_cargo_id=None):

    rows = get_all_occupancy()

    return {
        row["cell_id"]
        for row in rows
        if row.get("cargo_id") != exclude_cargo_id
    }


# ============================================================
# 8. 操作紀錄
# ============================================================

def write_log(
    cargo_id,
    cargo_code,
    operation_type,
    detail
):

    sb.table("operation_logs").insert(
        {
            "cargo_id": cargo_id,
            "cargo_code": cargo_code,
            "operation_type": operation_type,
            "operation_detail": detail
        }
    ).execute()


# ============================================================
# 9. 新增貨物
# ============================================================

def add_cargo(
    cargo_code,
    label_code,
    cell_count,
    notes
):

    label = get_label(label_code)

    if not label or not label.get("enabled"):

        raise ValueError(
            "此儲位標籤尚未啟用，"
            "請先完成管理設定。"
        )

    route = label.get("route_cells") or []

    if len(route) < int(cell_count):

        raise ValueError(
            f"此標籤目前只設定 {len(route)} 格，"
            f"不足以存放 {cell_count} 格。"
        )

    target_cells = route[:int(cell_count)]

    if len(set(target_cells)) != len(target_cells):

        raise ValueError("標籤路徑中存在重複格子。")

    occupied = get_occupied_cells()

    conflicts = [
        cell
        for cell in target_cells
        if cell in occupied
    ]

    if conflicts:

        raise ValueError(
            "以下實體格已被其他貨物占用："
            + ", ".join(conflicts)
        )

    color = COLOR_PALETTE[
        sum(ord(c) for c in cargo_code)
        % len(COLOR_PALETTE)
    ]

    cargo_data = {

        "cargo_code": cargo_code.strip(),

        "start_label": label_code,

        "cell_count": int(cell_count),

        "notes": notes.strip(),

        "color": color,

        "status": "active"
    }

    inserted = (
        sb.table("cargo")
        .insert(cargo_data)
        .execute()
        .data or []
    )

    if not inserted:

        raise RuntimeError("新增貨物失敗。")

    cargo = inserted[0]

    cargo_id = cargo["id"]

    try:

        occupancy_data = [

            {
                "cargo_id": cargo_id,
                "cell_id": cell_id,
                "sequence_no": index + 1
            }

            for index, cell_id in enumerate(target_cells)

        ]

        sb.table("cargo_occupancy").insert(
            occupancy_data
        ).execute()

    except Exception:

        try:

            sb.table("cargo").delete().eq(
                "id",
                cargo_id
            ).execute()

        except Exception:

            pass

        raise

    write_log(
        cargo_id,
        cargo_code,
        "新增",
        {
            "start_label": label_code,
            "cell_count": int(cell_count),
            "cells": target_cells
        }
    )

    return cargo


# ============================================================
# 10. 修改位置或占用格數
# ============================================================

def replace_occupancy(
    cargo,
    new_label_code,
    new_count
):

    cargo_id = cargo["id"]

    old_rows = (
        sb.table("cargo_occupancy")
        .select("cell_id,sequence_no")
        .eq("cargo_id", cargo_id)
        .order("sequence_no")
        .execute()
        .data or []
    )

    old_cells = [
        row["cell_id"]
        for row in old_rows
    ]

    label = get_label(new_label_code)

    if not label or not label.get("enabled"):

        raise ValueError("目標儲位標籤尚未啟用。")

    route = label.get("route_cells") or []

    if len(route) < int(new_count):

        raise ValueError("目標路徑格數不足。")

    new_cells = route[:int(new_count)]

    if len(set(new_cells)) != len(new_cells):

        raise ValueError("目標路徑包含重複格子。")

    conflicts = (
        set(new_cells)
        & get_occupied_cells(exclude_cargo_id=cargo_id)
    )

    if conflicts:

        raise ValueError(
            "目標格子已被其他貨物占用："
            + ", ".join(sorted(conflicts))
        )

    sb.table("cargo_occupancy").delete().eq(
        "cargo_id",
        cargo_id
    ).execute()

    try:

        sb.table("cargo_occupancy").insert(

            [
                {
                    "cargo_id": cargo_id,
                    "cell_id": cell_id,
                    "sequence_no": index + 1
                }

                for index, cell_id in enumerate(new_cells)
            ]

        ).execute()

    except Exception:

        try:

            if old_cells:

                sb.table("cargo_occupancy").insert(

                    [
                        {
                            "cargo_id": cargo_id,
                            "cell_id": cell_id,
                            "sequence_no": index + 1
                        }

                        for index, cell_id in enumerate(old_cells)
                    ]

                ).execute()

        except Exception:

            st.error(
                "警告：更新失敗且無法自動還原舊占用格，"
                "請立即檢查 Supabase。"
            )

        raise

    sb.table("cargo").update(
        {
            "start_label": new_label_code,
            "cell_count": int(new_count),
            "updated_at": now_utc()
        }
    ).eq("id", cargo_id).execute()

    write_log(
        cargo_id,
        cargo.get("cargo_code"),
        "移動／調整格數",
        {
            "old_label": cargo.get("start_label"),
            "new_label": new_label_code,
            "old_cells": old_cells,
            "new_cells": new_cells
        }
    )


# ============================================================
# 11. 地圖繪製
# ============================================================

def render_map(selected_cargo_id=None):

    physical_cells = CONFIG.get("physical_cells", [])

    cargo_by_id = {
        cargo["id"]: cargo
        for cargo in get_all_cargo()
    }

    occupancy_map = {}

    for item in get_all_occupancy():

        cargo = cargo_by_id.get(item.get("cargo_id"))

        if cargo:

            occupancy_map[item["cell_id"]] = cargo

    fig = go.Figure()

    # Excel 原始格線、空白及欄寬位置
    for row in range(1, MAX_ROW + 1):

        for col in range(1, MAX_COL + 1):

            cell = WS.cell(row, col)

            value = (
                ""
                if cell.value is None
                else str(cell.value)
            )

            x0 = X_EDGES[col - 1]
            x1 = X_EDGES[col]

            y0 = Y_EDGES[row - 1]
            y1 = Y_EDGES[row]

            fill = "#FFFFFF"

            if value == "走道":
                fill = "#E9ECEF"

            try:

                fg = cell.fill.fgColor

                if (
                    cell.fill.fill_type
                    and fg.type == "rgb"
                    and fg.rgb
                ):

                    fill = "#" + fg.rgb[-6:]

            except Exception:

                pass

            line_color = "#D0D0D0"

            try:

                if (
                    cell.border.left.style
                    or cell.border.right.style
                    or cell.border.top.style
                    or cell.border.bottom.style
                ):

                    line_color = "#777777"

            except Exception:

                pass

            fig.add_shape(

                type="rect",

                x0=x0,
                x1=x1,

                y0=y0,
                y1=y1,

                line=dict(
                    color=line_color,
                    width=0.6
                ),

                fillcolor=fill,

                layer="below"
            )

            if value and value != "走道":

                fig.add_annotation(

                    x=(x0 + x1) / 2,

                    y=(y0 + y1) / 2,

                    text=value,

                    showarrow=False,

                    font=dict(
                        size=10,
                        color="#222222"
                    )
                )

    # 合併儲存格走道
    for merged in WS.merged_cells.ranges:

        min_col, min_row, max_col, max_row = merged.bounds

        x0 = X_EDGES[min_col - 1]
        x1 = X_EDGES[max_col]

        y0 = Y_EDGES[min_row - 1]
        y1 = Y_EDGES[max_row]

        fig.add_shape(

            type="rect",

            x0=x0,
            x1=x1,

            y0=y0,
            y1=y1,

            line=dict(
                color="#AAB2BD",
                width=1
            ),

            fillcolor="#E9ECEF",

            layer="below"
        )

        if str(
            WS.cell(min_row, min_col).value or ""
        ) == "走道":

            fig.add_annotation(

                x=(x0 + x1) / 2,

                y=(y0 + y1) / 2,

                text="走道",

                showarrow=False,

                textangle=-90,

                font=dict(
                    size=12,
                    color="#555555"
                )
            )

    # 管理者設定的實際儲位格
    for item in physical_cells:

        cell_id = str(
            item.get("cell_id", "")
        ).strip()

        excel_cell = str(
            item.get("excel_cell", "")
        ).strip().upper()

        if not cell_id or not excel_cell:
            continue

        try:

            _, _, x0, x1, y0, y1 = coordinate_position(
                excel_cell
            )

        except Exception:

            continue

        cargo = occupancy_map.get(cell_id)

        if cargo:

            color = cargo.get("color", "#F4A261")

            if (
                selected_cargo_id
                and cargo.get("id") == selected_cargo_id
            ):

                border = dict(
                    color="#111111",
                    width=3
                )

            else:

                border = dict(
                    color="#333333",
                    width=1.2
                )

            opacity = 0.82

            text = cargo.get("cargo_code", "")

        else:

            color = "#FFFFFF"

            border = dict(
                color="#2D6A4F",
                width=1.2,
                dash="dot"
            )

            opacity = 0.22

            text = cell_id

        fig.add_shape(

            type="rect",

            x0=x0 + 0.3,
            x1=x1 - 0.3,

            y0=y0 + 0.3,
            y1=y1 - 0.3,

            line=border,

            fillcolor=color,

            opacity=opacity,

            layer="above"
        )

        fig.add_annotation(

            x=(x0 + x1) / 2,

            y=(y0 + y1) / 2,

            text=text,

            showarrow=False,

            font=dict(
                size=8,
                color="#111111"
            )
        )

    fig.update_layout(

        height=max(
            650,
            int(Y_EDGES[-1] * 7)
        ),

        margin=dict(
            l=10,
            r=10,
            t=20,
            b=10
        ),

        plot_bgcolor="white",

        paper_bgcolor="white",

        showlegend=False,

        xaxis=dict(
            visible=False,
            range=[0, X_EDGES[-1]],
            fixedrange=True,
            scaleanchor="y"
        ),

        yaxis=dict(
            visible=False,
            range=[Y_EDGES[-1], 0],
            fixedrange=True
        )
    )

    st.plotly_chart(
        fig,
        use_container_width=True,
        config={
            "displayModeBar": True,
            "scrollZoom": True
        }
    )

    st.caption(
        "地圖底圖依原始 Excel 位置繪製。"
        "綠色虛線框代表尚未占用的實體格；"
        "有顏色的格子代表已被貨物占用。"
    )


# ============================================================
# 12. APP 主畫面
# ============================================================

st.title("📦 倉儲儲位地圖管理系統")

st.caption(
    "雲端版｜GitHub + Streamlit Cloud + Supabase"
)

pages = [
    "總覽",
    "儲位地圖",
    "新增貨物",
    "貨物查詢／管理",
    "管理設定",
    "操作紀錄"
]

page = st.sidebar.radio(
    "功能選單",
    pages
)

st.sidebar.divider()

st.sidebar.caption(
    f"目前讀取地圖：{MAP_FILE} / {WS.title}"
)

st.sidebar.caption(
    "正式登記貨物前，請先完成實體格與標籤路徑設定。"
)


try:

    cargos = get_all_cargo()

    occupancies = get_all_occupancy()

    labels = get_all_labels()

except Exception as exc:

    st.error(f"讀取 Supabase 資料失敗：{exc}")
    st.stop()


active_cargos = [
    cargo
    for cargo in cargos
    if cargo.get("status", "active") == "active"
]

physical_cells = CONFIG.get("physical_cells", [])

occupied_count = len(occupancies)

total_cells = len(physical_cells)

free_count = max(
    0,
    total_cells - occupied_count
)

usage_rate = (
    occupied_count / total_cells * 100
    if total_cells
    else 0
)


# ============================================================
# 13. 總覽
# ============================================================

if page == "總覽":

    st.subheader("倉儲使用概況")

    col1, col2, col3, col4 = st.columns(4)

    col1.metric(
        "貨物批數",
        len(active_cargos)
    )

    col2.metric(
        "已占用格數",
        occupied_count
    )

    col3.metric(
        "可用格數",
        free_count if total_cells else "尚未設定"
    )

    col4.metric(
        "儲位使用率",
        f"{usage_rate:.1f}%"
        if total_cells
        else "尚未設定"
    )

    if not physical_cells:

        st.warning(
            "目前尚未建立實體儲位格清單。"
            "請先到「管理設定」建立實體格位置。"
        )

    st.markdown("### 最近新增貨物")

    if cargos:

        df = pd.DataFrame(cargos)

        if "created_at" in df.columns:

            df = df.sort_values(
                "created_at",
                ascending=False
            )

        show_columns = [
            col
            for col in [
                "cargo_code",
                "start_label",
                "cell_count",
                "notes",
                "created_at"
            ]
            if col in df.columns
        ]

        st.dataframe(
            df[show_columns].head(10),
            use_container_width=True,
            hide_index=True
        )

    else:

        st.info("目前尚未登記任何貨物。")


# ============================================================
# 14. 儲位地圖
# ============================================================

elif page == "儲位地圖":

    st.subheader("原始 Excel 儲位地圖")

    selected_id = st.session_state.get(
        "map_selected_cargo"
    )

    render_map(selected_id)

    if cargos:

        options = {

            (
                f"{cargo.get('cargo_code')} "
                f"（{cargo.get('start_label')}，"
                f"{cargo.get('cell_count')}格）"
            ): cargo["id"]

            for cargo in cargos
        }

        selected = st.selectbox(

            "選擇要醒目標示的貨物",

            ["不特別標示"] + list(options.keys())
        )

        if selected == "不特別標示":

            st.session_state["map_selected_cargo"] = None

        else:

            st.session_state["map_selected_cargo"] = options[selected]

            if st.button("更新地圖標示"):

                st.rerun()


# ============================================================
# 15. 新增貨物
# ============================================================

elif page == "新增貨物":

    st.subheader("新增貨物")

    enabled_labels = [

        label
        for label in labels

        if (
            label.get("enabled")
            and isinstance(label.get("route_cells"), list)
            and label.get("route_cells")
        )
    ]

    if not enabled_labels:

        st.warning(
            "目前沒有已啟用的儲位標籤。"
            "請先到「管理設定」完成實體格與標籤路徑設定。"
        )

    else:

        with st.form("new_cargo_form"):

            cargo_code = st.text_input(
                "貨物編號",
                max_chars=100
            ).strip()

            label_codes = sorted(
                [
                    label["label_code"]
                    for label in enabled_labels
                ]
            )

            start_label = st.selectbox(
                "起始儲位標籤",
                label_codes
            )

            route = (
                get_label(start_label) or {}
            ).get("route_cells") or []

            cell_count = st.number_input(

                "占用格數",

                min_value=1,

                max_value=max(1, len(route)),

                value=1,

                step=1
            )

            notes = st.text_area(
                "備註（選填）"
            )

            submitted = st.form_submit_button(
                "確認新增貨物",
                type="primary"
            )

        if submitted:

            if not cargo_code:

                st.error("請輸入貨物編號。")

            elif any(

                cargo.get("cargo_code", "").casefold()
                == cargo_code.casefold()

                for cargo in cargos

            ):

                st.error("此貨物編號已存在。")

            else:

                try:

                    result = add_cargo(

                        cargo_code,

                        start_label,

                        int(cell_count),

                        notes
                    )

                    st.success(
                        f"貨物 {result.get('cargo_code')} 新增成功！"
                    )

                    st.rerun()

                except Exception as exc:

                    st.error(f"新增失敗：{exc}")


# ============================================================
# 16. 貨物查詢與管理
# ============================================================

elif page == "貨物查詢／管理":

    st.subheader("貨物查詢")

    keyword = st.text_input(
        "輸入完整或部分貨物編號"
    )

    if keyword:

        filtered = [

            cargo
            for cargo in cargos

            if keyword.casefold()
            in str(cargo.get("cargo_code", "")).casefold()

        ]

    else:

        filtered = cargos

    if not filtered:

        st.info("沒有找到符合條件的貨物。")

    else:

        display_data = [

            {
                "貨物編號": cargo.get("cargo_code"),
                "起始標籤": cargo.get("start_label"),
                "占用格數": cargo.get("cell_count"),
                "備註": cargo.get("notes"),
                "ID": cargo.get("id")
            }

            for cargo in filtered
        ]

        st.dataframe(
            pd.DataFrame(display_data),
            use_container_width=True,
            hide_index=True
        )

        options = {

            (
                f"{cargo.get('cargo_code')}｜"
                f"{cargo.get('start_label')}｜"
                f"{cargo.get('cell_count')}格"
            ): cargo

            for cargo in filtered
        }

        selected_text = st.selectbox(
            "選擇要管理的貨物",
            list(options.keys())
        )

        cargo = options[selected_text]

        st.markdown("### 修改貨物資料／移動位置")

        with st.form("edit_cargo_form"):

            new_code = st.text_input(
                "貨物編號",
                value=cargo.get("cargo_code", "")
            )

            enabled_labels = [

                label
                for label in labels

                if (
                    label.get("enabled")
                    and label.get("route_cells")
                )
            ]

            label_options = sorted(
                [
                    label["label_code"]
                    for label in enabled_labels
                ]
            )

            if not label_options:

                st.warning(
                    "尚無已啟用的標籤路徑。"
                )

                new_label = cargo.get("start_label", "")

                new_count = int(
                    cargo.get("cell_count", 1)
                )

            else:

                current_label = cargo.get("start_label")

                if current_label not in label_options:

                    current_label = label_options[0]

                new_label = st.selectbox(

                    "起始儲位標籤",

                    label_options,

                    index=label_options.index(current_label)
                )

                max_count = max(

                    1,

                    len(
                        (
                            get_label(new_label) or {}
                        ).get("route_cells") or []
                    )
                )

                new_count = st.number_input(

                    "占用格數",

                    min_value=1,

                    max_value=max_count,

                    value=min(
                        int(cargo.get("cell_count", 1)),
                        max_count
                    ),

                    step=1
                )

            new_notes = st.text_area(

                "備註",

                value=cargo.get("notes") or ""
            )

            save_edit = st.form_submit_button(
                "儲存修改",
                type="primary"
            )

        if save_edit:

            try:

                if not new_code.strip():

                    raise ValueError("貨物編號不可空白。")

                duplicates = [

                    item
                    for item in cargos

                    if (
                        item["id"] != cargo["id"]
                        and item.get("cargo_code", "").casefold()
                        == new_code.strip().casefold()
                    )
                ]

                if duplicates:

                    raise ValueError("另一筆貨物已使用此編號。")

                moved = (

                    new_label != cargo.get("start_label")

                    or int(new_count)
                    != int(cargo.get("cell_count", 1))

                )

                if moved:

                    replace_occupancy(

                        cargo,

                        new_label,

                        int(new_count)
                    )

                sb.table("cargo").update(

                    {
                        "cargo_code": new_code.strip(),
                        "notes": new_notes.strip(),
                        "updated_at": now_utc()
                    }

                ).eq("id", cargo["id"]).execute()

                if (

                    new_code.strip() != cargo.get("cargo_code")

                    or new_notes.strip()
                    != (cargo.get("notes") or "")

                ):

                    write_log(

                        cargo["id"],

                        new_code.strip(),

                        "修改資料",

                        {
                            "old_code": cargo.get("cargo_code"),
                            "new_code": new_code.strip(),
                            "notes": new_notes.strip()
                        }
                    )

                st.success("貨物資料已更新。")

                st.rerun()

            except Exception as exc:

                st.error(f"修改失敗：{exc}")

        st.markdown("### 地圖定位")

        if st.button("在地圖上醒目標示此貨物"):

            st.session_state["map_selected_cargo"] = cargo["id"]

            st.info(
                "請從左側選單開啟「儲位地圖」查看標示。"
            )

        st.divider()

        with st.expander("刪除貨物並釋放占用格子"):

            st.warning(
                "刪除後會永久刪除這筆貨物及其占用格紀錄。"
            )

            confirm = st.checkbox(

                f"我確認刪除貨物 {cargo.get('cargo_code')}",

                key=f"confirm_delete_{cargo['id']}"
            )

            if st.button(
                "刪除貨物",
                disabled=not confirm
            ):

                try:

                    sb.table("cargo").delete().eq(
                        "id",
                        cargo["id"]
                    ).execute()

                    write_log(

                        None,

                        cargo.get("cargo_code"),

                        "刪除",

                        {
                            "deleted_cargo_id": cargo["id"]
                        }
                    )

                    st.success(
                        "貨物已刪除，相關占用紀錄依外鍵設定釋放。"
                    )

                    st.rerun()

                except Exception as exc:

                    st.error(f"刪除失敗：{exc}")


# ============================================================
# 17. 管理設定
# ============================================================

elif page == "管理設定":

    st.subheader("管理設定")

    st.warning(
        "此頁面用來建立實體儲位格及標籤路徑。"
        "請由管理人員操作。"
        "路徑順序就是貨物實際占用的先後順序。"
    )

    # --------------------------------------------------------
    # A. 實體格設定
    # --------------------------------------------------------

    with st.expander(
        "A. 建立／編輯實體儲位格",
        expanded=True
    ):

        st.write(
            "每個實體格需要唯一 ID，並指定它在原始 Excel 地圖上的座標。"
            "Excel 座標只負責顯示位置；實體格 ID 才是資料庫占用識別碼。"
        )

        cell_df = pd.DataFrame(

            CONFIG.get("physical_cells", []),

            columns=[
                "cell_id",
                "excel_cell"
            ]
        )

        edited_cells = st.data_editor(

            cell_df,

            num_rows="dynamic",

            use_container_width=True,

            key="physical_cells_editor",

            column_config={

                "cell_id": st.column_config.TextColumn(
                    "實體格 ID",
                    required=True
                ),

                "excel_cell": st.column_config.TextColumn(
                    "Excel 座標",
                    required=True,
                    help="例如 B4、C4，依實際地圖位置指定。"
                )
            }
        )

        if st.button(
            "儲存實體儲位格清單",
            type="primary"
        ):

            rows = edited_cells.fillna("").to_dict("records")

            cleaned = []

            seen_ids = set()

            seen_coords = set()

            try:

                for row in rows:

                    cell_id = str(
                        row.get("cell_id", "")
                    ).strip()

                    coord = str(
                        row.get("excel_cell", "")
                    ).strip().upper()

                    if not cell_id and not coord:
                        continue

                    if not cell_id or not coord:

                        raise ValueError(
                            "每一列都必須填寫實體格 ID 與 Excel 座標。"
                        )

                    coordinate_position(coord)

                    if cell_id in seen_ids:

                        raise ValueError(
                            f"實體格 ID 重複：{cell_id}"
                        )

                    if coord in seen_coords:

                        raise ValueError(
                            f"Excel 座標重複：{coord}"
                        )

                    seen_ids.add(cell_id)

                    seen_coords.add(coord)

                    cleaned.append(
                        {
                            "cell_id": cell_id,
                            "excel_cell": coord
                        }
                    )

                used_cells = get_occupied_cells()

                unknown_used = used_cells - seen_ids

                if unknown_used:

                    raise ValueError(
                        "以下格子仍有貨物占用，不能移除："
                        + ", ".join(sorted(unknown_used))
                    )

                CONFIG["physical_cells"] = cleaned

                save_config(CONFIG)

                st.success(
                    f"已儲存 {len(cleaned)} 個實體儲位格。"
                )

                st.rerun()

            except Exception as exc:

                st.error(f"儲存失敗：{exc}")

    # --------------------------------------------------------
    # B. 標籤路徑設定
    # --------------------------------------------------------

    with st.expander(
        "B. 設定儲位標籤起點與行進路徑",
        expanded=True
    ):

        st.write(
            "選擇 Excel 上的儲位標籤，"
            "輸入從該標籤起點開始的實體格 ID，"
            "並依貨物實際前進順序排列。"
            "可以跨越走道；走道本身不需要設定實體格 ID。"
        )

        all_labels = sorted(EXCEL_LABELS)

        chosen_label = st.selectbox(
            "選擇儲位標籤",
            all_labels
        )

        current = get_label(chosen_label) or {}

        physical_ids = [

            item.get("cell_id")

            for item in CONFIG.get("physical_cells", [])

            if item.get("cell_id")
        ]

        current_route = current.get("route_cells") or []

        route_text = (
            ", ".join(current_route)
            if isinstance(current_route, list)
            else ""
        )

        direction_text = st.text_input(

            "方向說明",

            value=current.get("direction") or "",

            placeholder="例如：由北向南"
        )

        route_input = st.text_area(

            "路徑實體格 ID（依順序，以逗號分隔）",

            value=route_text,

            placeholder="例如：A-001, A-002, A-003, B-001"
        )

        enable_label = st.checkbox(

            "完成設定並啟用此標籤",

            value=bool(current.get("enabled", False))
        )

        if st.button(
            "儲存此標籤路徑",
            type="primary"
        ):

            try:

                route = [

                    item.strip()

                    for item in route_input.replace(
                        "\n",
                        ","
                    ).split(",")

                    if item.strip()
                ]

                if enable_label and not route:

                    raise ValueError(
                        "啟用標籤前，必須輸入至少一個實體格 ID。"
                    )

                if len(route) != len(set(route)):

                    raise ValueError(
                        "路徑中有重複的實體格 ID。"
                    )

                unknown = [

                    item

                    for item in route

                    if item not in physical_ids
                ]

                if unknown:

                    raise ValueError(
                        "以下 ID 尚未建立於實體儲位格清單："
                        + ", ".join(unknown)
                    )

                payload = {

                    "label_code": chosen_label,

                    "direction": (
                        direction_text.strip()
                        or "自訂路徑"
                    ),

                    "start_cell_id": (
                        route[0]
                        if route
                        else None
                    ),

                    "route_cells": route,

                    "enabled": bool(enable_label),

                    "updated_at": now_utc()
                }

                sb.table("storage_labels").upsert(

                    payload,

                    on_conflict="label_code"

                ).execute()

                st.success(
                    f"標籤 {chosen_label} 路徑已儲存，"
                    f"共 {len(route)} 格。"
                )

                st.rerun()

            except Exception as exc:

                st.error(f"儲存失敗：{exc}")

        st.caption(
            f"目前已建立 {len(physical_ids)} 個實體格。"
        )

        label_status = [

            {
                "標籤": item.get("label_code"),
                "方向": item.get("direction"),
                "起點": item.get("start_cell_id"),
                "路徑格數": len(item.get("route_cells") or []),
                "已啟用": item.get("enabled")
            }

            for item in labels
        ]

        st.dataframe(
            pd.DataFrame(label_status),
            use_container_width=True,
            hide_index=True
        )

    # --------------------------------------------------------
    # C. Excel 地圖資訊
    # --------------------------------------------------------

    with st.expander("C. 地圖檔案資訊"):

        st.write(f"目前讀取檔案：`{MAP_FILE}`")

        st.write(
            f"工作表：`{WS.title}`；"
            f"範圍：{MAX_ROW} 列 × {MAX_COL} 欄。"
        )

        st.info(
            "若 Excel 地圖更新，請將更新後的檔案上傳到 "
            "GitHub Repository 根目錄。"
        )


# ============================================================
# 18. 操作紀錄
# ============================================================

elif page == "操作紀錄":

    st.subheader("操作紀錄")

    try:

        logs = (

            sb.table("operation_logs")

            .select("*")

            .order("created_at", desc=True)

            .limit(300)

            .execute()

            .data or []
        )

        if logs:

            display_logs = []

            for log in logs:

                display_logs.append(

                    {
                        "時間": log.get("created_at"),

                        "貨物編號": log.get("cargo_code"),

                        "操作": log.get("operation_type"),

                        "詳細內容": json.dumps(
                            log.get("operation_detail") or {},
                            ensure_ascii=False
                        )
                    }
                )

            st.dataframe(

                pd.DataFrame(display_logs),

                use_container_width=True,

                hide_index=True
            )

        else:

            st.info("目前沒有操作紀錄。")

    except Exception as exc:

        st.error(f"讀取操作紀錄失敗：{exc}")


# ============================================================
# 19. 頁尾
# ============================================================

st.divider()

st.caption(
    "資料儲存於 Supabase。"
    "請勿將 Supabase Secret Key 放入 GitHub 程式碼或公開分享。"
)
