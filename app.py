
import streamlit as st
import openpyxl
import plotly.graph_objects as go
from openpyxl.utils import get_column_letter
from pathlib import Path

# =====================================
# 1. 網頁設定
# =====================================

st.set_page_config(
    page_title="倉庫儲位地圖",
    page_icon="🗺️",
    layout="wide"
)

st.title("倉庫儲位地圖")
st.caption("第一階段：原始 Excel 地圖呈現")

EXCEL_PATH = Path(__file__).parent / "地圖.xlsx"
SHEET_NAME = "工作表1"


# =====================================
# 2. 讀取 Excel
# =====================================

@st.cache_data
def load_excel(path, modified_time):

    wb = openpyxl.load_workbook(
        path,
        data_only=True
    )

    ws = wb[SHEET_NAME]

    min_row = 1
    min_col = 1
    max_row = ws.max_row
    max_col = ws.max_column

    # 讀取欄寬
    col_widths = []

    for col in range(min_col, max_col + 1):

        letter = get_column_letter(col)

        width = ws.column_dimensions[letter].width

        if width is None:
            width = 8.43

        col_widths.append(width * 7 + 5)

    # 讀取列高
    row_heights = []

    for row in range(min_row, max_row + 1):

        height = ws.row_dimensions[row].height

        if height is None:
            height = 15

        row_heights.append(height * 96 / 72)

    # 建立座標
    x_edges = [0]

    for width in col_widths:
        x_edges.append(x_edges[-1] + width)

    y_edges = [0]

    for height in row_heights:
        y_edges.append(y_edges[-1] + height)

    shapes = []
    annotations = []

    # 記錄合併儲存格
    merged_cells = {}

    for merged_range in ws.merged_cells.ranges:

        min_c, min_r, max_c, max_r = merged_range.bounds

        for row in range(min_r, max_r + 1):
            for col in range(min_c, max_c + 1):
                merged_cells[(row, col)] = (
                    min_r, min_c, max_r, max_c
                )

    processed = set()

    # =================================
    # 3. 繪製 Excel 儲存格
    # =================================

    for row in range(min_row, max_row + 1):

        for col in range(min_col, max_col + 1):

            cell = ws.cell(row, col)

            x0 = x_edges[col - 1]
            x1 = x_edges[col]

            y0 = y_edges[row - 1]
            y1 = y_edges[row]

            # 合併儲存格
            if (row, col) in merged_cells:

                r1, c1, r2, c2 = merged_cells[(row, col)]

                anchor = (r1, c1)

                if anchor in processed:
                    continue

                processed.add(anchor)

                x0 = x_edges[c1 - 1]
                x1 = x_edges[c2]

                y0 = y_edges[r1 - 1]
                y1 = y_edges[r2]

                text = ws.cell(r1, c1).value

                fill = (
                    "#E6E6E6"
                    if str(text).strip() == "走道"
                    else "#FFFFFF"
                )

                shapes.append({
                    "type": "rect",
                    "x0": x0,
                    "x1": x1,
                    "y0": y0,
                    "y1": y1,
                    "line": {
                        "color": "#777777",
                        "width": 1
                    },
                    "fillcolor": fill
                })

                if text is not None:

                    annotations.append({
                        "x": (x0 + x1) / 2,
                        "y": (y0 + y1) / 2,
                        "text": str(text),
                        "showarrow": False,
                        "textangle": -90,
                        "font": {"size": 12}
                    })

                continue

            # 一般儲存格
            value = cell.value

            # 背景顏色
            fill = "#FFFFFF"

            if cell.fill.fill_type == "solid":

                color = cell.fill.fgColor

                if color.type == "rgb" and color.rgb:
                    fill = "#" + color.rgb[-6:]

            # 儲存格框線
            border = cell.border

            shapes.append({
                "type": "rect",
                "x0": x0,
                "x1": x1,
                "y0": y0,
                "y1": y1,
                "line": {
                    "color": "#777777",
                    "width": 0.6
                },
                "fillcolor": fill
            })

            # 儲存格文字
            if value is not None:

                align = cell.alignment.horizontal or "center"

                annotations.append({
                    "x": (x0 + x1) / 2,
                    "y": (y0 + y1) / 2,
                    "text": str(value),
                    "showarrow": False,
                    "font": {
                        "size": 12,
                        "color": "#222222"
                    }
                })

    # =================================
    # 4. 建立互動式地圖
    # =================================

    fig = go.Figure()

    fig.update_layout(

        shapes=shapes,

        annotations=annotations,

        height=max(
            600,
            int(sum(row_heights) + 100)
        ),

        margin=dict(
            l=10,
            r=10,
            t=20,
            b=20
        ),

        plot_bgcolor="white",

        paper_bgcolor="white",

        showlegend=False,

        dragmode="pan",

        xaxis=dict(
            visible=False,
            range=[0, x_edges[-1]],
            fixedrange=False
        ),

        yaxis=dict(
            visible=False,
            range=[y_edges[-1], 0],
            fixedrange=False,
            scaleanchor="x",
            scaleratio=1
        )
    )

    return fig


# =====================================
# 5. 顯示網頁
# =====================================

if not EXCEL_PATH.exists():

    st.error(
        "找不到地圖.xlsx，請確認檔案與 app.py 放在同一個資料夾。"
    )

    st.stop()

try:

    fig = load_excel(
        str(EXCEL_PATH),
        EXCEL_PATH.stat().st_mtime
    )

    st.info(
        "可以使用滑鼠滾輪縮放地圖，"
        "按住滑鼠拖曳即可移動地圖。"
    )

    st.plotly_chart(
        fig,
        use_container_width=True,
        config={
            "scrollZoom": True,
            "displaylogo": False,
            "responsive": True
        }
    )

except Exception as e:

    st.error(f"地圖讀取失敗：{e}")
