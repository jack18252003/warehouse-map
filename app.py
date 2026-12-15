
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
    # --------------------------------------------------------

    label_cols = set()

    for coordinate in LABEL_POSITIONS.values():

        col_letter, row_number = coordinate_from_string(
            coordinate
        )

        col_number = column_index_from_string(
            col_letter
        )

        label_cols.add(col_number)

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

            # 儲位名稱右側的窄格，
            # 至少調整成一般存放格的標準寬度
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
