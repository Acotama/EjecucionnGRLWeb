from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from utils.ppt_utils import set_cell_text_keep_runs, set_cell_text_preserve_style


def _find_shape(slide, shape_name, predicate):
    for shape in slide.shapes:
        if getattr(shape, "name", None) == shape_name and predicate(shape):
            return shape
    disponibles = [getattr(shape, "name", "") for shape in slide.shapes]
    raise ValueError(f"No se encontro el shape '{shape_name}'. Disponibles: {disponibles}")


def _write_cell(cell, value):
    ok = set_cell_text_keep_runs(cell, value)
    if not ok:
        set_cell_text_preserve_style(cell, value, clear_extra_runs=False)


def _fmt_int(value):
    try:
        return f"{int(round(float(value))):,}".replace(",", ".")
    except Exception:
        return str(value)


def _fmt_percent(value):
    try:
        return f"{float(value) * 100:.2f}%"
    except Exception:
        return "0.00%"


def _rows_without_total(df):
    group_col = df.columns[0]
    return df[df[group_col].astype(str).str.upper() != "TOTAL"].copy()


def _total_row(df):
    group_col = df.columns[0]
    total = df[df[group_col].astype(str).str.upper() == "TOTAL"]
    if total.empty:
        return None
    return total.iloc[-1]


def _format_row(source):
    return [
        source.iloc[0],
        _fmt_int(source.iloc[1]),
        _fmt_int(source.iloc[2]),
        _fmt_int(source.iloc[3]),
        _fmt_int(source.iloc[4]),
        _fmt_percent(source.iloc[5]),
        _fmt_int(source.iloc[6]),
        _fmt_percent(source.iloc[7]),
    ]


def _clear_table_row(table, row_index, max_cols):
    for col_index in range(max_cols):
        _write_cell(table.cell(row_index, col_index), "")


def _remove_table_row(table, row_index):
    table._tbl.remove(table._tbl.tr_lst[row_index])


def _remove_unused_body_rows(table, first_row, used_rows, total_row):
    unused_rows = max(0, total_row - first_row - used_rows)
    remove_at = first_row + used_rows
    for _ in range(unused_rows):
        _remove_table_row(table, remove_at)


def _format_chart(chart):
    colors = [RGBColor(79, 129, 189), RGBColor(192, 80, 77)]
    number_format = "#,##0"
    for index, series in enumerate(chart.series):
        try:
            series.format.fill.solid()
            series.format.fill.fore_color.rgb = colors[index]
        except Exception:
            pass
        try:
            series.data_labels.show_value = True
            series.data_labels.number_format = number_format
            series.data_labels.number_format_is_linked = False
        except Exception:
            pass


def render_inversion_resumen(prs, df, slide_index, table_name, chart_name):
    slide = prs.slides[slide_index]
    table_shape = _find_shape(slide, table_name, lambda shape: getattr(shape, "has_table", False))
    chart_shape = _find_shape(slide, chart_name, lambda shape: getattr(shape, "has_chart", False))

    table = table_shape.table
    max_cols = min(len(df.columns), len(table.columns))
    data_rows = _rows_without_total(df)
    total = _total_row(df)
    total_table_row = len(table.rows) - 1
    first_data_row = 2
    body_capacity = max(0, total_table_row - first_data_row)
    max_rows = min(len(data_rows), body_capacity)

    for row_index in range(max_rows):
        source = data_rows.iloc[row_index]
        target_row = row_index + 2
        values = _format_row(source)
        for col_index in range(max_cols):
            _write_cell(table.cell(target_row, col_index), values[col_index])

    _remove_unused_body_rows(table, first_data_row, max_rows, total_table_row)
    total_table_row = len(table.rows) - 1

    if total is not None:
        values = _format_row(total)
        for col_index in range(max_cols):
            _write_cell(table.cell(total_table_row, col_index), values[col_index])

    chart_rows = data_rows.sort_values("PIM", ascending=True)
    chart_data = CategoryChartData()
    chart_data.categories = [str(value) for value in chart_rows.iloc[:, 0].tolist()]
    chart_data.add_series("DEVENGADO", [float(value) for value in chart_rows["DEVENGADO"].tolist()])
    chart_data.add_series("PIM", [float(value) for value in chart_rows["PIM"].tolist()])
    chart_shape.chart.replace_data(chart_data)
    _format_chart(chart_shape.chart)
