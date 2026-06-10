from diapositivas.inversion_resumen import render_inversion_resumen


def run_from_df(prs, df, slide_index):
    render_inversion_resumen(
        prs,
        df,
        slide_index=slide_index,
        table_name="Inversion_TablaProvincia",
        chart_name="Inversion_GraficoProvincia",
    )
