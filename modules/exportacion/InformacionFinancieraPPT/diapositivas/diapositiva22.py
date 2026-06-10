from utils.ppt_utils import  render_table

def run_from_df(prs, df, slide_index):
    render_table(prs, df, table_name="Educacion_TablaFF", slide_index=slide_index,start_col = 2)
