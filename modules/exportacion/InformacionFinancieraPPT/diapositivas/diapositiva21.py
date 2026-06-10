from utils.ppt_utils import  render_text
from utils.ppt_utils import  render_table
from utils.contexto import get_fecha
from utils.ppt_utils import millones_str_df

def run_from_df(prs, df, slide_index):
        # FECHA global (establecida en main.py). Si no está, deja cadena vacía.
    fecha = get_fecha("")
    data = {
        "PIM": millones_str_df(df, row=-1, col=2),
        "P": df.iloc[-1, 6], 
        "FECHA": fecha
    }
    render_text(prs, data, slide_index)
    render_table(prs, df, table_name="Educacion_TablaGenerica", slide_index=slide_index,start_col = 2)
