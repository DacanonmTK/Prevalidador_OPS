import os
import pandas as pd
from Configuracion_parametros import escribir

def montos_mayores(
                    df:pd.DataFrame,
                    monto_filtro: int, 
                    ruta_salida,
                    comentario:str
                ) -> pd.DataFrame:
    
    
    if 'numero de la cuenta' not in df.columns:
        escribir(f"La columna llamada 'numero de la cuenta' no existe o esta mal nombrada dentro del archivo")

    if 'valor ajuste' not in df.columns:
        escribir(f"La columna llamada 'valor ajuste' no existe o esta mal nombrada dentro del archivo")

    df['valor ajuste'] = pd.to_numeric(df['valor ajuste'], errors="coerce")
    
    result = df.groupby('numero de la cuenta').agg(
        cantidad_registros=('numero de la cuenta','count'),
        suma_valor=('valor ajuste', 'sum')
    ).reset_index()
    
    result['Comentario'] = comentario
    
    filtrado = result[result['suma_valor'] >= monto_filtro]
    
    #verificar si el dataframe filtrado está vacío y eliminar el archivo de salida si existe
    if filtrado.empty:
        escribir(f"✔ No se encontraron montos mayores a {monto_filtro:,}")
    # Eliminar archivo si existe (de validaciones anteriores)
        if os.path.exists(ruta_salida):
            os.remove(ruta_salida)
            escribir(f"   Archivo anterior eliminado: {ruta_salida}")
        return pd.DataFrame()

    filtrado['suma_valor'] = filtrado['suma_valor'].apply(
        lambda x: f'${x:,.2f}'
    )
    
    if filtrado.empty:
        escribir(f"✔ No se encontraron montos mayores a {monto_filtro:,}")
    else:
        print("Vista previa:".upper())
        print(filtrado['suma_valor'])

    filtrado.to_excel(ruta_salida, index=False)
    
    return filtrado     

