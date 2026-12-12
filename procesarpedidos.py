import argparse
import logging
import os
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import pymysql


def normalizar_nombre_columna(texto: str) -> str:
    """Elimina tildes, espacios extra y pasa a minúsculas para comparar nombres de columnas."""
    texto_sin_tildes = "".join(
        c for c in unicodedata.normalize("NFD", str(texto).strip())
        if unicodedata.category(c) != "Mn"
    )
    return texto_sin_tildes.lower().replace(" ", "_")


def agregar_timestamp(ruta_str: str, timestamp: str) -> Path:
    """Agrega _DDMMAAAA_HHMM antes de la extensión de un archivo."""
    ruta = Path(ruta_str)
    return ruta.with_name(f"{ruta.stem}_{timestamp}{ruta.suffix}")


def resolver_columna(df: pd.DataFrame, columna_solicitada: str) -> str:
    """
    Resuelve el nombre real de la columna en el DataFrame, tolerando diferencias
    de mayúsculas/minúsculas o ausencia de tildes (ej. 'Categoria' -> 'Categoría').
    """
    if columna_solicitada in df.columns:
        return columna_solicitada

    objetivo = normalizar_nombre_columna(columna_solicitada)
    mapa = {normalizar_nombre_columna(col): col for col in df.columns}
    if objetivo in mapa:
        return mapa[objetivo]

    columnas_disponibles = ", ".join(df.columns)
    raise ValueError(
        f"La columna '{columna_solicitada}' no existe en el archivo. "
        f"Columnas disponibles: {columnas_disponibles}"
    )


def configurar_logger(ruta_log: Path) -> logging.Logger:
    """Configura el logger para escribir simultáneamente en archivo y consola."""
    ruta_log.parent.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger("LimpiezaPedidos")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()

    formato = logging.Formatter(
        "%(asctime)s | %(levelname)-8s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    file_handler = logging.FileHandler(ruta_log, mode="w", encoding="utf-8")
    file_handler.setFormatter(formato)
    logger.addHandler(file_handler)

    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setFormatter(formato)
    logger.addHandler(console_handler)

    return logger


def limpiar_datos(
    df: pd.DataFrame,
    ordenar_por: str,
    ascendente: bool,
    logger: logging.Logger,
) -> pd.DataFrame:
    """Ejecuta el pipeline de limpieza: nulos, normalización, duplicados y ordenamiento."""
    total_inicial = len(df)
    logger.info(f"Registros iniciales leídos: {total_inicial}")

    # 1. Eliminar filas con valores nulos
    nulos_por_col = df.isna().sum()
    cols_con_nulos = {col: int(cnt) for col, cnt in nulos_por_col.items() if cnt > 0}
    if cols_con_nulos:
        logger.info(f"Valores nulos detectados por columna: {cols_con_nulos}")
    else:
        logger.info("No se detectaron valores nulos en el archivo.")

    df_sin_nulos = df.dropna().copy()
    eliminados_nulos = total_inicial - len(df_sin_nulos)
    logger.info(
        f"Limpieza de nulos completada: {eliminados_nulos} filas eliminadas | "
        f"Restantes: {len(df_sin_nulos)}"
    )

    if df_sin_nulos.empty:
        raise ValueError("El DataFrame quedó vacío después de eliminar los valores nulos.")

    # 2. Normalizar textos para evitar falsos no-duplicados (ej. espacios o MAYÚSCULAS)
    columnas_texto = df_sin_nulos.select_dtypes(include=["object", "string"]).columns
    for col in columnas_texto:
        df_sin_nulos[col] = df_sin_nulos[col].astype(str).str.strip()

    if "Cliente" in df_sin_nulos.columns:
        df_sin_nulos["Cliente"] = df_sin_nulos["Cliente"].str.title()
    if "Email" in df_sin_nulos.columns:
        df_sin_nulos["Email"] = df_sin_nulos["Email"].str.lower()

    # 3. Eliminar duplicados exactos y por clave primaria (ID_Pedido si existe)
    antes_dup = len(df_sin_nulos)
    df_sin_dup = df_sin_nulos.drop_duplicates().copy()
    dup_exactos = antes_dup - len(df_sin_dup)

    dup_id = 0
    if "ID_Pedido" in df_sin_dup.columns:
        antes_id = len(df_sin_dup)
        df_sin_dup = df_sin_dup.drop_duplicates(subset=["ID_Pedido"], keep="first").copy()
        dup_id = antes_id - len(df_sin_dup)

    logger.info(
        f"Limpieza de duplicados completada: {dup_exactos} duplicados exactos y "
        f"{dup_id} duplicados por ID_Pedido eliminados | Restantes: {len(df_sin_dup)}"
    )

    # 4. Ajustar tipos numéricos y fechas
    for col_int in ["ID_Pedido", "Cantidad", "Precio_Unitario", "Edad", "Total"]:
        if col_int in df_sin_dup.columns:
            df_sin_dup[col_int] = pd.to_numeric(df_sin_dup[col_int], errors="coerce").astype("Int64")

    if "Fecha" in df_sin_dup.columns:
        df_sin_dup["Fecha"] = pd.to_datetime(df_sin_dup["Fecha"], errors="coerce")

    # 5. Ordenar por la columna solicitada
    col_orden_real = resolver_columna(df_sin_dup, ordenar_por)
    orden_texto = "ASC" if ascendente else "DESC"
    columnas_orden = [col_orden_real]
    ordenes = [ascendente]
    if "ID_Pedido" in df_sin_dup.columns and col_orden_real != "ID_Pedido":
        columnas_orden.append("ID_Pedido")
        ordenes.append(True)

    df_ordenado = df_sin_dup.sort_values(
        by=columnas_orden,
        ascending=ordenes,
        kind="mergesort",
    ).reset_index(drop=True)

    logger.info(f"Ordenamiento aplicado por columna '{col_orden_real}' ({orden_texto}).")
    return df_ordenado


def exportar_excel_formateado(
    df: pd.DataFrame,
    ruta_salida: Path,
    nombre_hoja: str,
    logger: logging.Logger,
) -> None:
    """Exporta el DataFrame limpio a un archivo Excel (.xlsx) con formato profesional."""
    ruta_salida.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = nombre_hoja
    ws.views.sheetView[0].showGridLines = True

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    alt_fill = PatternFill(start_color="F4F7FA", end_color="F4F7FA", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="1F2937")
    thin_border = Border(
        left=Side(style="thin", color="D1D5DB"),
        right=Side(style="thin", color="D1D5DB"),
        top=Side(style="thin", color="D1D5DB"),
        bottom=Side(style="thin", color="D1D5DB"),
    )

    # Escribir encabezados
    headers = list(df.columns)
    for col_idx, col_name in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border
    ws.row_dimensions[1].height = 24

    # Escribir filas
    cols_moneda = {"Precio_Unitario", "Total"}
    cols_entero = {"ID_Pedido", "Cantidad", "Edad"}

    for row_idx, row in enumerate(df.itertuples(index=False), start=2):
        for col_idx, val in enumerate(row, start=1):
            col_name = headers[col_idx - 1]
            if pd.isna(val):
                cell_val = None
            elif isinstance(val, pd.Timestamp):
                cell_val = val.to_pydatetime()
            else:
                cell_val = val.item() if hasattr(val, "item") else val

            cell = ws.cell(row=row_idx, column=col_idx, value=cell_val)
            cell.font = body_font
            cell.border = thin_border
            if row_idx % 2 == 0:
                cell.fill = alt_fill

            if col_name in cols_moneda:
                cell.number_format = "$#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_name in cols_entero:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_name == "Fecha":
                cell.number_format = "YYYY-MM-DD"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_name == "Estado":
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    # Ajustar ancho de columnas
    for col_idx, col_name in enumerate(headers, start=1):
        max_len = len(str(col_name))
        for row_idx in range(2, len(df) + 2):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is not None:
                text = val.strftime("%Y-%m-%d") if isinstance(val, datetime) else str(val)
                if len(text) > max_len:
                    max_len = len(text)
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 4, 12), 40)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(df) + 1}"
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    wb.save(str(ruta_salida))
    logger.info(f"Excel limpio generado correctamente en: {ruta_salida}")


def formatear_valor_sql(val) -> str:
    """Convierte un valor Python/pandas a literal SQL seguro."""
    if pd.isna(val):
        return "NULL"
    if isinstance(val, (pd.Timestamp, datetime)):
        return f"'{val.strftime('%Y-%m-%d')}'"
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return str(int(val)) if float(val).is_integer() else str(val)
    if hasattr(val, "item"):
        item = val.item()
        if isinstance(item, (int, float)):
            return str(int(item)) if float(item).is_integer() else str(item)
    texto = str(val).replace("'", "''")
    return f"'{texto}'"


def generar_script_sql(
    df: pd.DataFrame,
    ruta_sql: Path,
    nombre_tabla: str,
    logger: logging.Logger,
) -> None:
    """Genera un archivo .sql con CREATE TABLE e INSERT INTO para cada registro limpio."""
    ruta_sql.parent.mkdir(parents=True, exist_ok=True)

    columnas_sql = [normalizar_nombre_columna(col) for col in df.columns]
    definiciones = []
    for col_orig, col_sql in zip(df.columns, columnas_sql):
        if col_sql == "id_pedido":
            definiciones.append(f"    {col_sql} INTEGER PRIMARY KEY")
        elif pd.api.types.is_integer_dtype(df[col_orig]):
            definiciones.append(f"    {col_sql} INTEGER NOT NULL")
        elif pd.api.types.is_float_dtype(df[col_orig]):
            definiciones.append(f"    {col_sql} NUMERIC NOT NULL")
        elif pd.api.types.is_datetime64_any_dtype(df[col_orig]):
            definiciones.append(f"    {col_sql} DATE NOT NULL")
        else:
            definiciones.append(f"    {col_sql} VARCHAR(255) NOT NULL")

    cols_str = ", ".join(columnas_sql)
    with open(ruta_sql, "w", encoding="utf-8") as f:
        f.write(f"-- Script de inserción generado automáticamente el {datetime.now():%Y-%m-%d %H:%M:%S}\n")
        f.write(f"-- Total de registros a insertar: {len(df)}\n\n")
        f.write(f"CREATE TABLE IF NOT EXISTS {nombre_tabla} (\n")
        f.write(",\n".join(definiciones))
        f.write("\n);\n\n")
        f.write("BEGIN TRANSACTION;\n\n")

        for row in df.itertuples(index=False):
            valores_str = ", ".join(formatear_valor_sql(v) for v in row)
            f.write(f"INSERT INTO {nombre_tabla} ({cols_str}) VALUES ({valores_str});\n")

        f.write("\nCOMMIT;\n")

    logger.info(f"Script SQL generado correctamente en: {ruta_sql} ({len(df)} sentencias INSERT)")


def insertar_en_bd(
    df: pd.DataFrame,
    db_config: dict,
    nombre_tabla: str,
    logger: logging.Logger,
) -> int:
    """Inserta o actualiza los registros limpios en MySQL de forma transaccional."""
    columnas_sql = [normalizar_nombre_columna(col) for col in df.columns]

    definiciones = []
    actualizaciones = []
    for col_orig, col_sql in zip(df.columns, columnas_sql):
        if col_sql == "id_pedido":
            definiciones.append(f"`{col_sql}` INT PRIMARY KEY")
        else:
            actualizaciones.append(f"`{col_sql}` = VALUES(`{col_sql}`)")
            if pd.api.types.is_integer_dtype(df[col_orig]):
                definiciones.append(f"`{col_sql}` INT NOT NULL")
            elif pd.api.types.is_float_dtype(df[col_orig]):
                definiciones.append(f"`{col_sql}` DECIMAL(12, 2) NOT NULL")
            elif pd.api.types.is_datetime64_any_dtype(df[col_orig]):
                definiciones.append(f"`{col_sql}` DATE NOT NULL")
            else:
                definiciones.append(f"`{col_sql}` VARCHAR(255) NOT NULL")

    cols_str = ", ".join(f"`{c}`" for c in columnas_sql)
    placeholders = ", ".join(["%s"] * len(columnas_sql))
    update_clause = ", ".join(actualizaciones)

    sql_create = (
        f"CREATE TABLE IF NOT EXISTS `{nombre_tabla}` ("
        f"{', '.join(definiciones)}"
        f") ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;"
    )

    if actualizaciones:
        sql_insert = (
            f"INSERT INTO `{nombre_tabla}` ({cols_str}) VALUES ({placeholders}) "
            f"ON DUPLICATE KEY UPDATE {update_clause};"
        )
    else:
        sql_insert = f"INSERT IGNORE INTO `{nombre_tabla}` ({cols_str}) VALUES ({placeholders});"

    registros = []
    for row in df.itertuples(index=False):
        fila_limpia = []
        for val in row:
            if pd.isna(val):
                fila_limpia.append(None)
            elif isinstance(val, (pd.Timestamp, datetime)):
                fila_limpia.append(val.strftime("%Y-%m-%d"))
            elif hasattr(val, "item"):
                fila_limpia.append(val.item())
            else:
                fila_limpia.append(val)
        registros.append(tuple(fila_limpia))

    conn = None
    try:
        conn = pymysql.connect(
            host=db_config["host"],
            port=db_config["port"],
            user=db_config["user"],
            password=db_config["password"],
            database=db_config["database"],
            charset="utf8mb4",
            autocommit=False,
        )
        with conn.cursor() as cursor:
            cursor.execute(sql_create)
            cursor.executemany(sql_insert, registros)
            conn.commit()
            cursor.execute(f"SELECT COUNT(*) FROM `{nombre_tabla}`;")
            total_en_bd = cursor.fetchone()[0]

        logger.info(
            f"Inserción en MySQL '{db_config['database']}.{nombre_tabla}' exitosa: "
            f"{len(registros)} registros procesados | Total actual en tabla: {total_en_bd}"
        )
        return total_en_bd
    except Exception as exc:
        if conn:
            conn.rollback()
        logger.error(f"Error al insertar en MySQL: {exc}")
        raise
    finally:
        if conn:
            conn.close()


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Limpia un Excel (nulos y duplicados), lo ordena por columna y genera/ejecuta el INSERT en BD."
    )
    parser.add_argument(
        "--input",
        default="datos_sucios.xlsx",
        help="Ruta al archivo Excel de entrada (por defecto: datos_sucios.xlsx)",
    )
    parser.add_argument(
        "--hoja",
        default="Pedidos",
        help="Nombre de la hoja a procesar (por defecto: Pedidos)",
    )
    parser.add_argument(
        "--ordenar-por",
        default="Estado",
        help="Columna por la cual ordenar el resultado (ej. Estado, Categoría, Ciudad)",
    )
    parser.add_argument(
        "--descendente",
        action="store_true",
        help="Ordenar de forma descendente (por defecto es ascendente)",
    )
    parser.add_argument(
        "--output-excel",
        default="datos_limpios.xlsx",
        help="Ruta del archivo Excel limpio de salida",
    )
    parser.add_argument(
        "--output-sql",
        default="insert_pedidos.sql",
        help="Ruta del script SQL de salida",
    )
    parser.add_argument("--db-host", default="localhost", help="Host de MySQL")
    parser.add_argument("--db-port", type=int, default=3306, help="Puerto de MySQL")
    parser.add_argument("--db-user", default="root", help="Usuario de MySQL")
    parser.add_argument("--db-password", default="Admin1234", help="Contraseña de MySQL")
    parser.add_argument("--db-name", default="ExcelToBD", help="Nombre de la base de datos en MySQL")
    parser.add_argument(
        "--tabla",
        default="pedidos",
        help="Nombre de la tabla destino en la base de datos",
    )
    parser.add_argument(
        "--log",
        default="proceso_limpieza.log",
        help="Ruta del archivo de log informativo",
    )
    parser.add_argument(
        "--sin-ejecutar-bd",
        action="store_true",
        help="Si se indica, solo genera el script .sql sin ejecutar el INSERT en MySQL",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    timestamp = datetime.now().strftime("%d%m%Y_%H%M")

    ruta_log = agregar_timestamp(args.log, timestamp)
    ruta_output_excel = agregar_timestamp(args.output_excel, timestamp)
    ruta_output_sql = agregar_timestamp(args.output_sql, timestamp)

    logger = configurar_logger(ruta_log)

    logger.info("=== INICIO DEL PROCESO DE LIMPIEZA Y CARGA ===")
    logger.info(
        f"Parámetros | Entrada: {args.input} | Hoja: {args.hoja} | "
        f"Ordenar por: {args.ordenar_por} ({'DESC' if args.descendente else 'ASC'})"
    )

    try:
        ruta_entrada = Path(args.input)
        if not ruta_entrada.exists():
            raise FileNotFoundError(f"No se encontró el archivo de entrada: {ruta_entrada}")

        df_raw = pd.read_excel(ruta_entrada, sheet_name=args.hoja)
        df_limpio = limpiar_datos(
            df=df_raw,
            ordenar_por=args.ordenar_por,
            ascendente=not args.descendente,
            logger=logger,
        )

        exportar_excel_formateado(
            df=df_limpio,
            ruta_salida=ruta_output_excel,
            nombre_hoja=args.hoja,
            logger=logger,
        )

        generar_script_sql(
            df=df_limpio,
            ruta_sql=ruta_output_sql,
            nombre_tabla=args.tabla,
            logger=logger,
        )

        if not args.sin_ejecutar_bd:
            db_config = {
                "host": args.db_host,
                "port": args.db_port,
                "user": args.db_user,
                "password": args.db_password,
                "database": args.db_name,
            }
            insertar_en_bd(
                df=df_limpio,
                db_config=db_config,
                nombre_tabla=args.tabla,
                logger=logger,
            )
        else:
            logger.info("Inserción directa en BD omitida por parámetro --sin-ejecutar-bd.")

        logger.info("=== PROCESO FINALIZADO CORRECTAMENTE ===")
        return 0

    except Exception as exc:
        logger.exception(f"FALLO CRÍTICO EN EL PROCESO: {exc}")
        logger.error("=== PROCESO FINALIZADO CON ERRORES ===")
        return 1


if __name__ == "__main__":
    sys.exit(main())