"""
db_manager.py
Gestor de base de datos local en Excel (.xlsx) para el Sistema de Gestión Comercial.
Maneja lectura, escritura, fórmulas dinámicas, estilos profesionales, inventario,
compras, ventas, gastos, promociones y copias de seguridad.
"""

import os
import shutil
from datetime import datetime, date
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import BarChart, Reference

DEFAULT_DB_PATH = "base_datos_negocio.xlsx"
BACKUP_DIR = "backups"

# Paleta sobria azul pizarra / azul cielo
COLOR_HEADER_BG = "1E3A5F"
COLOR_HEADER_TXT = "FFFFFF"
COLOR_SUBHEADER_BG = "E0F2FE"
COLOR_ZEBRA = "F8FAFC"
COLOR_BORDER = "CBD5E1"
COLOR_TOTAL_BG = "DBEAFE"
COLOR_ALERT_BG = "FEE2E2"
COLOR_ALERT_TXT = "991B1B"
COLOR_WARN_BG = "FEF3C7"
COLOR_WARN_TXT = "92400E"
COLOR_OK_BG = "DCFCE7"
COLOR_OK_TXT = "166534"

HEADERS = {
    "Inventario": [
        "ID_Producto", "Nombre", "Categoria", "Costo_Unitario", "Precio_Venta",
        "Stock_Actual", "Stock_Minimo", "Margen_Unitario", "Margen_Pct",
        "Valor_Inventario", "Estado_Stock", "Activo"
    ],
    "Compras": [
        "ID_Compra", "Fecha", "Proveedor", "ID_Producto", "Producto",
        "Cantidad", "Costo_Unitario", "Total_Compra", "Metodo_Pago", "Notas"
    ],
    "Ventas": [
        "No_Factura", "Fecha", "Cliente", "Documento_Cliente", "Subtotal",
        "Descuento", "Impuesto", "Total_Venta", "Costo_Total_CMV",
        "Ganancia_Bruta", "Metodo_Pago", "Promocion_Aplicada", "Estado"
    ],
    "Detalle_Ventas": [
        "No_Factura", "Fecha", "ID_Producto", "Producto", "Cantidad",
        "Precio_Unitario", "Costo_Unitario", "Descuento_Item",
        "Subtotal_Item", "Ganancia_Item"
    ],
    "Gastos": [
        "ID_Gasto", "Fecha", "Categoria", "Descripcion", "Monto",
        "Metodo_Pago", "Comprobante"
    ],
    "Promociones": [
        "ID_Promo", "Codigo", "Nombre", "Tipo", "Valor",
        "Cantidad_Minima", "Aplica_A", "Fecha_Inicio", "Fecha_Fin", "Activa"
    ],
    "Configuracion": [
        "Parametro", "Valor"
    ]
}

DEFAULT_CONFIG = [
    ("nombre_negocio", "Mi Negocio Local"),
    ("nit_rut", "900.123.456-7"),
    ("direccion", "Calle Principal # 10-25, Local 1"),
    ("telefono", "300 123 4567"),
    ("correo", "ventas@minegocio.com"),
    ("moneda", "$"),
    ("iva_porcentaje", "0"),
    ("prefijo_factura", "FAC"),
    ("mensaje_factura", "¡Gracias por su compra! Cambios dentro de los 8 días presentando esta factura.")
]


def _thin_border():
    side = Side(border_style="thin", color=COLOR_BORDER)
    return Border(left=side, right=side, top=side, bottom=side)


def _style_table_sheet(ws, headers, currency_cols=None, pct_cols=None, int_cols=None, widths=None):
    currency_cols = currency_cols or []
    pct_cols = pct_cols or []
    int_cols = int_cols or []
    border = _thin_border()

    header_fill = PatternFill(start_color=COLOR_HEADER_BG, end_color=COLOR_HEADER_BG, fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color=COLOR_HEADER_TXT)
    zebra_fill = PatternFill(start_color=COLOR_ZEBRA, end_color=COLOR_ZEBRA, fill_type="solid")
    normal_font = Font(name="Calibri", size=10, color="0F172A")

    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 24

    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=text)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    max_row = ws.max_row
    for r in range(2, max_row + 1):
        ws.row_dimensions[r].height = 20
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = normal_font
            cell.border = border
            if r % 2 == 1:
                cell.fill = zebra_fill
            if c in currency_cols:
                cell.number_format = '#,##0'
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c in pct_cols:
                cell.number_format = '0.0%'
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c in int_cols:
                cell.number_format = '#,##0'
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    if max_row >= 1:
        last_col = get_column_letter(len(headers))
        ws.auto_filter.ref = f"A1:{last_col}{max(max_row, 2)}"

    if widths:
        for col_idx, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(col_idx)].width = w
    else:
        for col_idx in range(1, len(headers) + 1):
            col_letter = get_column_letter(col_idx)
            max_len = max(len(str(headers[col_idx - 1])), 12)
            for r in range(2, min(max_row + 1, 200)):
                val = ws.cell(row=r, column=col_idx).value
                if val is not None and not str(val).startswith("="):
                    max_len = max(max_len, len(str(val)))
            ws.column_dimensions[col_letter].width = min(max_len + 4, 38)


def _build_resumen_sheet(wb):
    if "Resumen_Financiero" in wb.sheetnames:
        del wb["Resumen_Financiero"]
    ws = wb.create_sheet(title="Resumen_Financiero", index=0)
    ws.views.sheetView[0].showGridLines = True

    border = _thin_border()
    title_fill = PatternFill(start_color=COLOR_HEADER_BG, end_color=COLOR_HEADER_BG, fill_type="solid")
    sub_fill = PatternFill(start_color=COLOR_SUBHEADER_BG, end_color=COLOR_SUBHEADER_BG, fill_type="solid")
    total_fill = PatternFill(start_color=COLOR_TOTAL_BG, end_color=COLOR_TOTAL_BG, fill_type="solid")

    ws.merge_cells("B2:D2")
    ws["B2"] = "PANEL DE CONTROL FINANCIERO DEL NEGOCIO"
    ws["B2"].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ws["B2"].fill = title_fill
    ws["B2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 30

    ws.merge_cells("B3:D3")
    ws["B3"] = "Indicadores calculados automáticamente con fórmulas de Excel (solo ventas Pagadas)"
    ws["B3"].font = Font(name="Calibri", size=10, italic=True, color="334155")
    ws["B3"].fill = sub_fill
    ws["B3"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[3].height = 20

    # Encabezados tabla resumen
    headers = ["Indicador", "Valor", "Observación"]
    for idx, h in enumerate(headers, start=2):
        c = ws.cell(row=5, column=idx, value=h)
        c.fill = title_fill
        c.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
    ws.row_dimensions[5].height = 24

    rows = [
        ("Ingresos Brutos (Subtotal Ventas)", '=SUMIF(Ventas!M2:M10000,"Pagada",Ventas!E2:E10000)', "Ventas antes de descuentos", '#,##0', False),
        ("Descuentos y Promociones Otorgados", '=SUMIF(Ventas!M2:M10000,"Pagada",Ventas!F2:F10000)', "Ahorro entregado a clientes", '#,##0', False),
        ("Ingresos Netos (Ventas Cobradas)", '=SUMIF(Ventas!M2:M10000,"Pagada",Ventas!H2:H10000)', "Total facturado y cobrado", '#,##0', True),
        ("Costo de Mercancía Vendida (CMV)", '=SUMIF(Ventas!M2:M10000,"Pagada",Ventas!I2:I10000)', "Costo real de productos vendidos", '#,##0', False),
        ("Ganancia Bruta", '=C8-C9', "Ingresos Netos menos CMV", '#,##0', True),
        ("Gastos Operativos Totales", '=SUM(Gastos!E2:E10000)', "Arriendo, servicios, nómina, etc.", '#,##0', False),
        ("Ganancia Neta (Utilidad Real)", '=C10-C11', "Lo que realmente gana el negocio", '#,##0', True),
        ("Margen de Utilidad Neta (%)", '=IF(C8>0,C12/C8,0)', "Rentabilidad neta sobre ventas", '0.0%', False),
        ("Total Compras de Mercancía", '=SUM(Compras!H2:H10000)', "Inversión total en proveedores", '#,##0', False),
        ("Flujo de Caja Neto", '=C8-C14-C11', "Entradas menos compras y gastos", '#,##0', True),
        ("Valor Actual del Inventario (Costo)", '=SUM(Inventario!J2:J10000)', "Capital invertido en bodega", '#,##0', False),
        ("Productos con Stock Bajo / Agotado", '=COUNTIF(Inventario!K2:K10000,"Bajo Stock")+COUNTIF(Inventario!K2:K10000,"Agotado")', "Revisar hoja Inventario", '#,##0', False),
    ]

    for i, (label, formula, note, num_fmt, is_highlight) in enumerate(rows, start=6):
        ws.row_dimensions[i].height = 22
        c_lbl = ws.cell(row=i, column=2, value=label)
        c_val = ws.cell(row=i, column=3, value=formula)
        c_not = ws.cell(row=i, column=4, value=note)

        for c in (c_lbl, c_val, c_not):
            c.border = border
            c.font = Font(name="Calibri", size=10, bold=is_highlight, color="0F172A")
            if is_highlight:
                c.fill = total_fill

        c_lbl.alignment = Alignment(horizontal="left", vertical="center")
        c_val.alignment = Alignment(horizontal="right", vertical="center")
        c_val.number_format = num_fmt
        c_not.alignment = Alignment(horizontal="left", vertical="center")
        c_not.font = Font(name="Calibri", size=9, italic=True, color="475569")

    # Tabla auxiliar compacta para gráfico
    ws["F5"] = "Concepto"
    ws["G5"] = "Monto"
    for col in (6, 7):
        c = ws.cell(row=5, column=col)
        c.fill = title_fill
        c.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    chart_rows = [
        ("Ingresos Netos", "=C8"),
        ("Costo Vendido", "=C9"),
        ("Gastos Operativos", "=C11"),
        ("Ganancia Neta", "=C12"),
    ]
    for idx, (lbl, ref) in enumerate(chart_rows, start=6):
        c1 = ws.cell(row=idx, column=6, value=lbl)
        c2 = ws.cell(row=idx, column=7, value=ref)
        c1.border = border
        c2.border = border
        c1.font = Font(name="Calibri", size=10)
        c2.font = Font(name="Calibri", size=10, bold=True)
        c2.number_format = '#,##0'

    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = "Resumen Financiero del Negocio"
    chart.y_axis.title = "Monto"
    chart.legend = None
    data = Reference(ws, min_col=7, min_row=5, max_row=9)
    cats = Reference(ws, min_col=6, min_row=6, max_row=9)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.width = 14
    chart.height = 9
    ws.add_chart(chart, "F11")

    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 36
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 36
    ws.column_dimensions["E"].width = 3
    ws.column_dimensions["F"].width = 20
    ws.column_dimensions["G"].width = 18


def _apply_inventory_formulas_and_rules(ws):
    max_row = ws.max_row
    for r in range(2, max_row + 1):
        ws.cell(row=r, column=8, value=f"=E{r}-D{r}")
        ws.cell(row=r, column=9, value=f"=IF(E{r}>0,(E{r}-D{r})/E{r},0)")
        ws.cell(row=r, column=10, value=f"=D{r}*F{r}")
        ws.cell(row=r, column=11, value=f'=IF(F{r}<=0,"Agotado",IF(F{r}<=G{r},"Bajo Stock","Disponible"))')

    _style_table_sheet(
        ws,
        HEADERS["Inventario"],
        currency_cols=[4, 5, 8, 10],
        pct_cols=[9],
        int_cols=[6, 7],
        widths=[14, 28, 16, 15, 15, 13, 13, 16, 13, 17, 15, 10]
    )

    if max_row >= 2:
        rng = f"K2:K{max(max_row, 500)}"
        ws.conditional_formatting.add(
            rng,
            CellIsRule(operator="equal", formula=['"Agotado"'],
                       fill=PatternFill(start_color=COLOR_ALERT_BG, end_color=COLOR_ALERT_BG, fill_type="solid"),
                       font=Font(color=COLOR_ALERT_TXT, bold=True))
        )
        ws.conditional_formatting.add(
            rng,
            CellIsRule(operator="equal", formula=['"Bajo Stock"'],
                       fill=PatternFill(start_color=COLOR_WARN_BG, end_color=COLOR_WARN_BG, fill_type="solid"),
                       font=Font(color=COLOR_WARN_TXT, bold=True))
        )
        ws.conditional_formatting.add(
            rng,
            CellIsRule(operator="equal", formula=['"Disponible"'],
                       fill=PatternFill(start_color=COLOR_OK_BG, end_color=COLOR_OK_BG, fill_type="solid"),
                       font=Font(color=COLOR_OK_TXT, bold=True))
        )
        dv = DataValidation(type="list", formula1='"Sí,No"', allow_blank=False)
        ws.add_data_validation(dv)
        dv.add(f"L2:L{max(max_row, 500)}")


def _apply_compras_formulas(ws):
    for r in range(2, ws.max_row + 1):
        ws.cell(row=r, column=8, value=f"=F{r}*G{r}")
    _style_table_sheet(
        ws, HEADERS["Compras"],
        currency_cols=[7, 8], int_cols=[6],
        widths=[13, 13, 22, 13, 26, 11, 15, 16, 16, 26]
    )


def _apply_ventas_formulas(ws):
    for r in range(2, ws.max_row + 1):
        ws.cell(row=r, column=8, value=f"=E{r}-F{r}+G{r}")
        ws.cell(row=r, column=10, value=f"=H{r}-G{r}-I{r}")
    _style_table_sheet(
        ws, HEADERS["Ventas"],
        currency_cols=[5, 6, 7, 8, 9, 10],
        widths=[14, 18, 22, 16, 14, 14, 13, 15, 16, 16, 16, 22, 12]
    )
    dv = DataValidation(type="list", formula1='"Pagada,Anulada"', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add(f"M2:M{max(ws.max_row, 500)}")


def _apply_detalle_formulas(ws):
    for r in range(2, ws.max_row + 1):
        ws.cell(row=r, column=9, value=f"=(E{r}*F{r})-H{r}")
        ws.cell(row=r, column=10, value=f"=I{r}-(E{r}*G{r})")
    _style_table_sheet(
        ws, HEADERS["Detalle_Ventas"],
        currency_cols=[6, 7, 8, 9, 10], int_cols=[5],
        widths=[14, 18, 13, 26, 10, 15, 15, 15, 15, 15]
    )


def _apply_gastos_styles(ws):
    _style_table_sheet(
        ws, HEADERS["Gastos"],
        currency_cols=[5],
        widths=[13, 13, 18, 32, 15, 16, 18]
    )


def _apply_promos_styles(ws):
    _style_table_sheet(
        ws, HEADERS["Promociones"],
        int_cols=[6],
        widths=[12, 16, 26, 22, 12, 16, 22, 14, 14, 10]
    )
    dv = DataValidation(type="list", formula1='"Sí,No"', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add(f"J2:J{max(ws.max_row, 200)}")


def _apply_config_styles(ws):
    _style_table_sheet(ws, HEADERS["Configuracion"], widths=[24, 52])


def create_workbook(db_path=DEFAULT_DB_PATH, with_sample_data=True):
    wb = openpyxl.Workbook()
    # Remover hoja por defecto
    default_ws = wb.active
    wb.remove(default_ws)

    for sheet_name, cols in HEADERS.items():
        ws = wb.create_sheet(title=sheet_name)
        ws.append(cols)

    # Configuración inicial
    ws_cfg = wb["Configuracion"]
    for k, v in DEFAULT_CONFIG:
        ws_cfg.append([k, v])

    if with_sample_data:
        today_str = date.today().isoformat()
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M")

        # Productos de ejemplo
        sample_products = [
            ["PRD-001", "Camiseta Básica Algodón", "Ropa", 22000, 45000, 25, 8, None, None, None, None, "Sí"],
            ["PRD-002", "Gorra Deportiva Clásica", "Accesorios", 15000, 35000, 18, 6, None, None, None, None, "Sí"],
            ["PRD-003", "Termo Acero Inoxidable 750ml", "Hogar", 28000, 58000, 12, 5, None, None, None, None, "Sí"],
            ["PRD-004", "Audífonos Bluetooth Mini", "Tecnología", 42000, 89000, 5, 5, None, None, None, None, "Sí"],
            ["PRD-005", "Morral Urbano Impermeable", "Accesorios", 55000, 115000, 9, 4, None, None, None, None, "Sí"],
            ["PRD-006", "Cargador Carga Rápida 25W", "Tecnología", 18000, 39000, 3, 6, None, None, None, None, "Sí"],
        ]
        for p in sample_products:
            wb["Inventario"].append(p)

        # Compras de ejemplo
        sample_purchases = [
            ["CMP-0001", today_str, "Distribuidora Textil Norte", "PRD-001", "Camiseta Básica Algodón", 30, 22000, None, "Transferencia", "Lote inicial"],
            ["CMP-0002", today_str, "Importaciones Tech SAS", "PRD-004", "Audífonos Bluetooth Mini", 8, 42000, None, "Transferencia", "Pedido mensual"],
            ["CMP-0003", today_str, "Accesorios Express", "PRD-002", "Gorra Deportiva Clásica", 20, 15000, None, "Efectivo", "Reposición"],
        ]
        for c in sample_purchases:
            wb["Compras"].append(c)

        # Ventas de ejemplo
        sample_sales = [
            ["FAC-0001", now_str, "Carlos Mendoza", "1045678901", 135000, 13500, 0, None, 66000, None, "Nequi", "BIENVENIDO10 (10%)", "Pagada"],
            ["FAC-0002", now_str, "Laura Gómez", "1042334455", 147000, 0, 0, None, 70000, None, "Efectivo", "Ninguna", "Pagada"],
        ]
        for s in sample_sales:
            wb["Ventas"].append(s)

        # Detalle ventas de ejemplo
        sample_details = [
            ["FAC-0001", now_str, "PRD-001", "Camiseta Básica Algodón", 3, 45000, 22000, 13500, None, None],
            ["FAC-0002", now_str, "PRD-003", "Termo Acero Inoxidable 750ml", 1, 58000, 28000, 0, None, None],
            ["FAC-0002", now_str, "PRD-004", "Audífonos Bluetooth Mini", 1, 89000, 42000, 0, None, None],
        ]
        for d in sample_details:
            wb["Detalle_Ventas"].append(d)

        # Gastos de ejemplo
        sample_expenses = [
            ["GST-0001", today_str, "Servicios", "Internet y energía del local", 120000, "Transferencia", "REC-4501"],
            ["GST-0002", today_str, "Publicidad", "Pauta en redes sociales", 50000, "Nequi", "AD-2026"],
        ]
        for e in sample_expenses:
            wb["Gastos"].append(e)

        # Promociones de ejemplo
        sample_promos = [
            ["PRM-001", "BIENVENIDO10", "10% Bienvenida", "Porcentaje", 10, 1, "Toda la tienda", "2026-01-01", "2027-12-31", "Sí"],
            ["PRM-002", "PROMO2X1", "2x1 en Gorras", "2x1", 0, 2, "Producto:PRD-002", "2026-01-01", "2027-12-31", "Sí"],
            ["PRM-003", "AHORRA15K", "Bono $15.000", "Monto Fijo", 15000, 1, "Toda la tienda", "2026-01-01", "2027-12-31", "Sí"],
        ]
        for pr in sample_promos:
            wb["Promociones"].append(pr)

    _apply_inventory_formulas_and_rules(wb["Inventario"])
    _apply_compras_formulas(wb["Compras"])
    _apply_ventas_formulas(wb["Ventas"])
    _apply_detalle_formulas(wb["Detalle_Ventas"])
    _apply_gastos_styles(wb["Gastos"])
    _apply_promos_styles(wb["Promociones"])
    _apply_config_styles(wb["Configuracion"])
    _build_resumen_sheet(wb)

    wb.save(db_path)
    return db_path


def ensure_db(db_path=DEFAULT_DB_PATH):
    if not os.path.exists(db_path):
        create_workbook(db_path, with_sample_data=True)


def create_backup(db_path=DEFAULT_DB_PATH, backup_dir=BACKUP_DIR):
    ensure_db(db_path)
    os.makedirs(backup_dir, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    dest = os.path.join(backup_dir, f"backup_negocio_{ts}.xlsx")
    shutil.copy2(db_path, dest)
    return dest


def _read_sheet_df(sheet_name, db_path=DEFAULT_DB_PATH):
    ensure_db(db_path)
    wb = openpyxl.load_workbook(db_path, data_only=False)
    ws = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not rows:
        return pd.DataFrame(columns=HEADERS[sheet_name])
    headers = list(rows[0])
    data = rows[1:]
    df = pd.DataFrame(data, columns=headers)
    df = df.dropna(how="all").reset_index(drop=True)
    return df


def get_config(db_path=DEFAULT_DB_PATH):
    df = _read_sheet_df("Configuracion", db_path)
    cfg = dict(DEFAULT_CONFIG)
    for _, row in df.iterrows():
        if pd.notna(row["Parametro"]):
            cfg[str(row["Parametro"]).strip()] = "" if pd.isna(row["Valor"]) else str(row["Valor"]).strip()
    return cfg


def save_config(cfg_dict, db_path=DEFAULT_DB_PATH):
    ensure_db(db_path)
    wb = openpyxl.load_workbook(db_path)
    ws = wb["Configuracion"]
    ws.delete_rows(2, ws.max_row)
    for k, v in cfg_dict.items():
        ws.append([str(k), str(v)])
    _apply_config_styles(ws)
    wb.save(db_path)


def get_inventario(db_path=DEFAULT_DB_PATH):
    df = _read_sheet_df("Inventario", db_path)
    if df.empty:
        return pd.DataFrame(columns=HEADERS["Inventario"])
    for col in ["Costo_Unitario", "Precio_Venta", "Stock_Actual", "Stock_Minimo"]:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
    df["Stock_Actual"] = df["Stock_Actual"].astype(int)
    df["Stock_Minimo"] = df["Stock_Minimo"].astype(int)
    df["Margen_Unitario"] = df["Precio_Venta"] - df["Costo_Unitario"]
    df["Margen_Pct"] = df.apply(lambda r: (r["Margen_Unitario"] / r["Precio_Venta"]) if r["Precio_Venta"] > 0 else 0.0, axis=1)
    df["Valor_Inventario"] = df["Costo_Unitario"] * df["Stock_Actual"]
    df["Estado_Stock"] = df.apply(
        lambda r: "Agotado" if r["Stock_Actual"] <= 0 else ("Bajo Stock" if r["Stock_Actual"] <= r["Stock_Minimo"] else "Disponible"),
        axis=1
    )
    df["Activo"] = df["Activo"].fillna("Sí").astype(str)
    return df


def save_inventario(df, db_path=DEFAULT_DB_PATH):
    ensure_db(db_path)
    wb = openpyxl.load_workbook(db_path)
    ws = wb["Inventario"]
    ws.delete_rows(2, ws.max_row)
    for _, r in df.iterrows():
        ws.append([
            str(r["ID_Producto"]),
            str(r["Nombre"]),
            str(r["Categoria"]),
            float(r["Costo_Unitario"]),
            float(r["Precio_Venta"]),
            int(r["Stock_Actual"]),
            int(r["Stock_Minimo"]),
            None, None, None, None,
            str(r.get("Activo", "Sí"))
        ])
    _apply_inventory_formulas_and_rules(ws)
    _build_resumen_sheet(wb)
    wb.save(db_path)


def get_compras(db_path=DEFAULT_DB_PATH):
    df = _read_sheet_df("Compras", db_path)
    if df.empty:
        return pd.DataFrame(columns=HEADERS["Compras"])
    df["Cantidad"] = pd.to_numeric(df["Cantidad"], errors="coerce").fillna(0).astype(int)
    df["Costo_Unitario"] = pd.to_numeric(df["Costo_Unitario"], errors="coerce").fillna(0.0)
    df["Total_Compra"] = df["Cantidad"] * df["Costo_Unitario"]
    return df


def get_ventas(db_path=DEFAULT_DB_PATH):
    df = _read_sheet_df("Ventas", db_path)
    if df.empty:
        return pd.DataFrame(columns=HEADERS["Ventas"])
    for col in ["Subtotal", "Descuento", "Impuesto", "Costo_Total_CMV"]:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)
    df["Total_Venta"] = df["Subtotal"] - df["Descuento"] + df["Impuesto"]
    df["Ganancia_Bruta"] = df["Total_Venta"] - df["Impuesto"] - df["Costo_Total_CMV"]
    df["Estado"] = df["Estado"].fillna("Pagada").astype(str)
    return df


def get_detalle_ventas(db_path=DEFAULT_DB_PATH):
    df = _read_sheet_df("Detalle_Ventas", db_path)
    if df.empty:
        return pd.DataFrame(columns=HEADERS["Detalle_Ventas"])
    df["Cantidad"] = pd.to_numeric(df["Cantidad"], errors="coerce").fillna(0).astype(int)
    for col in ["Precio_Unitario", "Costo_Unitario", "Descuento_Item"]:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)
    df["Subtotal_Item"] = (df["Cantidad"] * df["Precio_Unitario"]) - df["Descuento_Item"]
    df["Ganancia_Item"] = df["Subtotal_Item"] - (df["Cantidad"] * df["Costo_Unitario"])
    return df


def get_gastos(db_path=DEFAULT_DB_PATH):
    df = _read_sheet_df("Gastos", db_path)
    if df.empty:
        return pd.DataFrame(columns=HEADERS["Gastos"])
    df["Monto"] = pd.to_numeric(df["Monto"], errors="coerce").fillna(0.0)
    return df


def get_promociones(db_path=DEFAULT_DB_PATH):
    df = _read_sheet_df("Promociones", db_path)
    if df.empty:
        return pd.DataFrame(columns=HEADERS["Promociones"])
    df["Valor"] = pd.to_numeric(df["Valor"], errors="coerce").fillna(0.0)
    df["Cantidad_Minima"] = pd.to_numeric(df["Cantidad_Minima"], errors="coerce").fillna(1).astype(int)
    df["Activa"] = df["Activa"].fillna("Sí").astype(str)
    return df


def _next_id(series, prefix, width=4):
    max_num = 0
    for val in series.dropna():
        s = str(val)
        if s.startswith(prefix + "-"):
            part = s.split("-")[-1]
            if part.isdigit():
                max_num = max(max_num, int(part))
    return f"{prefix}-{max_num + 1:0{width}d}"


def add_or_update_product(product_data, db_path=DEFAULT_DB_PATH):
    inv = get_inventario(db_path)
    prod_id = product_data.get("ID_Producto", "").strip()
    if not prod_id:
        prod_id = _next_id(inv["ID_Producto"], "PRD", width=3)

    if prod_id in inv["ID_Producto"].values:
        idx = inv.index[inv["ID_Producto"] == prod_id][0]
        for k in ["Nombre", "Categoria", "Costo_Unitario", "Precio_Venta", "Stock_Actual", "Stock_Minimo", "Activo"]:
            if k in product_data:
                inv.at[idx, k] = product_data[k]
    else:
        new_row = {
            "ID_Producto": prod_id,
            "Nombre": product_data["Nombre"],
            "Categoria": product_data["Categoria"],
            "Costo_Unitario": float(product_data["Costo_Unitario"]),
            "Precio_Venta": float(product_data["Precio_Venta"]),
            "Stock_Actual": int(product_data["Stock_Actual"]),
            "Stock_Minimo": int(product_data["Stock_Minimo"]),
            "Activo": product_data.get("Activo", "Sí"),
        }
        inv = pd.concat([inv, pd.DataFrame([new_row])], ignore_index=True)

    save_inventario(inv, db_path)
    return prod_id


def register_purchase(fecha, proveedor, id_producto, cantidad, costo_unitario, metodo_pago, notas="", actualizar_costo_promedio=True, db_path=DEFAULT_DB_PATH):
    ensure_db(db_path)
    inv = get_inventario(db_path)
    if id_producto not in inv["ID_Producto"].values:
        raise ValueError(f"Producto {id_producto} no encontrado en inventario.")

    idx = inv.index[inv["ID_Producto"] == id_producto][0]
    nombre_prod = str(inv.at[idx, "Nombre"])
    stock_ant = int(inv.at[idx, "Stock_Actual"])
    costo_ant = float(inv.at[idx, "Costo_Unitario"])
    nuevo_stock = stock_ant + int(cantidad)

    if actualizar_costo_promedio and nuevo_stock > 0:
        nuevo_costo = ((stock_ant * costo_ant) + (int(cantidad) * float(costo_unitario))) / nuevo_stock
        inv.at[idx, "Costo_Unitario"] = round(nuevo_costo, 2)
    else:
        inv.at[idx, "Costo_Unitario"] = float(costo_unitario)
    inv.at[idx, "Stock_Actual"] = nuevo_stock

    compras = get_compras(db_path)
    compra_id = _next_id(compras["ID_Compra"], "CMP", width=4)

    wb = openpyxl.load_workbook(db_path)
    ws_c = wb["Compras"]
    ws_c.append([
        compra_id, str(fecha), str(proveedor), str(id_producto), nombre_prod,
        int(cantidad), float(costo_unitario), None, str(metodo_pago), str(notas)
    ])
    _apply_compras_formulas(ws_c)

    # Actualizar inventario en el mismo guardado
    ws_inv = wb["Inventario"]
    ws_inv.delete_rows(2, ws_inv.max_row)
    for _, r in inv.iterrows():
        ws_inv.append([
            str(r["ID_Producto"]), str(r["Nombre"]), str(r["Categoria"]),
            float(r["Costo_Unitario"]), float(r["Precio_Venta"]),
            int(r["Stock_Actual"]), int(r["Stock_Minimo"]),
            None, None, None, None, str(r["Activo"])
        ])
    _apply_inventory_formulas_and_rules(ws_inv)
    _build_resumen_sheet(wb)
    wb.save(db_path)
    return compra_id


def calculate_promo_discount(cart_items, promo_row, inv_df):
    """
    Calcula el descuento de una promoción sobre los ítems del carrito.
    cart_items: lista de dicts con ID_Producto, Nombre, Categoria, Cantidad, Precio_Unitario, Costo_Unitario
    Retorna (descuento_total, dict_descuento_por_producto)
    """
    if promo_row is None:
        return 0.0, {}

    tipo = str(promo_row["Tipo"])
    valor = float(promo_row["Valor"])
    cant_min = int(promo_row["Cantidad_Minima"])
    aplica_a = str(promo_row["Aplica_A"]).strip()

    hoy = date.today().isoformat()
    f_ini = str(promo_row["Fecha_Inicio"])[:10]
    f_fin = str(promo_row["Fecha_Fin"])[:10]
    if str(promo_row["Activa"]) != "Sí" or not (f_ini <= hoy <= f_fin):
        return 0.0, {}

    eligible = []
    for item in cart_items:
        if aplica_a == "Toda la tienda":
            eligible.append(item)
        elif aplica_a.startswith("Categoria:") and item["Categoria"] == aplica_a.split("Categoria:", 1)[1].strip():
            eligible.append(item)
        elif aplica_a.startswith("Producto:") and item["ID_Producto"] == aplica_a.split("Producto:", 1)[1].strip():
            eligible.append(item)

    if not eligible:
        return 0.0, {}

    item_discounts = {}
    total_disc = 0.0

    if tipo in ("Porcentaje", "Descuento por Volumen"):
        total_qty = sum(i["Cantidad"] for i in eligible)
        if total_qty >= cant_min:
            for i in eligible:
                d = round(i["Cantidad"] * i["Precio_Unitario"] * (valor / 100.0), 2)
                item_discounts[i["ID_Producto"]] = d
                total_disc += d
    elif tipo == "Monto Fijo":
        elig_subtotal = sum(i["Cantidad"] * i["Precio_Unitario"] for i in eligible)
        total_qty = sum(i["Cantidad"] for i in eligible)
        if total_qty >= cant_min and elig_subtotal > 0:
            applied = min(valor, elig_subtotal)
            for i in eligible:
                part = (i["Cantidad"] * i["Precio_Unitario"]) / elig_subtotal
                d = round(applied * part, 2)
                item_discounts[i["ID_Producto"]] = d
                total_disc += d
    elif tipo == "2x1":
        for i in eligible:
            free_units = i["Cantidad"] // 2
            if free_units > 0:
                d = round(free_units * i["Precio_Unitario"], 2)
                item_discounts[i["ID_Producto"]] = d
                total_disc += d

    return round(total_disc, 2), item_discounts


def register_sale(cliente, documento, cart_items, descuento_manual=0.0, promo_row=None, metodo_pago="Efectivo", db_path=DEFAULT_DB_PATH):
    """
    Registra una venta completa, descuenta inventario y retorna los datos de la factura.
    """
    ensure_db(db_path)
    if not cart_items:
        raise ValueError("El carrito de venta está vacío.")

    inv = get_inventario(db_path)
    cfg = get_config(db_path)
    iva_pct = float(cfg.get("iva_porcentaje", "0") or 0)
    prefijo = cfg.get("prefijo_factura", "FAC") or "FAC"

    # Validar stock
    for item in cart_items:
        pid = item["ID_Producto"]
        row = inv[inv["ID_Producto"] == pid]
        if row.empty:
            raise ValueError(f"Producto {pid} no existe.")
        stock_disp = int(row.iloc[0]["Stock_Actual"])
        if item["Cantidad"] > stock_disp:
            raise ValueError(f"Stock insuficiente para {item['Nombre']}. Disponible: {stock_disp}")

    subtotal = sum(i["Cantidad"] * i["Precio_Unitario"] for i in cart_items)
    promo_disc, promo_item_discs = calculate_promo_discount(cart_items, promo_row, inv)
    promo_label = f"{promo_row['Codigo']} ({promo_row['Nombre']})" if (promo_row is not None and promo_disc > 0) else "Ninguna"

    descuento_total = min(subtotal, round(promo_disc + float(descuento_manual), 2))
    base_imponible = max(0.0, subtotal - descuento_total)
    impuesto = round(base_imponible * (iva_pct / 100.0), 2)
    total_venta = round(base_imponible + impuesto, 2)
    costo_total = sum(i["Cantidad"] * i["Costo_Unitario"] for i in cart_items)

    ventas = get_ventas(db_path)
    no_factura = _next_id(ventas["No_Factura"], prefijo, width=4)
    fecha_str = datetime.now().strftime("%Y-%m-%d %H:%M")

    # Distribuir descuento manual proporcionalmente para el detalle
    detalle_records = []
    for item in cart_items:
        pid = item["ID_Producto"]
        line_sub = item["Cantidad"] * item["Precio_Unitario"]
        d_promo = promo_item_discs.get(pid, 0.0)
        d_manual_prop = round(float(descuento_manual) * (line_sub / subtotal), 2) if subtotal > 0 else 0.0
        d_item = min(line_sub, round(d_promo + d_manual_prop, 2))
        detalle_records.append({
            "No_Factura": no_factura,
            "Fecha": fecha_str,
            "ID_Producto": pid,
            "Producto": item["Nombre"],
            "Cantidad": int(item["Cantidad"]),
            "Precio_Unitario": float(item["Precio_Unitario"]),
            "Costo_Unitario": float(item["Costo_Unitario"]),
            "Descuento_Item": d_item,
            "Subtotal_Item": round(line_sub - d_item, 2),
        })
        # Descontar stock
        idx = inv.index[inv["ID_Producto"] == pid][0]
        inv.at[idx, "Stock_Actual"] = int(inv.at[idx, "Stock_Actual"]) - int(item["Cantidad"])

    wb = openpyxl.load_workbook(db_path)
    ws_v = wb["Ventas"]
    ws_v.append([
        no_factura, fecha_str, str(cliente or "Consumidor Final"), str(documento or "N/A"),
        round(subtotal, 2), descuento_total, impuesto, None, round(costo_total, 2),
        None, str(metodo_pago), promo_label, "Pagada"
    ])
    _apply_ventas_formulas(ws_v)

    ws_d = wb["Detalle_Ventas"]
    for d in detalle_records:
        ws_d.append([
            d["No_Factura"], d["Fecha"], d["ID_Producto"], d["Producto"],
            d["Cantidad"], d["Precio_Unitario"], d["Costo_Unitario"],
            d["Descuento_Item"], None, None
        ])
    _apply_detalle_formulas(ws_d)

    ws_inv = wb["Inventario"]
    ws_inv.delete_rows(2, ws_inv.max_row)
    for _, r in inv.iterrows():
        ws_inv.append([
            str(r["ID_Producto"]), str(r["Nombre"]), str(r["Categoria"]),
            float(r["Costo_Unitario"]), float(r["Precio_Venta"]),
            int(r["Stock_Actual"]), int(r["Stock_Minimo"]),
            None, None, None, None, str(r["Activo"])
        ])
    _apply_inventory_formulas_and_rules(ws_inv)
    _build_resumen_sheet(wb)
    wb.save(db_path)

    return {
        "No_Factura": no_factura,
        "Fecha": fecha_str,
        "Cliente": str(cliente or "Consumidor Final"),
        "Documento_Cliente": str(documento or "N/A"),
        "Subtotal": round(subtotal, 2),
        "Descuento": descuento_total,
        "Impuesto": impuesto,
        "Total_Venta": total_venta,
        "Metodo_Pago": metodo_pago,
        "Promocion_Aplicada": promo_label,
        "Items": detalle_records
    }


def cancel_sale(no_factura, db_path=DEFAULT_DB_PATH):
    """Anula una venta y devuelve las unidades al inventario."""
    ensure_db(db_path)
    ventas = get_ventas(db_path)
    if no_factura not in ventas["No_Factura"].values:
        raise ValueError("Factura no encontrada.")
    v_idx = ventas.index[ventas["No_Factura"] == no_factura][0]
    if ventas.at[v_idx, "Estado"] == "Anulada":
        return False

    detalles = get_detalle_ventas(db_path)
    items = detalles[detalles["No_Factura"] == no_factura]
    inv = get_inventario(db_path)

    for _, item in items.iterrows():
        pid = item["ID_Producto"]
        if pid in inv["ID_Producto"].values:
            idx = inv.index[inv["ID_Producto"] == pid][0]
            inv.at[idx, "Stock_Actual"] = int(inv.at[idx, "Stock_Actual"]) + int(item["Cantidad"])

    wb = openpyxl.load_workbook(db_path)
    ws_v = wb["Ventas"]
    for r in range(2, ws_v.max_row + 1):
        if str(ws_v.cell(row=r, column=1).value) == str(no_factura):
            ws_v.cell(row=r, column=13, value="Anulada")
            break

    ws_inv = wb["Inventario"]
    ws_inv.delete_rows(2, ws_inv.max_row)
    for _, r in inv.iterrows():
        ws_inv.append([
            str(r["ID_Producto"]), str(r["Nombre"]), str(r["Categoria"]),
            float(r["Costo_Unitario"]), float(r["Precio_Venta"]),
            int(r["Stock_Actual"]), int(r["Stock_Minimo"]),
            None, None, None, None, str(r["Activo"])
        ])
    _apply_inventory_formulas_and_rules(ws_inv)
    _build_resumen_sheet(wb)
    wb.save(db_path)
    return True


def register_expense(fecha, categoria, descripcion, monto, metodo_pago, comprobante="", db_path=DEFAULT_DB_PATH):
    ensure_db(db_path)
    gastos = get_gastos(db_path)
    gasto_id = _next_id(gastos["ID_Gasto"], "GST", width=4)

    wb = openpyxl.load_workbook(db_path)
    ws = wb["Gastos"]
    ws.append([gasto_id, str(fecha), str(categoria), str(descripcion), float(monto), str(metodo_pago), str(comprobante)])
    _apply_gastos_styles(ws)
    _build_resumen_sheet(wb)
    wb.save(db_path)
    return gasto_id


def save_promotion(codigo, nombre, tipo, valor, cantidad_minima, aplica_a, fecha_inicio, fecha_fin, activa="Sí", db_path=DEFAULT_DB_PATH):
    ensure_db(db_path)
    promos = get_promociones(db_path)
    promo_id = _next_id(promos["ID_Promo"], "PRM", width=3)

    wb = openpyxl.load_workbook(db_path)
    ws = wb["Promociones"]
    ws.append([
        promo_id, str(codigo).upper().strip(), str(nombre), str(tipo),
        float(valor), int(cantidad_minima), str(aplica_a),
        str(fecha_inicio), str(fecha_fin), str(activa)
    ])
    _apply_promos_styles(ws)
    wb.save(db_path)
    return promo_id


def toggle_promotion(id_promo, db_path=DEFAULT_DB_PATH):
    ensure_db(db_path)
    wb = openpyxl.load_workbook(db_path)
    ws = wb["Promociones"]
    for r in range(2, ws.max_row + 1):
        if str(ws.cell(row=r, column=1).value) == str(id_promo):
            curr = str(ws.cell(row=r, column=10).value)
            ws.cell(row=r, column=10, value="No" if curr == "Sí" else "Sí")
            break
    wb.save(db_path)
