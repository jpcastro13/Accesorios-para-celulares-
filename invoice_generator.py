"""
invoice_generator.py
Generador de facturas profesionales en PDF (formato Carta/A4 y tirilla POS 80mm)
usando ReportLab.
"""

import os
from io import BytesIO
from reportlab.lib.pagesizes import letter
from reportlab.lib.units import mm
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_RIGHT, TA_LEFT


def _fmt_money(amount, symbol="$"):
    return f"{symbol} {amount:,.0f}".replace(",", ".")


def generate_invoice_pdf(sale_data, config, format_type="carta", output_path=None):
    """
    Genera una factura en PDF y devuelve los bytes (y opcionalmente guarda en disco).
    format_type: 'carta' o 'pos' (tirilla 80mm)
    """
    buffer = BytesIO()
    moneda = config.get("moneda", "$")

    if format_type == "pos":
        # Tirilla térmica 80mm de ancho
        page_w = 80 * mm
        est_height = max(145, 105 + len(sale_data["Items"]) * 12) * mm
        doc = SimpleDocTemplate(
            buffer, pagesize=(page_w, est_height),
            leftMargin=4 * mm, rightMargin=4 * mm, topMargin=5 * mm, bottomMargin=5 * mm
        )
        styles = getSampleStyleSheet()
        c_title = ParagraphStyle("PosTitle", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=10, alignment=TA_CENTER)
        c_sub = ParagraphStyle("PosSub", parent=styles["Normal"], fontName="Helvetica", fontSize=7.5, alignment=TA_CENTER, leading=9.5)
        c_left = ParagraphStyle("PosLeft", parent=styles["Normal"], fontName="Helvetica", fontSize=7.5, alignment=TA_LEFT, leading=9.5)
        c_bold = ParagraphStyle("PosBold", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=8.5, alignment=TA_RIGHT)

        story = [
            Paragraph(config.get("nombre_negocio", "Mi Negocio"), c_title),
            Paragraph(f"NIT: {config.get('nit_rut', '')}<br/>{config.get('direccion', '')}<br/>Tel: {config.get('telefono', '')}", c_sub),
            Spacer(1, 3 * mm),
            Paragraph(f"<b>FACTURA:</b> {sale_data['No_Factura']}<br/><b>Fecha:</b> {sale_data['Fecha']}<br/><b>Cliente:</b> {sale_data['Cliente']} ({sale_data['Documento_Cliente']})<br/><b>Pago:</b> {sale_data['Metodo_Pago']}", c_left),
            Spacer(1, 3 * mm),
        ]

        tbl_data = [["Prod.", "Cant", "Total"]]
        for it in sale_data["Items"]:
            name = it["Producto"][:22]
            tbl_data.append([name, str(it["Cantidad"]), _fmt_money(it["Subtotal_Item"], moneda)])

        tbl = Table(tbl_data, colWidths=[38 * mm, 10 * mm, 24 * mm])
        tbl.setStyle(TableStyle([
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 7.5),
            ("LINEBELOW", (0, 0), (-1, 0), 0.7, colors.black),
            ("LINEBELOW", (0, -1), (-1, -1), 0.7, colors.black),
            ("ALIGN", (1, 0), (1, -1), "CENTER"),
            ("ALIGN", (2, 0), (2, -1), "RIGHT"),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
        ]))
        story.append(tbl)
        story.append(Spacer(1, 3 * mm))

        story.append(Paragraph(f"Subtotal: {_fmt_money(sale_data['Subtotal'], moneda)}", c_bold))
        if sale_data["Descuento"] > 0:
            story.append(Paragraph(f"Descuento: -{_fmt_money(sale_data['Descuento'], moneda)}", c_bold))
        if sale_data["Impuesto"] > 0:
            story.append(Paragraph(f"IVA: {_fmt_money(sale_data['Impuesto'], moneda)}", c_bold))
        story.append(Paragraph(f"TOTAL A PAGAR: {_fmt_money(sale_data['Total_Venta'], moneda)}", c_bold))
        story.append(Spacer(1, 4 * mm))
        story.append(Paragraph(config.get("mensaje_factura", "¡Gracias por su compra!"), c_sub))

        doc.build(story)
    else:
        # Formato Carta profesional
        doc = SimpleDocTemplate(
            buffer, pagesize=letter,
            leftMargin=18 * mm, rightMargin=18 * mm, topMargin=16 * mm, bottomMargin=16 * mm
        )
        styles = getSampleStyleSheet()
        primary = colors.HexColor("#1E3A5F")
        accent = colors.HexColor("#0284C7")
        light_bg = colors.HexColor("#F0F9FF")
        border_col = colors.HexColor("#CBD5E1")

        st_biz = ParagraphStyle("Biz", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=16, textColor=primary, leading=20)
        st_info = ParagraphStyle("Info", parent=styles["Normal"], fontName="Helvetica", fontSize=9, textColor=colors.HexColor("#334155"), leading=13)
        st_fac = ParagraphStyle("Fac", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=13, textColor=accent, alignment=TA_RIGHT, leading=16)
        st_fac_sub = ParagraphStyle("FacSub", parent=styles["Normal"], fontName="Helvetica", fontSize=9, textColor=colors.HexColor("#334155"), alignment=TA_RIGHT, leading=13)
        st_foot = ParagraphStyle("Foot", parent=styles["Normal"], fontName="Helvetica-Oblique", fontSize=9, textColor=colors.HexColor("#475569"), alignment=TA_CENTER)

        header_tbl = Table([
            [
                Paragraph(f"{config.get('nombre_negocio', 'Mi Negocio')}", st_biz),
                Paragraph(f"FACTURA DE VENTA<br/>{sale_data['No_Factura']}", st_fac)
            ],
            [
                Paragraph(
                    f"NIT / RUT: {config.get('nit_rut', '')}<br/>"
                    f"Dirección: {config.get('direccion', '')}<br/>"
                    f"Teléfono: {config.get('telefono', '')} | {config.get('correo', '')}",
                    st_info
                ),
                Paragraph(
                    f"<b>Fecha:</b> {sale_data['Fecha']}<br/>"
                    f"<b>Método de pago:</b> {sale_data['Metodo_Pago']}<br/>"
                    f"<b>Promoción:</b> {sale_data.get('Promocion_Aplicada', 'Ninguna')}",
                    st_fac_sub
                )
            ]
        ], colWidths=[110 * mm, 70 * mm])
        header_tbl.setStyle(TableStyle([
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LINEBELOW", (0, 1), (-1, 1), 1.5, accent),
            ("BOTTOMPADDING", (0, 1), (-1, 1), 8),
        ]))

        client_tbl = Table([
            [
                Paragraph(f"<b>Cliente:</b> {sale_data['Cliente']}", st_info),
                Paragraph(f"<b>NIT / Cédula:</b> {sale_data['Documento_Cliente']}", st_info)
            ]
        ], colWidths=[110 * mm, 70 * mm])
        client_tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), light_bg),
            ("BOX", (0, 0), (-1, -1), 0.5, border_col),
            ("TOPPADDING", (0, 0), (-1, -1), 7),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
            ("LEFTPADDING", (0, 0), (-1, -1), 8),
        ]))

        items_data = [["Código", "Descripción", "Cant.", "Precio Unit.", "Descuento", "Subtotal"]]
        for it in sale_data["Items"]:
            items_data.append([
                it["ID_Producto"],
                it["Producto"],
                str(it["Cantidad"]),
                _fmt_money(it["Precio_Unitario"], moneda),
                _fmt_money(it["Descuento_Item"], moneda),
                _fmt_money(it["Subtotal_Item"], moneda),
            ])

        items_tbl = Table(items_data, colWidths=[22 * mm, 64 * mm, 14 * mm, 26 * mm, 26 * mm, 28 * mm])
        items_tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), primary),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 9),
            ("ALIGN", (2, 0), (2, -1), "CENTER"),
            ("ALIGN", (3, 0), (-1, -1), "RIGHT"),
            ("GRID", (0, 0), (-1, -1), 0.4, border_col),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
            ("TOPPADDING", (0, 0), (-1, -1), 6),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ]))

        totals_data = [
            ["Subtotal:", _fmt_money(sale_data["Subtotal"], moneda)],
            ["Descuentos / Promociones:", f"- {_fmt_money(sale_data['Descuento'], moneda)}"],
        ]
        if sale_data["Impuesto"] > 0:
            totals_data.append([f"Impuesto ({config.get('iva_porcentaje', '0')}%):", _fmt_money(sale_data["Impuesto"], moneda)])
        totals_data.append(["TOTAL A PAGAR:", _fmt_money(sale_data["Total_Venta"], moneda)])

        totals_tbl = Table(totals_data, colWidths=[50 * mm, 32 * mm], hAlign="RIGHT")
        totals_tbl.setStyle(TableStyle([
            ("ALIGN", (0, 0), (-1, -1), "RIGHT"),
            ("FONTSIZE", (0, 0), (-1, -2), 9.5),
            ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
            ("FONTSIZE", (0, -1), (-1, -1), 11),
            ("BACKGROUND", (0, -1), (-1, -1), light_bg),
            ("TEXTCOLOR", (0, -1), (-1, -1), primary),
            ("LINEABOVE", (0, -1), (-1, -1), 1.2, accent),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ]))

        story = [
            header_tbl,
            Spacer(1, 6 * mm),
            client_tbl,
            Spacer(1, 6 * mm),
            items_tbl,
            Spacer(1, 6 * mm),
            totals_tbl,
            Spacer(1, 14 * mm),
            Paragraph(config.get("mensaje_factura", "¡Gracias por su compra!"), st_foot),
        ]
        doc.build(story)

    pdf_bytes = buffer.getvalue()
    buffer.close()

    if output_path:
        os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
        with open(output_path, "wb") as f:
            f.write(pdf_bytes)

    return pdf_bytes
