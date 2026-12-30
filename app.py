"""
app.py
Aplicación local de gestión comercial para pequeños negocios.
Inventario, Compras, Ventas, Facturación PDF, Gastos, Promociones y Ganancias
con base de datos nativa en Excel (.xlsx).
"""

import os
from datetime import date, datetime, timedelta
import pandas as pd
import streamlit as st

import db_manager as db
import invoice_generator as inv_gen

st.set_page_config(
    page_title="Gestión Comercial Local",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Estilos minimalistas en tonos azul cielo suaves
st.markdown(
    """
    <style>
    .main-header {
        background: linear-gradient(135deg, #0284C7 0%, #1E3A5F 100%);
        padding: 1.1rem 1.5rem;
        border-radius: 12px;
        color: white;
        margin-bottom: 1.2rem;
    }
    .main-header h2 {
        margin: 0;
        font-size: 1.45rem;
        font-weight: 600;
        color: white;
    }
    .main-header p {
        margin: 0.2rem 0 0 0;
        font-size: 0.9rem;
        color: #E0F2FE;
    }
    div[data-testid="stMetric"] {
        background-color: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-left: 4px solid #0284C7;
        padding: 0.85rem 1rem;
        border-radius: 10px;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04);
    }
    .badge-ok {
        background: #DCFCE7; color: #166534; padding: 3px 8px;
        border-radius: 6px; font-weight: 600; font-size: 0.8rem;
    }
    .badge-warn {
        background: #FEF3C7; color: #92400E; padding: 3px 8px;
        border-radius: 6px; font-weight: 600; font-size: 0.8rem;
    }
    .badge-danger {
        background: #FEE2E2; color: #991B1B; padding: 3px 8px;
        border-radius: 6px; font-weight: 600; font-size: 0.8rem;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# Inicializar base de datos si no existe
db.ensure_db()

if "cart" not in st.session_state:
    st.session_state.cart = []
if "last_sale" not in st.session_state:
    st.session_state.last_sale = None

cfg = db.get_config()
MONEDA = cfg.get("moneda", "$")


def fmt_money(val):
    try:
        return f"{MONEDA} {float(val):,.0f}".replace(",", ".")
    except Exception:
        return f"{MONEDA} 0"


def filter_by_date(df, col_fecha, start_d, end_d):
    if df.empty or col_fecha not in df.columns:
        return df
    temp = df.copy()
    parsed = pd.to_datetime(temp[col_fecha].astype(str).str.slice(0, 10), errors="coerce").dt.date
    mask = (parsed >= start_d) & (parsed <= end_d)
    return temp[mask]


# --- BARRA LATERAL ---
with st.sidebar:
    st.markdown(f"### 🏪 {cfg.get('nombre_negocio', 'Mi Negocio')}")
    st.caption(f"Base de datos local: `{db.DEFAULT_DB_PATH}`")
    st.divider()

    menu = st.radio(
        "Módulos del sistema",
        [
            "📊 Panel Financiero (Ganancias)",
            "🛒 Punto de Venta y Facturas",
            "📦 Inventario y Precios",
            "🚚 Compras a Proveedores",
            "🏷️ Descuentos y Promociones",
            "💸 Gastos del Negocio",
            "🧾 Historial de Facturas",
            "⚙️ Configuración y Excel",
        ],
    )

    st.divider()
    inv_side = db.get_inventario()
    low_count = int((inv_side["Estado_Stock"].isin(["Bajo Stock", "Agotado"])).sum()) if not inv_side.empty else 0
    if low_count > 0:
        st.warning(f"⚠️ {low_count} producto(s) con stock bajo o agotado.")
    else:
        st.success("✅ Inventario con niveles óptimos.")


# ==============================================================================
# 1. PANEL FINANCIERO (LO QUE GANO)
# ==============================================================================
if menu == "📊 Panel Financiero (Ganancias)":
    st.markdown(
        f"""
        <div class="main-header">
            <h2>Panel Financiero y Control de Ganancias</h2>
            <p>Resumen en tiempo real de ingresos, costos, gastos, flujo de caja y rentabilidad de {cfg.get('nombre_negocio')}.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    col_f1, col_f2, col_f3 = st.columns([2, 1.5, 1.5])
    periodo = col_f1.selectbox(
        "Periodo a analizar",
        ["Todo el historial", "Hoy", "Últimos 7 días", "Este mes", "Rango personalizado"],
    )
    hoy = date.today()
    if periodo == "Hoy":
        d_ini, d_fin = hoy, hoy
    elif periodo == "Últimos 7 días":
        d_ini, d_fin = hoy - timedelta(days=6), hoy
    elif periodo == "Este mes":
        d_ini, d_fin = hoy.replace(day=1), hoy
    elif periodo == "Rango personalizado":
        d_ini = col_f2.date_input("Desde", value=hoy.replace(day=1))
        d_fin = col_f3.date_input("Hasta", value=hoy)
    else:
        d_ini, d_fin = date(2000, 1, 1), date(2100, 12, 31)

    ventas = db.get_ventas()
    ventas_pag = ventas[ventas["Estado"] == "Pagada"] if not ventas.empty else ventas
    ventas_f = filter_by_date(ventas_pag, "Fecha", d_ini, d_fin)
    compras_f = filter_by_date(db.get_compras(), "Fecha", d_ini, d_fin)
    gastos_f = filter_by_date(db.get_gastos(), "Fecha", d_ini, d_fin)
    detalles_f = filter_by_date(db.get_detalle_ventas(), "Fecha", d_ini, d_fin)
    if not ventas_pag.empty and not detalles_f.empty:
        detalles_f = detalles_f[detalles_f["No_Factura"].isin(ventas_pag["No_Factura"])]
    inv = db.get_inventario()

    ingresos_netos = float(ventas_f["Total_Venta"].sum()) if not ventas_f.empty else 0.0
    descuentos_tot = float(ventas_f["Descuento"].sum()) if not ventas_f.empty else 0.0
    cmv_tot = float(ventas_f["Costo_Total_CMV"].sum()) if not ventas_f.empty else 0.0
    ganancia_bruta = float(ventas_f["Ganancia_Bruta"].sum()) if not ventas_f.empty else 0.0
    gastos_tot = float(gastos_f["Monto"].sum()) if not gastos_f.empty else 0.0
    compras_tot = float(compras_f["Total_Compra"].sum()) if not compras_f.empty else 0.0
    ganancia_neta = ganancia_bruta - gastos_tot
    margen_neto = (ganancia_neta / ingresos_netos * 100) if ingresos_netos > 0 else 0.0
    flujo_caja = ingresos_netos - compras_tot - gastos_tot
    valor_inv = float(inv["Valor_Inventario"].sum()) if not inv.empty else 0.0

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Ingresos Netos (Ventas)", fmt_money(ingresos_netos), f"Descuentos: {fmt_money(descuentos_tot)}")
    k2.metric("Costo Mercancía Vendida", fmt_money(cmv_tot), f"Ganancia Bruta: {fmt_money(ganancia_bruta)}")
    k3.metric("Gastos Operativos", fmt_money(gastos_tot), f"Compras: {fmt_money(compras_tot)}")
    k4.metric("Ganancia Neta (Utilidad)", fmt_money(ganancia_neta), f"Margen neto: {margen_neto:.1f}%")

    k5, k6, k7, k8 = st.columns(4)
    k5.metric("Flujo de Caja del Periodo", fmt_money(flujo_caja))
    k6.metric("Capital en Inventario", fmt_money(valor_inv))
    k7.metric("Facturas Emitidas", int(len(ventas_f)))
    k8.metric("Unidades en Bodega", int(inv["Stock_Actual"].sum()) if not inv.empty else 0)

    st.divider()
    c_left, c_right = st.columns(2)

    with c_left:
        st.subheader("Comparativo Financiero")
        resumen_chart = pd.DataFrame({
            "Concepto": ["Ingresos Netos", "Costo Vendido", "Gastos", "Ganancia Neta"],
            "Monto": [ingresos_netos, cmv_tot, gastos_tot, ganancia_neta],
        }).set_index("Concepto")
        st.bar_chart(resumen_chart, color="#0284C7")

    with c_right:
        st.subheader("Productos Más Vendidos")
        if not detalles_f.empty:
            top_prod = (
                detalles_f.groupby("Producto", as_index=False)[["Cantidad", "Subtotal_Item", "Ganancia_Item"]]
                .sum()
                .sort_values("Subtotal_Item", ascending=False)
                .head(8)
            )
            st.dataframe(
                top_prod.rename(columns={
                    "Cantidad": "Uds.",
                    "Subtotal_Item": "Ventas",
                    "Ganancia_Item": "Ganancia",
                }),
                use_container_width=True,
                hide_index=True,
            )
        else:
            st.info("No hay ventas registradas en este periodo.")

    # Alertas de inventario
    if not inv.empty:
        alertas = inv[inv["Estado_Stock"].isin(["Bajo Stock", "Agotado"])]
        if not alertas.empty:
            st.subheader("⚠️ Alertas de Reposición de Inventario")
            st.dataframe(
                alertas[["ID_Producto", "Nombre", "Categoria", "Stock_Actual", "Stock_Minimo", "Estado_Stock"]],
                use_container_width=True,
                hide_index=True,
            )


# ==============================================================================
# 2. PUNTO DE VENTA Y FACTURACIÓN (LO QUE VENDO)
# ==============================================================================
elif menu == "🛒 Punto de Venta y Facturas":
    st.markdown(
        """
        <div class="main-header">
            <h2>Punto de Venta y Generación de Facturas</h2>
            <p>Agrega productos al carrito, aplica promociones o descuentos y genera tu factura en PDF al instante.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    inv = db.get_inventario()
    disponibles = inv[(inv["Activo"] == "Sí") & (inv["Stock_Actual"] > 0)] if not inv.empty else inv
    promos = db.get_promociones()
    hoy_str = date.today().isoformat()
    promos_activas = promos[
        (promos["Activa"] == "Sí")
        & (promos["Fecha_Inicio"].astype(str).str.slice(0, 10) <= hoy_str)
        & (promos["Fecha_Fin"].astype(str).str.slice(0, 10) >= hoy_str)
    ] if not promos.empty else promos

    col_pos, col_cart = st.columns([1.15, 1.35])

    with col_pos:
        st.subheader("1. Seleccionar Productos")
        if disponibles.empty:
            st.warning("No hay productos con stock disponible. Registra productos o compras primero.")
        else:
            opciones = {
                f"{r['ID_Producto']} - {r['Nombre']} ({fmt_money(r['Precio_Venta'])} | Stock: {r['Stock_Actual']})": r
                for _, r in disponibles.iterrows()
            }
            sel_label = st.selectbox("Producto", list(opciones.keys()))
            prod_sel = opciones[sel_label]

            c_q, c_p = st.columns(2)
            cant = c_q.number_input("Cantidad", min_value=1, max_value=int(prod_sel["Stock_Actual"]), value=1, step=1)
            precio_override = c_p.number_input(
                "Precio unitario de venta",
                min_value=0.0,
                value=float(prod_sel["Precio_Venta"]),
                step=500.0,
            )

            if st.button("➕ Agregar al carrito", type="primary", use_container_width=True):
                # Verificar si ya existe en carrito
                found = False
                for item in st.session_state.cart:
                    if item["ID_Producto"] == prod_sel["ID_Producto"]:
                        nueva_cant = item["Cantidad"] + int(cant)
                        if nueva_cant > int(prod_sel["Stock_Actual"]):
                            st.error(f"No puedes superar el stock disponible ({prod_sel['Stock_Actual']}).")
                        else:
                            item["Cantidad"] = nueva_cant
                            item["Precio_Unitario"] = float(precio_override)
                        found = True
                        break
                if not found:
                    st.session_state.cart.append({
                        "ID_Producto": prod_sel["ID_Producto"],
                        "Nombre": prod_sel["Nombre"],
                        "Categoria": prod_sel["Categoria"],
                        "Cantidad": int(cant),
                        "Precio_Unitario": float(precio_override),
                        "Costo_Unitario": float(prod_sel["Costo_Unitario"]),
                    })
                st.rerun()

        st.divider()
        st.subheader("2. Datos del Cliente y Pago")
        cliente = st.text_input("Nombre del cliente", value="Consumidor Final")
        documento = st.text_input("NIT / Cédula", value="222222222222")
        metodo_pago = st.selectbox("Método de pago", ["Efectivo", "Nequi", "Daviplata", "Transferencia", "Tarjeta Débito/Crédito"])

    with col_cart:
        st.subheader("3. Carrito y Facturación")
        if not st.session_state.cart:
            st.info("El carrito está vacío. Agrega productos desde el panel izquierdo.")
        else:
            cart_df = pd.DataFrame([
                {
                    "Código": i["ID_Producto"],
                    "Producto": i["Nombre"],
                    "Cant.": i["Cantidad"],
                    "Precio": fmt_money(i["Precio_Unitario"]),
                    "Subtotal": fmt_money(i["Cantidad"] * i["Precio_Unitario"]),
                }
                for i in st.session_state.cart
            ])
            st.dataframe(cart_df, use_container_width=True, hide_index=True)

            # Botón quitar último o vaciar
            b1, b2 = st.columns(2)
            if b1.button("↩️ Quitar último ítem", use_container_width=True):
                st.session_state.cart.pop()
                st.rerun()
            if b2.button("🗑️ Vaciar carrito", use_container_width=True):
                st.session_state.cart = []
                st.rerun()

            st.divider()
            # Promoción y descuento manual
            promo_opts = ["Sin promoción"] + [
                f"{r['Codigo']} - {r['Nombre']} ({r['Tipo']})" for _, r in promos_activas.iterrows()
            ]
            sel_promo_str = st.selectbox("Aplicar promoción activa", promo_opts)
            promo_row = None
            if sel_promo_str != "Sin promoción":
                code = sel_promo_str.split(" - ")[0]
                promo_row = promos_activas[promos_activas["Codigo"] == code].iloc[0]

            subtotal = sum(i["Cantidad"] * i["Precio_Unitario"] for i in st.session_state.cart)
            promo_disc, _ = db.calculate_promo_discount(st.session_state.cart, promo_row, inv)
            desc_manual = st.number_input("Descuento adicional manual ($)", min_value=0.0, max_value=float(subtotal), value=0.0, step=1000.0)

            descuento_total = min(subtotal, promo_disc + desc_manual)
            iva_pct = float(cfg.get("iva_porcentaje", "0") or 0)
            base = max(0.0, subtotal - descuento_total)
            impuesto = round(base * (iva_pct / 100.0), 2)
            total_pagar = round(base + impuesto, 2)

            st.markdown(f"**Subtotal:** {fmt_money(subtotal)}")
            if promo_disc > 0:
                st.markdown(f"**Descuento por promoción:** - {fmt_money(promo_disc)}")
            if desc_manual > 0:
                st.markdown(f"**Descuento manual:** - {fmt_money(desc_manual)}")
            if impuesto > 0:
                st.markdown(f"**IVA ({iva_pct:.0f}%):** {fmt_money(impuesto)}")
            st.markdown(f"### Total a Pagar: {fmt_money(total_pagar)}")

            if metodo_pago == "Efectivo":
                recibido = st.number_input("Dinero recibido del cliente", min_value=0.0, value=float(total_pagar), step=1000.0)
                if recibido >= total_pagar:
                    st.caption(f"💵 Cambio a devolver: **{fmt_money(recibido - total_pagar)}**")
                else:
                    st.caption(f"⚠️ Faltan: **{fmt_money(total_pagar - recibido)}**")

            if st.button("✅ Confirmar Venta y Generar Factura", type="primary", use_container_width=True):
                try:
                    sale_data = db.register_sale(
                        cliente=cliente,
                        documento=documento,
                        cart_items=st.session_state.cart,
                        descuento_manual=desc_manual,
                        promo_row=promo_row,
                        metodo_pago=metodo_pago,
                    )
                    # Guardar copia PDF local en carpeta facturas/
                    pdf_path = os.path.join("facturas", f"{sale_data['No_Factura']}.pdf")
                    inv_gen.generate_invoice_pdf(sale_data, cfg, format_type="carta", output_path=pdf_path)

                    st.session_state.last_sale = sale_data
                    st.session_state.cart = []
                    st.success(f"¡Venta registrada con éxito! Factura **{sale_data['No_Factura']}** guardada en Excel y PDF.")
                    st.rerun()
                except Exception as ex:
                    st.error(f"Error al registrar la venta: {ex}")

    # Descarga inmediata de última factura
    if st.session_state.last_sale:
        ls = st.session_state.last_sale
        st.divider()
        st.success(f"🧾 Última factura generada: **{ls['No_Factura']}** — Cliente: {ls['Cliente']} — Total: {fmt_money(ls['Total_Venta'])}")
        d1, d2 = st.columns(2)
        pdf_carta = inv_gen.generate_invoice_pdf(ls, cfg, format_type="carta")
        pdf_pos = inv_gen.generate_invoice_pdf(ls, cfg, format_type="pos")
        d1.download_button(
            "📄 Descargar Factura PDF (Formato Carta)",
            data=pdf_carta,
            file_name=f"{ls['No_Factura']}_Carta.pdf",
            mime="application/pdf",
            use_container_width=True,
        )
        d2.download_button(
            "🧾 Descargar Tirilla POS PDF (80mm)",
            data=pdf_pos,
            file_name=f"{ls['No_Factura']}_POS.pdf",
            mime="application/pdf",
            use_container_width=True,
        )


# ==============================================================================
# 3. INVENTARIO Y PRECIOS
# ==============================================================================
elif menu == "📦 Inventario y Precios":
    st.markdown(
        """
        <div class="main-header">
            <h2>Inventario de Mercancía y Control de Precios</h2>
            <p>Administra tu catálogo, costos, precios de venta, márgenes y alertas de stock mínimo.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    inv = db.get_inventario()
    tab_list, tab_new, tab_edit = st.tabs(["📋 Catálogo Actual", "➕ Nuevo Producto", "✏️ Editar Producto / Precio"])

    with tab_list:
        if inv.empty:
            st.info("No hay productos registrados todavía.")
        else:
            f1, f2, f3 = st.columns(3)
            busq = f1.text_input("Buscar por nombre o código")
            cats = ["Todas"] + sorted(inv["Categoria"].dropna().unique().tolist())
            cat_sel = f2.selectbox("Categoría", cats)
            est_sel = f3.selectbox("Estado de stock", ["Todos", "Disponible", "Bajo Stock", "Agotado"])

            view = inv.copy()
            if busq:
                view = view[
                    view["Nombre"].str.contains(busq, case=False, na=False)
                    | view["ID_Producto"].str.contains(busq, case=False, na=False)
                ]
            if cat_sel != "Todas":
                view = view[view["Categoria"] == cat_sel]
            if est_sel != "Todos":
                view = view[view["Estado_Stock"] == est_sel]

            view_disp = view.copy()
            view_disp["Margen_Pct"] = (view_disp["Margen_Pct"] * 100).round(1).astype(str) + "%"
            st.dataframe(view_disp, use_container_width=True, hide_index=True)

            st.caption(
                f"Mostrando **{len(view)}** productos | Valor total del inventario mostrado: **{fmt_money(view['Valor_Inventario'].sum())}**"
            )

    with tab_new:
        with st.form("form_nuevo_producto", clear_on_submit=True):
            c1, c2, c3 = st.columns(3)
            codigo = c1.text_input("Código / SKU (opcional, se autogenera)")
            nombre = c2.text_input("Nombre del producto *")
            categoria = c3.text_input("Categoría *", value="General")

            c4, c5, c6, c7 = st.columns(4)
            costo = c4.number_input("Costo de compra ($)", min_value=0.0, step=1000.0)
            precio = c5.number_input("Precio de venta ($)", min_value=0.0, step=1000.0)
            stock_ini = c6.number_input("Stock inicial", min_value=0, step=1)
            stock_min = c7.number_input("Stock mínimo (alerta)", min_value=0, value=5, step=1)

            submitted = st.form_submit_button("💾 Guardar Producto", type="primary")
            if submitted:
                if not nombre.strip():
                    st.error("El nombre del producto es obligatorio.")
                else:
                    pid = db.add_or_update_product({
                        "ID_Producto": codigo.strip().upper(),
                        "Nombre": nombre.strip(),
                        "Categoria": categoria.strip() or "General",
                        "Costo_Unitario": costo,
                        "Precio_Venta": precio,
                        "Stock_Actual": stock_ini,
                        "Stock_Minimo": stock_min,
                        "Activo": "Sí",
                    })
                    st.success(f"Producto **{pid} - {nombre}** guardado en Excel.")
                    st.rerun()

    with tab_edit:
        if inv.empty:
            st.info("No hay productos para editar.")
        else:
            sel_id = st.selectbox(
                "Selecciona el producto a modificar",
                inv["ID_Producto"].tolist(),
                format_func=lambda x: f"{x} - {inv[inv['ID_Producto'] == x].iloc[0]['Nombre']}",
            )
            row = inv[inv["ID_Producto"] == sel_id].iloc[0]
            with st.form("form_editar_producto"):
                e1, e2 = st.columns(2)
                e_nombre = e1.text_input("Nombre", value=str(row["Nombre"]))
                e_cat = e2.text_input("Categoría", value=str(row["Categoria"]))

                e3, e4, e5, e6 = st.columns(4)
                e_costo = e3.number_input("Costo Unitario ($)", min_value=0.0, value=float(row["Costo_Unitario"]), step=500.0)
                e_precio = e4.number_input("Precio de Venta ($)", min_value=0.0, value=float(row["Precio_Venta"]), step=500.0)
                e_stock = e5.number_input("Stock Actual (ajuste manual)", min_value=0, value=int(row["Stock_Actual"]), step=1)
                e_min = e6.number_input("Stock Mínimo", min_value=0, value=int(row["Stock_Minimo"]), step=1)

                e_activo = st.selectbox("¿Producto activo para venta?", ["Sí", "No"], index=0 if row["Activo"] == "Sí" else 1)
                if st.form_submit_button("💾 Actualizar Producto", type="primary"):
                    db.add_or_update_product({
                        "ID_Producto": sel_id,
                        "Nombre": e_nombre.strip(),
                        "Categoria": e_cat.strip(),
                        "Costo_Unitario": e_costo,
                        "Precio_Venta": e_precio,
                        "Stock_Actual": e_stock,
                        "Stock_Minimo": e_min,
                        "Activo": e_activo,
                    })
                    st.success(f"Producto **{sel_id}** actualizado correctamente.")
                    st.rerun()


# ==============================================================================
# 4. COMPRAS A PROVEEDORES (LO QUE COMPRO)
# ==============================================================================
elif menu == "🚚 Compras a Proveedores":
    st.markdown(
        """
        <div class="main-header">
            <h2>Registro de Compras y Abastecimiento</h2>
            <p>Cada compra suma unidades automáticamente al inventario y actualiza el costo promedio ponderado.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    inv = db.get_inventario()
    if inv.empty:
        st.warning("Primero crea al menos un producto en el módulo de Inventario.")
    else:
        with st.form("form_compra", clear_on_submit=True):
            c1, c2, c3 = st.columns(3)
            f_compra = c1.date_input("Fecha de compra", value=date.today())
            proveedor = c2.text_input("Proveedor *", placeholder="Ej: Distribuidora Central")
            prod_id = c3.selectbox(
                "Producto comprado",
                inv["ID_Producto"].tolist(),
                format_func=lambda x: f"{x} - {inv[inv['ID_Producto'] == x].iloc[0]['Nombre']}",
            )

            default_cost = float(inv[inv["ID_Producto"] == prod_id].iloc[0]["Costo_Unitario"])
            c4, c5, c6 = st.columns(3)
            cant = c4.number_input("Cantidad comprada", min_value=1, value=10, step=1)
            costo_u = c5.number_input("Costo unitario ($)", min_value=0.0, value=default_cost, step=500.0)
            metodo = c6.selectbox("Método de pago", ["Transferencia", "Efectivo", "Nequi", "Tarjeta", "Crédito Proveedor"])

            notas = st.text_input("Notas / No. Factura proveedor")
            prom_check = st.checkbox("Recalcular costo promedio ponderado del producto en inventario", value=True)

            if st.form_submit_button("📥 Registrar Compra y Sumar Stock", type="primary"):
                if not proveedor.strip():
                    st.error("Indica el nombre del proveedor.")
                else:
                    cid = db.register_purchase(
                        fecha=f_compra.isoformat(),
                        proveedor=proveedor.strip(),
                        id_producto=prod_id,
                        cantidad=cant,
                        costo_unitario=costo_u,
                        metodo_pago=metodo,
                        notas=notas.strip(),
                        actualizar_costo_promedio=prom_check,
                    )
                    st.success(f"Compra **{cid}** registrada. Se agregaron **{cant}** unidades al inventario.")
                    st.rerun()

    st.divider()
    st.subheader("Historial de Compras")
    compras = db.get_compras()
    if compras.empty:
        st.info("Aún no hay compras registradas.")
    else:
        st.metric("Total Invertido en Compras", fmt_money(compras["Total_Compra"].sum()))
        st.dataframe(compras.iloc[::-1], use_container_width=True, hide_index=True)


# ==============================================================================
# 5. DESCUENTOS Y PROMOCIONES
# ==============================================================================
elif menu == "🏷️ Descuentos y Promociones":
    st.markdown(
        """
        <div class="main-header">
            <h2>Gestión de Descuentos y Promociones</h2>
            <p>Crea cupones de porcentaje, bonos de monto fijo, ofertas 2x1 o descuentos por volumen.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    inv = db.get_inventario()
    promos = db.get_promociones()

    with st.expander("➕ Crear Nueva Promoción", expanded=True):
        with st.form("form_promo", clear_on_submit=True):
            p1, p2, p3 = st.columns(3)
            codigo = p1.text_input("Código promocional *", placeholder="Ej: VERANO15")
            nombre = p2.text_input("Nombre descriptivo *", placeholder="Ej: 15% en toda la tienda")
            tipo = p3.selectbox("Tipo de promoción", ["Porcentaje", "Monto Fijo", "2x1", "Descuento por Volumen"])

            p4, p5, p6 = st.columns(3)
            valor = p4.number_input("Valor (% o $, dejar 0 si es 2x1)", min_value=0.0, value=10.0, step=1.0)
            cant_min = p5.number_input("Cantidad mínima de unidades", min_value=1, value=1, step=1)

            alcance_opts = ["Toda la tienda"]
            if not inv.empty:
                alcance_opts += [f"Categoria:{c}" for c in sorted(inv["Categoria"].dropna().unique())]
                alcance_opts += [f"Producto:{r['ID_Producto']}" for _, r in inv.iterrows()]
            aplica_a = p6.selectbox("Aplica a", alcance_opts)

            p7, p8 = st.columns(2)
            f_ini = p7.date_input("Fecha de inicio", value=date.today())
            f_fin = p8.date_input("Fecha de finalización", value=date.today() + timedelta(days=30))

            if st.form_submit_button("💾 Guardar Promoción", type="primary"):
                if not codigo.strip() or not nombre.strip():
                    st.error("El código y el nombre son obligatorios.")
                else:
                    pid = db.save_promotion(
                        codigo=codigo,
                        nombre=nombre,
                        tipo=tipo,
                        valor=valor,
                        cantidad_minima=cant_min,
                        aplica_a=aplica_a,
                        fecha_inicio=f_ini.isoformat(),
                        fecha_fin=f_fin.isoformat(),
                    )
                    st.success(f"Promoción **{pid} ({codigo.upper()})** creada y activada.")
                    st.rerun()

    st.subheader("Promociones Registradas")
    if promos.empty:
        st.info("No hay promociones configuradas.")
    else:
        st.dataframe(promos, use_container_width=True, hide_index=True)
        col_t1, col_t2 = st.columns([2, 1])
        sel_p = col_t1.selectbox("Activar / Desactivar promoción", promos["ID_Promo"].tolist())
        if col_t2.button("🔄 Cambiar Estado", use_container_width=True):
            db.toggle_promotion(sel_p)
            st.success(f"Estado de {sel_p} actualizado.")
            st.rerun()


# ==============================================================================
# 6. GASTOS DEL NEGOCIO (LO QUE GASTO)
# ==============================================================================
elif menu == "💸 Gastos del Negocio":
    st.markdown(
        """
        <div class="main-header">
            <h2>Control de Gastos Operativos</h2>
            <p>Registra arriendo, servicios públicos, nómina, transporte y demás egresos para conocer tu ganancia real.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    with st.form("form_gasto", clear_on_submit=True):
        g1, g2, g3 = st.columns(3)
        f_gasto = g1.date_input("Fecha", value=date.today())
        cat_gasto = g2.selectbox(
            "Categoría",
            ["Arriendo", "Servicios Públicos", "Nómina / Personal", "Transporte / Domicilios", "Publicidad", "Mantenimiento", "Papelería / Insumos", "Impuestos", "Otros"],
        )
        monto = g3.number_input("Monto ($)", min_value=0.0, step=1000.0)

        g4, g5, g6 = st.columns([2, 1, 1])
        desc = g4.text_input("Descripción del gasto *", placeholder="Ej: Pago de energía eléctrica mes actual")
        metodo = g5.selectbox("Método de pago", ["Efectivo", "Transferencia", "Nequi", "Daviplata", "Tarjeta"])
        comp = g6.text_input("No. Recibo / Comprobante")

        if st.form_submit_button("💾 Registrar Gasto", type="primary"):
            if not desc.strip() or monto <= 0:
                st.error("Ingresa una descripción válida y un monto mayor a 0.")
            else:
                gid = db.register_expense(f_gasto.isoformat(), cat_gasto, desc.strip(), monto, metodo, comp.strip())
                st.success(f"Gasto **{gid}** registrado por {fmt_money(monto)}.")
                st.rerun()

    st.divider()
    gastos = db.get_gastos()
    if gastos.empty:
        st.info("No hay gastos registrados.")
    else:
        c_g1, c_g2 = st.columns([1.4, 1])
        with c_g1:
            st.subheader("Listado de Gastos")
            st.dataframe(gastos.iloc[::-1], use_container_width=True, hide_index=True)
        with c_g2:
            st.subheader("Gastos por Categoría")
            st.metric("Total Gastos", fmt_money(gastos["Monto"].sum()))
            res_g = gastos.groupby("Categoria", as_index=False)["Monto"].sum().sort_values("Monto", ascending=False)
            st.bar_chart(res_g.set_index("Categoria"), color="#0284C7")


# ==============================================================================
# 7. HISTORIAL DE FACTURAS
# ==============================================================================
elif menu == "🧾 Historial de Facturas":
    st.markdown(
        """
        <div class="main-header">
            <h2>Historial de Ventas y Reimpresión de Facturas</h2>
            <p>Consulta cualquier venta anterior, descarga nuevamente su factura PDF o anúlala devolviendo el stock.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    ventas = db.get_ventas()
    detalles = db.get_detalle_ventas()

    if ventas.empty:
        st.info("No hay facturas emitidas aún.")
    else:
        st.dataframe(ventas.iloc[::-1], use_container_width=True, hide_index=True)

        st.divider()
        sel_fac = st.selectbox("Seleccionar factura para ver detalle / descargar / anular", ventas["No_Factura"].iloc[::-1].tolist())
        v_row = ventas[ventas["No_Factura"] == sel_fac].iloc[0]
        v_items = detalles[detalles["No_Factura"] == sel_fac]

        st.write(
            f"**Cliente:** {v_row['Cliente']} ({v_row['Documento_Cliente']}) | "
            f"**Fecha:** {v_row['Fecha']} | **Estado:** `{v_row['Estado']}` | "
            f"**Total:** {fmt_money(v_row['Total_Venta'])}"
        )
        st.dataframe(v_items, use_container_width=True, hide_index=True)

        sale_obj = {
            "No_Factura": v_row["No_Factura"],
            "Fecha": v_row["Fecha"],
            "Cliente": v_row["Cliente"],
            "Documento_Cliente": v_row["Documento_Cliente"],
            "Subtotal": float(v_row["Subtotal"]),
            "Descuento": float(v_row["Descuento"]),
            "Impuesto": float(v_row["Impuesto"]),
            "Total_Venta": float(v_row["Total_Venta"]),
            "Metodo_Pago": v_row["Metodo_Pago"],
            "Promocion_Aplicada": v_row["Promocion_Aplicada"],
            "Items": v_items.to_dict(orient="records"),
        }

        b1, b2, b3 = st.columns(3)
        b1.download_button(
            "📄 Descargar PDF (Carta)",
            data=inv_gen.generate_invoice_pdf(sale_obj, cfg, format_type="carta"),
            file_name=f"{sel_fac}_Carta.pdf",
            mime="application/pdf",
            use_container_width=True,
        )
        b2.download_button(
            "🧾 Descargar Tirilla (80mm)",
            data=inv_gen.generate_invoice_pdf(sale_obj, cfg, format_type="pos"),
            file_name=f"{sel_fac}_POS.pdf",
            mime="application/pdf",
            use_container_width=True,
        )
        if v_row["Estado"] == "Pagada":
            if b3.button("❌ Anular Factura y Devolver Stock", use_container_width=True):
                db.cancel_sale(sel_fac)
                st.warning(f"Factura **{sel_fac}** anulada. Las unidades fueron devueltas al inventario.")
                st.rerun()


# ==============================================================================
# 8. CONFIGURACIÓN Y BASE DE DATOS EXCEL
# ==============================================================================
elif menu == "⚙️ Configuración y Excel":
    st.markdown(
        """
        <div class="main-header">
            <h2>Configuración del Negocio y Base de Datos Excel</h2>
            <p>Personaliza los encabezados de tus facturas, gestiona copias de seguridad y descarga tu archivo Excel.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    c_cfg, c_db = st.columns([1.3, 1])

    with c_cfg:
        st.subheader("Datos del Negocio (para Facturas)")
        with st.form("form_config"):
            n_neg = st.text_input("Nombre del negocio", value=cfg.get("nombre_negocio", ""))
            n_nit = st.text_input("NIT / RUT / Documento", value=cfg.get("nit_rut", ""))
            n_dir = st.text_input("Dirección", value=cfg.get("direccion", ""))
            c_t1, c_t2 = st.columns(2)
            n_tel = c_t1.text_input("Teléfono", value=cfg.get("telefono", ""))
            n_cor = c_t2.text_input("Correo electrónico", value=cfg.get("correo", ""))
            c_t3, c_t4, c_t5 = st.columns(3)
            n_mon = c_t3.text_input("Símbolo de moneda", value=cfg.get("moneda", "$"))
            n_iva = c_t4.number_input("IVA (%)", min_value=0.0, max_value=50.0, value=float(cfg.get("iva_porcentaje", "0") or 0), step=1.0)
            n_pre = c_t5.text_input("Prefijo factura", value=cfg.get("prefijo_factura", "FAC"))
            n_msg = st.text_area("Mensaje al pie de la factura", value=cfg.get("mensaje_factura", ""))

            if st.form_submit_button("💾 Guardar Configuración", type="primary"):
                db.save_config({
                    "nombre_negocio": n_neg.strip(),
                    "nit_rut": n_nit.strip(),
                    "direccion": n_dir.strip(),
                    "telefono": n_tel.strip(),
                    "correo": n_cor.strip(),
                    "moneda": n_mon.strip() or "$",
                    "iva_porcentaje": str(n_iva),
                    "prefijo_factura": n_pre.strip().upper() or "FAC",
                    "mensaje_factura": n_msg.strip(),
                })
                st.success("Configuración guardada en la hoja `Configuracion` del Excel.")
                st.rerun()

    with c_db:
        st.subheader("Base de Datos Excel (.xlsx)")
        st.info(
            "Todos tus datos viven localmente en **`base_datos_negocio.xlsx`**. "
            "Cierra el archivo en Excel antes de registrar movimientos en el programa para evitar bloqueos."
        )

        with open(db.DEFAULT_DB_PATH, "rb") as f_xl:
            st.download_button(
                "📥 Descargar Base de Datos Excel Actual",
                data=f_xl.read(),
                file_name=f"base_datos_negocio_{date.today().isoformat()}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                type="primary",
            )

        if st.button("🛡️ Crear Copia de Seguridad Local (carpeta backups/)", use_container_width=True):
            b_path = db.create_backup()
            st.success(f"Respaldo guardado en: `{b_path}`")

        st.divider()
        st.subheader("Cargar / Restaurar Excel (.xlsx)")
        st.caption("Sube una copia previa de `base_datos_negocio.xlsx` para restaurar todos tus datos (muy útil en Streamlit Cloud).")
        uploaded_xl = st.file_uploader("Seleccionar archivo .xlsx", type=["xlsx"], key="upload_db_xlsx")
        if uploaded_xl is not None:
            if st.button("📤 Reemplazar Base de Datos con este Excel", use_container_width=True):
                try:
                    import openpyxl
                    wb_check = openpyxl.load_workbook(uploaded_xl)
                    required_sheets = {"Inventario", "Compras", "Ventas", "Detalle_Ventas", "Gastos", "Promociones", "Configuracion"}
                    if not required_sheets.issubset(set(wb_check.sheetnames)):
                        st.error("El archivo no contiene todas las hojas requeridas del sistema.")
                    else:
                        db.create_backup()
                        with open(db.DEFAULT_DB_PATH, "wb") as out_f:
                            out_f.write(uploaded_xl.getvalue())
                        st.session_state.cart = []
                        st.session_state.last_sale = None
                        st.success("Base de datos restaurada correctamente desde el archivo Excel.")
                        st.rerun()
                except Exception as ex:
                    st.error(f"No se pudo leer el archivo Excel: {ex}")

        st.divider()
        st.subheader("Reiniciar Base de Datos")
        st.caption("Usa esta opción cuando termines de probar los datos de ejemplo y quieras iniciar tu negocio desde cero.")
        confirm_reset = st.checkbox("Confirmo que quiero crear un respaldo y dejar las tablas vacías")
        if st.button("🧹 Vaciar Datos e Iniciar en Limpio", disabled=not confirm_reset, use_container_width=True):
            b_path = db.create_backup()
            db.create_workbook(db.DEFAULT_DB_PATH, with_sample_data=False)
            st.session_state.cart = []
            st.session_state.last_sale = None
            st.success(f"Base de datos reiniciada vacía. Respaldo previo guardado en `{b_path}`.")
            st.rerun()
