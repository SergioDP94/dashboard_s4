import streamlit as st
import pandas as pd
from io import BytesIO
from datetime import date
from sqlalchemy import (
    create_engine, Column, Integer, String, Float, Date,
    ForeignKey, UniqueConstraint, event
)
from sqlalchemy.orm import declarative_base, sessionmaker

# 1. Configuración de página y conexión a SQLite
st.set_page_config(page_title="Gestión de Tienda", layout="wide")

DATABASE_URL = "sqlite:///tienda.db"
engine = create_engine(DATABASE_URL, connect_args={"check_same_thread": False})
Base = declarative_base()

@event.listens_for(engine, "connect")
def activar_foreign_keys(dbapi_connection, connection_record):
    cursor = dbapi_connection.cursor()
    cursor.execute("PRAGMA foreign_keys=ON")
    cursor.close()

# 2. Definición de modelos ORM (misma estructura de 4 tablas)
class Producto(Base):
    __tablename__ = "productos"
    id_producto = Column(Integer, primary_key=True, autoincrement=True)
    producto = Column(String, nullable=False)
    categoria = Column(String, nullable=False)
    precio_actual = Column(Float, nullable=False)

class Cliente(Base):
    __tablename__ = "clientes"
    id_cliente = Column(Integer, primary_key=True, autoincrement=True)
    cliente = Column(String, nullable=False)
    ciudad = Column(String)
    correo = Column(String)

class Pedido(Base):
    __tablename__ = "pedidos"
    id_pedido = Column(Integer, primary_key=True, autoincrement=True)
    fecha = Column(Date, nullable=False)
    id_cliente = Column(Integer, ForeignKey("clientes.id_cliente"), nullable=False)

class DetallePedido(Base):
    __tablename__ = "detalle_pedido"
    id_detalle = Column(Integer, primary_key=True, autoincrement=True)
    id_pedido = Column(Integer, ForeignKey("pedidos.id_pedido"), nullable=False)
    id_producto = Column(Integer, ForeignKey("productos.id_producto"), nullable=False)
    cantidad = Column(Integer, nullable=False)
    precio_unitario = Column(Float, nullable=False)
    __table_args__ = (
        UniqueConstraint("id_pedido", "id_producto", name="uq_pedido_producto"),
    )

Base.metadata.create_all(engine)
Session = sessionmaker(bind=engine)

# 3. Funciones de consulta y exportación
def cargar_datos():
    df_prod = pd.read_sql("SELECT * FROM productos", engine)
    df_cli = pd.read_sql("SELECT * FROM clientes", engine)
    df_ped = pd.read_sql("SELECT * FROM pedidos", engine)
    df_det = pd.read_sql("SELECT * FROM detalle_pedido", engine)
    
    if not df_ped.empty:
        df_ped["fecha"] = pd.to_datetime(df_ped["fecha"]).dt.date
    return df_prod, df_cli, df_ped, df_det

def generar_excel_pedido(id_pedido_sel, df_ped, df_det, df_cli, df_prod):
    cab = df_ped[df_ped["id_pedido"] == id_pedido_sel].merge(
        df_cli, on="id_cliente", how="left"
    )
    det = df_det[df_det["id_pedido"] == id_pedido_sel].merge(
        df_prod[["id_producto", "producto"]], on="id_producto", how="left"
    )
    det["subtotal"] = (det["cantidad"] * det["precio_unitario"]).round(2)
    det_export = det[["id_producto", "producto", "cantidad", "precio_unitario", "subtotal"]]
    
    cab_export = cab[["id_pedido", "fecha", "id_cliente", "cliente", "ciudad", "correo"]].copy()
    cab_export["moneda"] = "PEN"
    cab_export["total_pedido"] = round(det_export["subtotal"].sum(), 2)
    
    salida = BytesIO()
    with pd.ExcelWriter(salida, engine="openpyxl", datetime_format="DD/MM/YYYY") as writer:
        cab_export.to_excel(writer, sheet_name="datos_generales", index=False)
        det_export.to_excel(writer, sheet_name="detalle", index=False)
    return salida.getvalue()

# Cargar datos actuales
df_productos, df_clientes, df_pedidos, df_detalle = cargar_datos()

st.title("Aplicación de Pedidos y Ventas (PEN)")

# Navegación por pestañas
tab_dashboard, tab_nuevo_pedido, tab_maestros, tab_exportar = st.tabs([
    "Dashboard e Indicadores",
    "Registrar Pedido",
    "Productos y Clientes",
    "Exportar Pedido a Excel"
])

# ==========================================
# PESTAÑA 1: DASHBOARD, FILTROS E INDICADORES
# ==========================================
with tab_dashboard:
    if df_pedidos.empty or df_detalle.empty:
        st.info("Aún no hay pedidos registrados en la base de datos.")
    else:
        # Unir las 4 tablas para el análisis
        df_completo = (
            df_detalle
            .merge(df_pedidos, on="id_pedido", how="left")
            .merge(df_clientes, on="id_cliente", how="left")
            .merge(df_productos[["id_producto", "producto", "categoria"]], on="id_producto", how="left")
        )
        df_completo["subtotal"] = (df_completo["cantidad"] * df_completo["precio_unitario"]).round(2)

        # Barra de filtros
        st.subheader("Filtros de Consulta")
        col_f1, col_f2, col_f3 = st.columns(3)
        
        with col_f1:
            categorias_disp = sorted(df_completo["categoria"].dropna().unique())
            cat_sel = st.multiselect("Categoría", categorias_disp, default=categorias_disp)
        with col_f2:
            clientes_disp = sorted(df_completo["cliente"].dropna().unique())
            cli_sel = st.multiselect("Cliente", clientes_disp, default=clientes_disp)
        with col_f3:
            fecha_min, fecha_max = df_completo["fecha"].min(), df_completo["fecha"].max()
            rango_fechas = st.date_input("Rango de fechas", value=(fecha_min, fecha_max))

        # Aplicar filtros
        df_filtrado = df_completo[
            (df_completo["categoria"].isin(cat_sel)) &
            (df_completo["cliente"].isin(cli_sel))
        ]
        if isinstance(rango_fechas, tuple) and len(rango_fechas) == 2:
            df_filtrado = df_filtrado[
                (df_filtrado["fecha"] >= rango_fechas[0]) &
                (df_filtrado["fecha"] <= rango_fechas[1])
            ]

        st.divider()

        # Indicadores (KPIs)
        kpi1, kpi2, kpi3, kpi4 = st.columns(4)
        kpi1.metric("Importe Total", f"S/ {df_filtrado['subtotal'].sum():,.2f}")
        kpi2.metric("Pedidos Únicos", df_filtrado["id_pedido"].nunique())
        kpi3.metric("Líneas de Detalle", len(df_filtrado))
        kpi4.metric("Unidades Vendidas", int(df_filtrado["cantidad"].sum()))

        st.divider()

        # Gráficos y tablas resumen
        c_izq, c_der = st.columns([1, 1.3])
        with c_izq:
            st.markdown("**Importe por Categoría (PEN)**")
            por_cat = (
                df_filtrado.groupby("categoria", as_index=False)["subtotal"]
                .sum()
                .sort_values("subtotal", ascending=False)
            )
            st.bar_chart(por_cat.set_index("categoria")["subtotal"])

        with c_der:
            st.markdown("**Resumen por Pedido**")
            resumen_ped = (
                df_filtrado.groupby(["id_pedido", "fecha", "cliente", "ciudad"], as_index=False)["subtotal"]
                .sum()
                .rename(columns={"subtotal": "total_pedido"})
                .sort_values("id_pedido", ascending=False)
            )
            st.dataframe(resumen_ped, use_container_width=True, hide_index=True)

# ==========================================
# PESTAÑA 2: REGISTRAR NUEVO PEDIDO
# ==========================================
with tab_nuevo_pedido:
    st.subheader("Crear Nuevo Pedido")
    if df_clientes.empty or df_productos.empty:
        st.warning("Debes tener al menos un cliente y un producto registrados.")
    else:
        # Estado temporal en sesión para los ítems del carrito
        if "carrito_pedido" not in st.session_state:
            st.session_state.carrito_pedido = []

        col_cab1, col_cab2 = st.columns(2)
        with col_cab1:
            opciones_clientes = dict(zip(
                df_clientes["id_cliente"],
                df_clientes["id_cliente"].astype(str) + " - " + df_clientes["cliente"]
            ))
            id_cliente_sel = st.selectbox(
                "Seleccionar Cliente",
                options=list(opciones_clientes.keys()),
                format_func=lambda x: opciones_clientes[x]
            )
        with col_cab2:
            fecha_pedido = st.date_input("Fecha del Pedido", value=date.today())

        st.markdown("**Agregar productos al pedido**")
        col_p1, col_p2, col_p3 = st.columns([2, 1, 1])
        
        opciones_prod = dict(zip(
            df_productos["id_producto"],
            df_productos["producto"] + " (S/ " + df_productos["precio_actual"].map("{:.2f}".format) + ")"
        ))
        with col_p1:
            id_prod_sel = st.selectbox(
                "Producto",
                options=list(opciones_prod.keys()),
                format_func=lambda x: opciones_prod[x]
            )
        with col_p2:
            cantidad_sel = st.number_input("Cantidad", min_value=1, step=1, value=1)
        with col_p3:
            st.write("")
            st.write("")
            if st.button("Añadir línea", use_container_width=True):
                prod_info = df_productos[df_productos["id_producto"] == id_prod_sel].iloc[0]
                # Evitar duplicar el mismo producto en el pedido (suma cantidad si ya existe)
                existente = next((item for item in st.session_state.carrito_pedido if item["id_producto"] == id_prod_sel), None)
                if existente:
                    existente["cantidad"] += int(cantidad_sel)
                    existente["subtotal"] = round(existente["cantidad"] * existente["precio_unitario"], 2)
                else:
                    st.session_state.carrito_pedido.append({
                        "id_producto": int(id_prod_sel),
                        "producto": prod_info["producto"],
                        "cantidad": int(cantidad_sel),
                        "precio_unitario": float(prod_info["precio_actual"]),
                        "subtotal": round(int(cantidad_sel) * float(prod_info["precio_actual"]), 2)
                    })

        # Mostrar detalle actual en preparación
        if st.session_state.carrito_pedido:
            df_carrito = pd.DataFrame(st.session_state.carrito_pedido)
            st.dataframe(df_carrito, use_container_width=True, hide_index=True)
            total_actual = df_carrito["subtotal"].sum()
            st.markdown(f"**Total del pedido: S/ {total_actual:,.2f}**")

            col_btn1, col_btn2 = st.columns(2)
            with col_btn1:
                if st.button("Guardar Pedido en Base de Datos", type="primary", use_container_width=True):
                    session = Session()
                    try:
                        nuevo_ped = Pedido(fecha=fecha_pedido, id_cliente=int(id_cliente_sel))
                        session.add(nuevo_ped)
                        session.flush()  # Obtiene el id_pedido autogenerado antes del commit

                        for item in st.session_state.carrito_pedido:
                            linea = DetallePedido(
                                id_pedido=nuevo_ped.id_pedido,
                                id_producto=item["id_producto"],
                                cantidad=item["cantidad"],
                                precio_unitario=item["precio_unitario"]
                            )
                            session.add(linea)

                        session.commit()
                        st.session_state.carrito_pedido = []
                        st.success(f"Pedido #{nuevo_ped.id_pedido} registrado correctamente.")
                        st.rerun()
                    except Exception as e:
                        session.rollback()
                        st.error(f"Error al guardar el pedido: {e}")
                    finally:
                        session.close()
            with col_btn2:
                if st.button("Limpiar líneas", use_container_width=True):
                    st.session_state.carrito_pedido = []
                    st.rerun()

# ==========================================
# PESTAÑA 3: REGISTRAR PRODUCTOS Y CLIENTES
# ==========================================
with tab_maestros:
    col_prod, col_cli = st.columns(2)

    # Formulario Productos
    with col_prod:
        st.subheader("Nuevo Producto")
        with st.form("form_producto", clear_on_submit=True):
            nombre_prod = st.text_input("Nombre del producto")
            cat_prod = st.text_input("Categoría")
            precio_prod = st.number_input("Precio actual (PEN)", min_value=0.10, step=1.00, format="%.2f")
            submit_prod = st.form_submit_button("Guardar Producto")

            if submit_prod:
                if not nombre_prod.strip() or not cat_prod.strip():
                    st.error("El nombre y la categoría son obligatorios.")
                else:
                    session = Session()
                    try:
                        nuevo = Producto(
                            producto=nombre_prod.strip(),
                            categoria=cat_prod.strip(),
                            precio_actual=float(precio_prod)
                        )
                        session.add(nuevo)
                        session.commit()
                        st.success(f"Producto '{nombre_prod}' agregado.")
                        st.rerun()
                    except Exception as e:
                        session.rollback()
                        st.error(f"Error: {e}")
                    finally:
                        session.close()

        st.markdown("**Catálogo Actual**")
        st.dataframe(df_productos, use_container_width=True, hide_index=True)

    # Formulario Clientes
    with col_cli:
        st.subheader("Nuevo Cliente")
        with st.form("form_cliente", clear_on_submit=True):
            nombre_cli = st.text_input("Nombre completo")
            ciudad_cli = st.text_input("Ciudad")
            correo_cli = st.text_input("Correo electrónico")
            submit_cli = st.form_submit_button("Guardar Cliente")

            if submit_cli:
                if not nombre_cli.strip():
                    st.error("El nombre del cliente es obligatorio.")
                else:
                    session = Session()
                    try:
                        nuevo = Cliente(
                            cliente=nombre_cli.strip(),
                            ciudad=ciudad_cli.strip(),
                            correo=correo_cli.strip()
                        )
                        session.add(nuevo)
                        session.commit()
                        st.success(f"Cliente '{nombre_cli}' agregado.")
                        st.rerun()
                    except Exception as e:
                        session.rollback()
                        st.error(f"Error: {e}")
                    finally:
                        session.close()

        st.markdown("**Clientes Registrados**")
        st.dataframe(df_clientes, use_container_width=True, hide_index=True)

# ==========================================
# PESTAÑA 4: EXPORTAR DOCUMENTO DE PEDIDO
# ==========================================
with tab_exportar:
    st.subheader("Exportar Comprobante de Pedido (.xlsx)")
    if df_pedidos.empty:
        st.info("No hay pedidos disponibles para exportar.")
    else:
        pedidos_info = df_pedidos.merge(df_clientes, on="id_cliente", how="left").sort_values("id_pedido", ascending=False)
        opciones_ped = dict(zip(
            pedidos_info["id_pedido"],
            "Pedido #" + pedidos_info["id_pedido"].astype(str) + " | " +
            pedidos_info["fecha"].astype(str) + " | " + pedidos_info["cliente"]
        ))

        id_export_sel = st.selectbox(
            "Selecciona el pedido a descargar",
            options=list(opciones_ped.keys()),
            format_func=lambda x: opciones_ped[x]
        )

        # Vista previa de las dos hojas
        det_prev = df_detalle[df_detalle["id_pedido"] == id_export_sel].merge(
            df_productos[["id_producto", "producto"]], on="id_producto", how="left"
        )
        det_prev["subtotal"] = (det_prev["cantidad"] * det_prev["precio_unitario"]).round(2)

        st.markdown(f"**Detalle del Pedido #{id_export_sel}** (Total: S/ {det_prev['subtotal'].sum():,.2f})")
        st.dataframe(
            det_prev[["id_producto", "producto", "cantidad", "precio_unitario", "subtotal"]],
            use_container_width=True,
            hide_index=True
        )

        excel_bytes = generar_excel_pedido(
            id_export_sel, df_pedidos, df_detalle, df_clientes, df_productos
        )

        st.download_button(
            label=f"Descargar pedido_{id_export_sel}.xlsx",
            data=excel_bytes,
            file_name=f"pedido_{id_export_sel}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )