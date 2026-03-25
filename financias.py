import streamlit as st
import pandas as pd
import sqlite3
import plotly.express as px
import requests
from io import BytesIO
from datetime import datetime

# --- CONFIGURACIÓN ---
st.set_page_config(page_title="Iván Finanzas Pro", layout="wide")

st.markdown("""
    <style>
    .main { background-color: #f4f6f9; }
    [data-testid="stMetric"] { background-color: #ffffff; border-radius: 12px; padding: 15px; box-shadow: 0px 2px 8px rgba(0,0,0,0.1); }
    .stTabs [data-baseweb="tab-list"] { gap: 8px; flex-wrap: wrap; }
    .stTabs [data-baseweb="tab"] { background-color: #e9ecef; border-radius: 8px 8px 0 0; padding: 10px 15px; font-weight: bold; }
    .stTabs [aria-selected="true"] { background-color: #007bff !important; color: white !important; }
    </style>
    """, unsafe_allow_html=True)

# --- BASE DE DATOS ---
DB_NAME = "ivan_finanzas_master.db"

def get_conn():
    return sqlite3.connect(DB_NAME)

def init_db():
    with get_conn() as conn:
        conn.execute("""CREATE TABLE IF NOT EXISTS movimientos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            mes TEXT, seccion TEXT, fecha TEXT, 
            item TEXT, descripcion TEXT, monto REAL, extra TEXT
        )""")
        conn.execute("""CREATE TABLE IF NOT EXISTS dolares (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            mes TEXT, fecha TEXT, 
            usd REAL, precio_compra REAL, precio_venta REAL
        )""")
        conn.execute("""CREATE TABLE IF NOT EXISTS metas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nombre TEXT, objetivo REAL, acumulado REAL
        )""")
init_db()

# --- API DÓLAR EN TIEMPO REAL ---
@st.cache_data(ttl=600) # Se actualiza cada 10 minutos para no saturar
def obtener_dolar_blue():
    try:
        r = requests.get("https://dolarapi.com/v1/dolares/blue", timeout=5)
        if r.status_code == 200:
            return float(r.json()['venta'])
    except:
        pass
    return 1000.0 # Valor de respaldo si no hay internet

dolar_vivo = obtener_dolar_blue()

# --- SIDEBAR & SELECTOR DE MES ---
with st.sidebar:
    st.title("⚙️ Panel de Control")
    meses = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"]
    mes_sel = st.selectbox("📅 Seleccioná el Mes:", meses, index=datetime.now().month - 1)
    anio_sel = st.selectbox("Año:", [2025, 2026], index=1)
    periodo = f"{mes_sel} {anio_sel}"
    
    st.divider()
    
    # --- IMPORTAR EXCEL (OPCIONAL) ---
    st.subheader("📥 Importar Excel (Opcional)")
    st.write("Podés seguir usando la app manualmente o subir tu Excel para llenar todo rápido.")
    archivo = st.file_uploader("Subí tu archivo (.xlsx)", type=["xlsx"])
    
    if archivo:
        reemplazar = st.checkbox("Reemplazar datos manuales", value=False, help="Si marcas esto, se borrará todo lo de este mes antes de importar.")
        if st.button("🚀 Procesar Excel"):
            try:
                xls = pd.ExcelFile(archivo)
                with get_conn() as conn:
                    if reemplazar:
                        conn.execute("DELETE FROM movimientos WHERE mes = ?", (periodo,))
                        conn.execute("DELETE FROM dolares WHERE mes = ?", (periodo,))
                    
                    mapeo = {
                        'TARJETAS': 'TARJETAS', 'SERVICIOS': 'SERVICIOS', 
                        'PRESTAMOS': 'PRESTAMOS', 'ME DEBEN': 'ME DEBEN', 
                        'BILLETERAS': 'BILLETERAS', 'OTROS': 'OTROS'
                    }
                    
                    for hoja in xls.sheet_names:
                        hoja_upper = str(hoja).strip().upper()
                        
                        if hoja_upper in mapeo:
                            df = pd.read_excel(xls, hoja)
                            df.columns = [str(c).strip().upper() for c in df.columns]
                            for _, row in df.iterrows():
                                monto = 0
                                for c in ['MONTO', 'TOTAL', 'IMPORTE']:
                                    if c in df.columns: monto = row[c]; break
                                
                                detalle = "Sin Detalle"
                                for c in ['DESCRIPCIÓN', 'DETALLE', 'MOTIVO', 'SERVICIO', 'PERSONA', 'ENTIDAD/DETALLE', 'CATEGORÍA', 'BILLETERA']:
                                    if c in df.columns: detalle = row[c]; break
                                
                                if pd.notnull(monto) and float(monto) != 0:
                                    conn.execute("INSERT INTO movimientos (mes, seccion, fecha, item, descripcion, monto, extra) VALUES (?,?,?,?,?,?,?)",
                                                 (periodo, mapeo[hoja_upper], datetime.now().strftime("%d/%m/%Y"), str(detalle), str(detalle), float(monto), "Importado"))
                        
                        elif hoja_upper in ['DOLARES', 'DÓLARES']:
                            df = pd.read_excel(xls, hoja)
                            df.columns = [str(c).strip().upper() for c in df.columns]
                            for _, row in df.iterrows():
                                usd = row.get('DÓLARES', row.get('DOLARES', 0))
                                pc = row.get('PRECIO COMPRA', 0)
                                pv = row.get('PRECIO VENTA (HOY)', row.get('PRECIO VENTA', 0))
                                if pd.notnull(usd) and float(usd) != 0:
                                    conn.execute("INSERT INTO dolares (mes, fecha, usd, precio_compra, precio_venta) VALUES (?,?,?,?,?)",
                                                 (periodo, datetime.now().strftime("%d/%m/%Y"), float(usd), float(pc), float(pv)))
                        
                        elif hoja_upper == 'RESUMEN':
                            df = pd.read_excel(xls, hoja)
                            df.columns = [str(c).strip().upper() for c in df.columns]
                            for _, row in df.iterrows():
                                concepto = str(row.get('CONCEPTO', '')).upper()
                                if 'SUELDO' in concepto or 'NETO' in concepto:
                                    m_sueldo = row.get('TARJETAS', row.get('MONTO', 0))
                                    if pd.notnull(m_sueldo) and float(m_sueldo) != 0:
                                        conn.execute("INSERT INTO movimientos (mes, seccion, fecha, item, descripcion, monto, extra) VALUES (?,?,?,?,?,?,?)",
                                                     (periodo, 'SUELDO', datetime.now().strftime("%d/%m/%Y"), "Sueldo", "Importado Excel", float(m_sueldo), ""))

                st.success("✅ ¡Excel importado correctamente!")
                st.rerun()
            except Exception as e:
                st.error(f"Error al procesar el Excel: {e}")

st.title(f"🛡️ Gestión Financiera: {periodo}")

# --- CARGA DE DATOS ---
with get_conn() as conn:
    df_mov = pd.read_sql(f"SELECT * FROM movimientos WHERE mes = '{periodo}'", conn)
    df_dol = pd.read_sql(f"SELECT * FROM dolares WHERE mes = '{periodo}'", conn)
    df_metas = pd.read_sql("SELECT * FROM metas", conn)

# --- CÁLCULOS DEL RESUMEN ---
def get_total(seccion):
    if not df_mov.empty: return df_mov[df_mov['seccion'] == seccion]['monto'].sum()
    return 0.0

sueldo = get_total('SUELDO')
tarjetas = get_total('TARJETAS')
servicios = get_total('SERVICIOS')
prestamos = get_total('PRESTAMOS')
billeteras = get_total('BILLETERAS')
otros = get_total('OTROS')
gabi_me_deben = get_total('ME DEBEN')

total_gastos = tarjetas + servicios + prestamos + billeteras + otros
total_general = total_gastos - gabi_me_deben
saldo_restante = sueldo - total_general

# --- PESTAÑAS (AHORA SON 10) ---
tabs = st.tabs(["📊 RESUMEN", "💵 SUELDO", "💳 TARJETAS", "🏠 SERVICIOS", "📉 PRÉSTAMOS", "🤝 ME DEBEN", "📱 BILLETERAS", "🛒 OTROS", "🇺🇸 DÓLARES", "🎯 METAS"])

# --- FUNCIÓN REUTILIZABLE PARA CRUD MANUAL ---
def render_seccion(seccion, titulo_item, titulo_desc, titulo_extra="Extra (opcional)"):
    st.subheader(f"Gestión de {seccion}")
    
    with st.expander(f"➕ Agregar a {seccion}", expanded=False):
        with st.form(f"form_{seccion}"):
            c1, c2, c3, c4 = st.columns(4)
            f = c1.date_input("Fecha", datetime.now().date())
            i = c2.text_input(titulo_item)
            d = c3.text_input(titulo_desc)
            m = c4.number_input("Monto $", min_value=0.0, step=100.0)
            e = st.text_input(titulo_extra)
            
            if st.form_submit_button("Guardar"):
                with get_conn() as conn:
                    conn.execute("INSERT INTO movimientos (mes, seccion, fecha, item, descripcion, monto, extra) VALUES (?,?,?,?,?,?,?)",
                                 (periodo, seccion, f.strftime("%d/%m/%Y"), i, d, m, e))
                st.rerun()
    
    df_sec = df_mov[df_mov['seccion'] == seccion].copy()
    if not df_sec.empty:
        df_edit = st.data_editor(df_sec[['id', 'fecha', 'item', 'descripcion', 'monto', 'extra']], 
                                 column_config={"id": None}, use_container_width=True, key=f"edit_{seccion}")
        
        col_b1, col_b2 = st.columns(2)
        if col_b1.button(f"💾 Guardar Ediciones ({seccion})"):
            with get_conn() as conn:
                for _, r in df_edit.iterrows():
                    conn.execute("UPDATE movimientos SET fecha=?, item=?, descripcion=?, monto=?, extra=? WHERE id=?", 
                                 (r['fecha'], r['item'], r['descripcion'], r['monto'], r['extra'], r['id']))
            st.rerun()
            
        with col_b2.expander("🗑️ Eliminar un registro"):
            id_borrar = st.selectbox("Seleccionar para eliminar", df_edit['id'], format_func=lambda x: f"ID: {x} - {df_edit[df_edit['id']==x]['item'].values[0]}", key=f"del_sel_{seccion}")
            if st.button("Eliminar permanentemente", key=f"del_btn_{seccion}"):
                with get_conn() as conn:
                    conn.execute("DELETE FROM movimientos WHERE id=?", (id_borrar,))
                st.rerun()
        
        st.metric(f"TOTAL {seccion}", f"${df_sec['monto'].sum():,.2f}")
    else:
        st.info(f"No hay registros en {seccion} este mes.")

# --- CONTENIDO DE CADA PESTAÑA ---

with tabs[0]: # RESUMEN
    st.header("📋 Resumen Consolidado")
    
    m1, m2, m3 = st.columns(3)
    m1.metric("💰 Sueldo / Ingresos", f"${sueldo:,.2f}")
    m2.metric("⚖️ TOTAL GENERAL (A Pagar)", f"${total_general:,.2f}", help="Gastos totales menos lo que te deben")
    m3.metric("🏦 SALDO RESTANTE", f"${saldo_restante:,.2f}", delta=f"${saldo_restante:,.2f}", delta_color="normal")
    
    st.divider()
    
    col_t1, col_t2 = st.columns([2, 1])
    resumen_data = {
        "Concepto": ["Tarjetas", "Servicios", "Préstamos", "Billeteras", "Otros", "Dinero que me deben (resta)", "TOTAL GENERAL"],
        "Monto": [f"${tarjetas:,.2f}", f"${servicios:,.2f}", f"${prestamos:,.2f}", f"${billeteras:,.2f}", f"${otros:,.2f}", f"-${gabi_me_deben:,.2f}", f"${total_general:,.2f}"]
    }
    
    with col_t1:
        st.subheader("Desglose de Conceptos")
        st.table(pd.DataFrame(resumen_data))
        
        # --- MEJORA: EXPORTAR A EXCEL ---
        st.markdown("### 📥 Descargar Reporte")
        def generar_excel():
            output = BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                pd.DataFrame(resumen_data).to_excel(writer, sheet_name='Resumen', index=False)
                if not df_mov.empty: df_mov.to_excel(writer, sheet_name='Detalles', index=False)
                if not df_dol.empty: df_dol.to_excel(writer, sheet_name='Dolares', index=False)
            return output.getvalue()
        
        st.download_button(label="📄 Descargar Excel del Mes", 
                           data=generar_excel(), 
                           file_name=f"Reporte_Finanzas_{periodo.replace(' ', '_')}.xlsx", 
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        
    with col_t2:
        if total_gastos > 0:
            fig = px.pie(names=["Tarjetas", "Servicios", "Préstamos", "Billeteras", "Otros"],
                         values=[tarjetas, servicios, prestamos, billeteras, otros], hole=0.4)
            st.plotly_chart(fig, use_container_width=True)

with tabs[1]: render_seccion("SUELDO", "Concepto", "Lugar de cobro", "Mes")
with tabs[2]: render_seccion("TARJETAS", "Tarjeta", "Descripción", "Cuotas")
with tabs[3]: render_seccion("SERVICIOS", "Servicio", "Descripción", "Vencimiento")
with tabs[4]: render_seccion("PRESTAMOS", "Entidad", "Descripción", "Cuotas")
with tabs[5]: render_seccion("ME DEBEN", "Persona", "Motivo", "Estado")
with tabs[6]: render_seccion("BILLETERAS", "Billetera", "Descripción", "Nota")
with tabs[7]: render_seccion("OTROS", "Categoría", "Descripción", "Lugar")

with tabs[8]: # DÓLARES CON API
    st.subheader("💵 Control de Dólares")
    st.info(f"📡 Cotización Dólar Blue actual (API DolarHoy): **${dolar_vivo:,.2f}**")
    
    with st.expander("➕ Cargar Compra de Dólares", expanded=False):
        with st.form("form_dolares"):
            col_d1, col_d2, col_d3 = st.columns(3)
            f_dol = col_d1.date_input("Fecha", datetime.now().date())
            u_dol = col_d2.number_input("Cantidad USD", min_value=0.01)
            p_compra = col_d3.number_input("Precio Compra ARS", min_value=1.0)
            # El valor por defecto de venta ahora es el que traemos de internet
            p_venta = st.number_input("Precio Venta (Usa el actual por defecto)", value=dolar_vivo, min_value=1.0)
            
            if st.form_submit_button("Guardar Compra"):
                with get_conn() as conn:
                    conn.execute("INSERT INTO dolares (mes, fecha, usd, precio_compra, precio_venta) VALUES (?,?,?,?,?)",
                                 (periodo, f_dol.strftime("%d/%m/%Y"), u_dol, p_compra, p_venta))
                st.rerun()

    if not df_dol.empty:
        # Botón mágico para actualizar todas tus compras al precio de hoy
        if st.button("🔄 Actualizar todo mi portfolio al valor Blue actual"):
            with get_conn() as conn:
                conn.execute("UPDATE dolares SET precio_venta = ? WHERE mes = ?", (dolar_vivo, periodo))
            st.success("¡Portfolio actualizado!")
            st.rerun()

        df_dol['Inversión (Pesos)'] = df_dol['usd'] * df_dol['precio_compra']
        df_dol['Retorno (Pesos)'] = df_dol['usd'] * df_dol['precio_venta']
        df_dol['Resultado Final'] = df_dol['Retorno (Pesos)'] - df_dol['Inversión (Pesos)']
        
        df_show = df_dol[['id', 'fecha', 'usd', 'precio_compra', 'Inversión (Pesos)', 'precio_venta', 'Retorno (Pesos)', 'Resultado Final']].copy()
        df_show.columns = ['ID', 'Fecha', 'Dólares', 'Precio Compra', 'Inversión', 'Precio Venta', 'Retorno', 'Resultado Final']
        
        st.dataframe(df_show.style.format({
            'Dólares': '{:.2f}', 'Precio Compra': '${:,.2f}', 'Inversión': '${:,.2f}', 
            'Precio Venta': '${:,.2f}', 'Retorno': '${:,.2f}', 'Resultado Final': '${:,.2f}'
        }), use_container_width=True)
        
        with st.expander("🗑️ Eliminar Compra Dólar"):
            id_del_dol = st.selectbox("ID para borrar", df_dol['id'], key="del_dol")
            if st.button("Eliminar Dólares"):
                with get_conn() as conn: conn.execute("DELETE FROM dolares WHERE id=?", (id_del_dol,))
                st.rerun()
                
        ganancia_total = df_dol['Resultado Final'].sum()
        st.metric("GANANCIA/PÉRDIDA NETA (Dólares)", f"${ganancia_total:,.2f}", delta=f"${ganancia_total:,.2f}")
    else:
        st.write("Sin registros en dólares este mes.")

with tabs[9]: # --- MEJORA: METAS DE AHORRO ---
    st.header("🎯 Metas de Ahorro y Proyectos")
    st.write("Acá podés destinar parte de tu *Saldo Restante* a objetivos (ej: Actualizar tu PC).")
    
    with st.form("form_metas"):
        col_m1, col_m2 = st.columns(2)
        n_meta = col_m1.text_input("Nombre de la Meta (Ej: Placa de Video)")
        obj_meta = col_m2.number_input("¿Cuánta plata necesitás? ($)", min_value=1.0)
        if st.form_submit_button("Crear Meta"):
            with get_conn() as conn:
                conn.execute("INSERT INTO metas (nombre, objetivo, acumulado) VALUES (?,?,0)", (n_meta, obj_meta))
            st.rerun()
            
    if not df_metas.empty:
        st.divider()
        for _, row in df_metas.iterrows():
            st.markdown(f"### 🏆 {row['nombre']}")
            progreso = min(row['acumulado'] / row['objetivo'], 1.0)
            st.progress(progreso)
            st.caption(f"Ahorrado: ${row['acumulado']:,.2f} de ${row['objetivo']:,.2f} ({int(progreso*100)}%)")
            
            c_meta1, c_meta2 = st.columns([3, 1])
            with c_meta1:
                with st.form(f"add_funds_{row['id']}"):
                    monto_a_sumar = st.number_input("Agregar plata a esta meta ($)", min_value=1.0, step=1000.0)
                    if st.form_submit_button("Sumar Fondos"):
                        with get_conn() as conn:
                            conn.execute("UPDATE metas SET acumulado = acumulado + ? WHERE id = ?", (monto_a_sumar, row['id']))
                        st.rerun()
            with c_meta2:
                if st.button("❌ Borrar", key=f"del_meta_{row['id']}"):
                    with get_conn() as conn:
                        conn.execute("DELETE FROM metas WHERE id = ?", (row['id'],))
                    st.rerun()
            st.markdown("---")