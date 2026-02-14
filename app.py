import streamlit as st
import pandas as pd
from datetime import datetime
from io import BytesIO

# Cargar datos de ambos Excel
@st.cache_data
def load_data():
    # Archivo de colaboradores, tiendas y asignaciones
    col_df = pd.read_excel('Para AC.xlsx', sheet_name='Colaborador')
    ti_df = pd.read_excel('Para AC.xlsx', sheet_name='Tienda')
    as_df = pd.read_excel('Para AC.xlsx', sheet_name='Asignacion ')
    
    # Mapeo: Nombre -> Lista de (Supermercado, Formato)
    mapping = {}
    for _, row in as_df.iterrows():
        emp_id = row['ID Empleado']
        tienda_id = row['ID Tienda']
        name_row = col_df[col_df['ID_COLABORADOR'] == emp_id]
        if not name_row.empty:
            name = name_row.iloc[0]['Nombre ']
            tienda_row = ti_df[ti_df['ID_Tienda'] == tienda_id]
            if not tienda_row.empty:
                sup = tienda_row.iloc[0]['Supermercado']
                fmt = str(tienda_row.iloc[0]['Formato'])  # Asegurar string para match
                if name not in mapping:
                    mapping[name] = []
                mapping[name].append((sup, fmt))
    nombres = col_df['Nombre '].tolist()
    
    # Archivo de promociones: Mapeo Formato -> Lista de Nombres_Promocion
    prom_df = pd.read_excel('promociones AC01.xlsx', sheet_name='Promociones ')
    promos_by_format = {}
    for _, row in prom_df.iterrows():
        fmt = str(row['Formato '])  # Nota: Columna 'Formato ' con espacio
        nombre_promo = row['Nombre_Promocion ']
        if fmt not in promos_by_format:
            promos_by_format[fmt] = []
        promos_by_format[fmt].append(nombre_promo)
    
    return nombres, mapping, promos_by_format

st.title("Formulario de Actividades Comerciales - Prueba con Promociones")

# Cargar datos
nombres, asignaciones, promos_by_format = load_data()

# Sidebar: Resumen de Asignaciones y Conteo de Promos
with st.sidebar:
    st.header("Resumen de Rutas")
    for nombre, tiendas in asignaciones.items():
        st.write(f"**{nombre}** ({len(tiendas)} tiendas)")
        for sup, fmt in tiendas:
            count = len(promos_by_format.get(fmt, []))
            st.write(f"- {sup} ({fmt}) → {count} promos")
        st.write("---")
    st.header("Promos por Formato")
    for fmt, lista in promos_by_format.items():
        st.write(f"{fmt}: {len(lista)}")

# Paso 1: Selección de Colaborador
nombre = st.selectbox("Selecciona tu Nombre", nombres)

# Paso 2: Tiendas filtradas
tienda_options = []
if nombre:
    for sup, fmt in asignaciones.get(nombre, []):
        tienda_options.append(f"{sup} ({fmt})")
    if tienda_options:
        tienda = st.selectbox("Selecciona tu Tienda", tienda_options)
        
        # Extraer formato (maneja espacios)
        if '(' in tienda:
            formato = tienda.split('(')[1].split(')')[0].strip()
        else:
            formato = 'Pali '  # Default, pero usa real
        st.info(f"**Formato detectado: {formato}**")
        
        # Paso 3: Promociones filtradas por formato
        promos = promos_by_format.get(formato, [])
        if not promos:
            st.warning("¡No hay promociones definidas para este formato! (Agrega al Excel de promos).")
        else:
            st.subheader(f"Validación de Promociones ({len(promos)} items)")
            
            respuestas = {}
            all_valid = True
            
            for i, promo in enumerate(promos):
                with st.expander(f"{promo}"):
                    col1, col2 = st.columns(2)
                    with col1:
                        activa = st.radio("¿La promoción está activa?", ["Sí", "No"], key=f"activa_{i}")
                    with col2:
                        pregunta_exhib = "¿Tiene Exhibicion Adicional ?"  # Fija del Excel
                        visual = st.radio(pregunta_exhib, ["Sí", "No"], key=f"visual_{i}")
                    
                    # Foto evidencia (obligatoria si activa Sí)
                    if activa == "Sí":
                        foto_evidencia = st.file_uploader("Foto de Evidencia (Obligatoria)", type=['jpg', 'png', 'pdf'], key=f"foto_{i}")
                        if foto_evidencia is None:
                            st.error("¡Foto de evidencia obligatoria para promoción activa!")
                            all_valid = False
                        else:
                            st.success(f"Foto evidencia cargada: {foto_evidencia.name}")
                    else:
                        foto_evidencia = None
                    
                    # Foto adicional (obligatoria si visual Sí)
                    if visual == "Sí":
                        foto_adic = st.file_uploader("Foto Adicional de Exhibición (Obligatoria)", type=['jpg', 'png', 'pdf'], key=f"adic_{i}")
                        if foto_adic is None:
                            st.error("¡Foto adicional obligatoria para exhibición!")
                            all_valid = False
                        else:
                            st.success(f"Foto adicional cargada: {foto_adic.name}")
                    else:
                        foto_adic = None
                    
                    obs = st.text_area("Observaciones (Obligatorio)", key=f"obs_{i}", height=100)
                    if not obs or not obs.strip():
                        st.error("¡Observaciones obligatorias!")
                        all_valid = False
                    else:
                        st.success("Observaciones OK")
                    
                    respuestas[promo] = {
                        'activa': activa,
                        'foto_evidencia': foto_evidencia.name if foto_evidencia else None,
                        'visual': visual,
                        'foto_adic': foto_adic.name if foto_adic else None,
                        'obs': obs
                    }
            
            # Submit
            if st.button("Enviar Reporte") and all_valid:
                timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                output_data = {
                    'Timestamp': [timestamp],
                    'Colaborador': [nombre],
                    'Tienda': [tienda],
                    'Formato': [formato]
                }
                # Agregar respuestas por promo (columnas dinámicas)
                for promo, data in respuestas.items():
                    for key, val in data.items():
                        safe_key = promo.replace(' ', '_').replace(',', '')  # Limpia para Excel
                        output_data[f"{safe_key}_{key}"] = [val]
                
                output_df = pd.DataFrame(output_data)
                excel_buffer = BytesIO()
                output_df.to_excel(excel_buffer, index=False, engine='openpyxl')
                st.download_button(
                    label="📥 Descargar Reporte Excel",
                    data=excel_buffer.getvalue(),
                    file_name=f"reporte_{nombre.replace(' ', '_')}_{timestamp}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
                st.balloons()
                st.success("¡Reporte generado! Listo para auditar actividades comerciales.")
            elif st.button("Enviar Reporte"):
                st.error("¡Corrige los errores en rojo antes de enviar!")
    else:
        st.warning("No hay tiendas asignadas para este colaborador.")
else:
    st.info("Selecciona un nombre para empezar. ¡Prueba con Alicia para ver Pali/Maxi!")

# Footer
st.markdown("---")
st.caption("*App para pruebas en Managua. Promos variables: Actualiza 'promociones AC01.xlsx' para cambios.*")