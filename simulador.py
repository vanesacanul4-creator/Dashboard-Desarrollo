# ==============================================================================
# SISTEMA DE SIMULACIÓN DE PRESUPUESTO MUNICIPAL
# Materia: Desarrollo Sustentable
# 
# ------------------------------------------------------------------------------
# GUÍA RÁPIDA PARA EXPLICAR EL CÓDIGO Y MODIFICARLO EN LA DEMOSTRACIÓN
# ------------------------------------------------------------------------------
# 
# 1. ¿QUÉ SE PUEDE MODIFICAR SIN ROMPER EL SISTEMA?
#    - Los colores: Puedes cambiar los códigos HEX (ej. #611232) en la sección de CSS.
#      Aquí tienes más opciones de paletas por si necesitas cambiar el diseño:
#      
#      * OPCIÓN A (Actual - Estado de México): 
#        Primario: #611232 (Guinda) | Secundario: #9F2241 (Vino) | Acento: #BC955C (Dorado)
#      
#      * OPCIÓN B (Azul Institucional):
#        Primario: #002B5E (Azul Marino) | Secundario: #005A9C (Azul Rey) | Acento: #B3A369 (Dorado opaco)
#      
#      * OPCIÓN C (Verde Sustentable):
#        Primario: #1B4D3E (Verde Bosque) | Secundario: #2E8B57 (Verde Mar) | Acento: #A3C1AD (Verde Salvia)
#      
#      * OPCIÓN D (Moderno / Naranja):
#        Primario: #D35400 (Naranja Oscuro) | Secundario: #E67E22 (Zanahoria) | Acento: #F1C40F (Amarillo)
#      
#    - Los textos: Puedes cambiar cualquier texto entre comillas (títulos, párrafos).
#    - La tipografía: En el CSS, busca 'Segoe UI'. Puedes cambiarlo por 'Arial', 'Times New Roman', etc.
#
# 2. ¿QUÉ NO SE DEBE MODIFICAR?
#    - Las librerías de la línea 50 (import). Si las borras, todo falla.
#    - La lógica matemática (sumas y restas en la línea 150 en adelante).
#    - La conexión al Excel (nombre del archivo y hojas).
# ==============================================================================

import streamlit as st
import pandas as pd
import plotly.express as px

# --- 1. CONFIGURACIÓN DE LA PÁGINA ---
st.set_page_config(page_title="Simulador de Presupuesto", layout="wide")

# --- 2. DISEÑO VISUAL (CSS) ---
st.markdown("""
    <style>
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}

    /* UNIFICACIÓN DE FUENTE: 
       Aplicamos la misma fuente limpia a títulos, textos, tablas y gráficas */
    html, body, [class*="css"], h1, h2, h3, h4, .stMarkdown {
        font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif !important;
    }
    
    h1, h2, h3 {
        color: #611232 !important; /* Color primario para los títulos */
        border-bottom: 1px solid #cccccc;
        padding-bottom: 10px;
        font-weight: 600;
    }

    /* DISEÑO DEL MENÚ LATERAL */
    [data-testid="stSidebar"] { background-color: #611232 !important; }
    [data-testid="stSidebar"] * { color: #ffffff !important; }
    
    [data-testid="stSidebar"] .stRadio input[type="radio"] { display: none; }
    
    [data-testid="stSidebar"] .stRadio label {
        padding: 12px 15px !important;
        background-color: transparent !important;
        border-bottom: 1px solid rgba(255, 255, 255, 0.1) !important;
        cursor: pointer;
        transition: 0.3s;
    }
    
    /* Colores de interacción del menú (Hover y Selección) */
    [data-testid="stSidebar"] .stRadio label:hover { background-color: #9F2241 !important; }
    [data-testid="stSidebar"] .stRadio label:has(input:checked) { background-color: #BC955C !important; }
    [data-testid="stSidebar"] .stRadio label:has(input:checked) * { color: #611232 !important; font-weight: bold; }

    /* RECUADRO DE LA FUENTE DE DATOS EN EL MENÚ */
    .source-box {
        background-color: #4a0e26 !important; 
        color: #ffffff !important;
        border: 1px solid #BC955C; 
        border-radius: 4px;
        padding: 10px;
        font-family: 'Consolas', 'Courier New', monospace !important; /* Letra de código para esta caja */
        font-size: 0.9em;
        margin-bottom: 5px;
    }

    /* RECUADROS DE DICTAMEN (Aprobado / Rechazado) */
    .cuadro-dictamen {
        background-color: #f8f1f1;
        border-left: 5px solid #611232;
        padding: 15px;
        margin-bottom: 20px;
        border-radius: 4px;
    }
    .cuadro-error {
        background-color: #fdf2f2;
        border-left: 5px solid #d32f2f;
        padding: 15px;
        margin-bottom: 20px;
        color: #d32f2f;
        border-radius: 4px;
    }
    </style>
""", unsafe_allow_html=True)

# --- 3. CONEXIÓN CON LA BASE DE DATOS (EXCEL) ---
# Modifica esta ruta solo si mueves el archivo de carpeta.
RUTA_EXCEL = "datos_presupuesto.xlsx"

try:
    df_presupuesto = pd.read_excel(RUTA_EXCEL, sheet_name="Presupuesto")
    presupuesto_total = float(df_presupuesto.iloc[0, 0])
    df_problemas = pd.read_excel(RUTA_EXCEL, sheet_name="Problematicas")
    df_escenarios = pd.read_excel(RUTA_EXCEL, sheet_name="Escenarios_prueba")
except Exception as e:
    st.error(f"Error al leer el Excel. Verifique que esté en la ruta: {RUTA_EXCEL}")
    st.stop()

# --- 4. MENÚ LATERAL ---
with st.sidebar:
    st.markdown("<h2 style='text-align: center; border:none; margin-bottom: 0; color: #ffffff !important;'>Gobierno del Estado de México</h2>", unsafe_allow_html=True)
    st.markdown("<p style='text-align: center; font-size: 0.85em; color: #BC955C !important; margin-top: 5px;'>Secretaría de Desarrollo Sustentable</p>", unsafe_allow_html=True)
    st.markdown("---")
    
    opcion = st.radio("Navegación:", ["1. Simulador", "2. Fundamento Legal", "3. Escenarios de Prueba"], label_visibility="collapsed")
    
    st.markdown("---")
    st.markdown("**SISTEMA DE ORIGEN**")
    st.markdown("Datos cargados desde:")
    st.markdown('<div class="source-box">datos_presupuesto.xlsx</div>', unsafe_allow_html=True)
    
    if st.button("Recargar Datos", use_container_width=True):
        st.rerun()

# =========================================================
# VENTANA 1: SIMULADOR PRINCIPAL
# =========================================================
if opcion == "1. Simulador":
    st.title("Panel de Control Presupuestal")
    st.write("Distribuya el presupuesto limitado entre las problemáticas prioritarias. El sistema validará que no exceda el monto constitucionalmente autorizado.")
    
    # Recuadro del millón (heredará la fuente limpia definida arriba)
    st.markdown(f"""
    <div class="cuadro-dictamen">
        <strong style="color: #611232;">PRESUPUESTO TOTAL DISPONIBLE:</strong> 
        <span style="font-size: 1.2em; font-weight: bold; color: #611232;">${presupuesto_total:,.2f} MXN</span>
    </div>
    """, unsafe_allow_html=True)

    st.subheader("Asignación de Recursos")
    
    cols = st.columns(3)
    montos_asignados = [] 
    
    for i, col in enumerate(cols):
        with col:
            nombre_prob = df_problemas.loc[i, 'Problematica']
            prioridad = df_problemas.loc[i, 'Prioridad']
            monto_inicial = float(df_problemas.loc[i, 'Monto_Inicial'])
            justificacion = df_problemas.loc[i, 'Justificacion_breve']
            
            st.markdown(f"**{nombre_prob}**")
            st.caption(f"Prioridad: {prioridad}")
            
            monto = st.number_input("Monto ($):", min_value=0.0, value=monto_inicial, step=50000.0, key=f"input_{i}")
            montos_asignados.append(monto)
            
            st.caption(f"*{justificacion}*")

    monto_residuos, monto_agua, monto_digital = montos_asignados

    # --- 5. LÓGICA MATEMÁTICA ---
    total_asignado = sum(montos_asignados)
    saldo_restante = presupuesto_total - total_asignado
    
    st.markdown("---")
    
    # --- 6. VALIDACIONES ---
    if total_asignado > presupuesto_total:
        st.markdown(f"""
        <div class="cuadro-error">
            <strong>DICTAMEN: RECHAZADO</strong><br>
            El total asignado (${total_asignado:,.2f}) supera el límite de ${presupuesto_total:,.2f}. Modifique los montos.
        </div>
        """, unsafe_allow_html=True)
    else:
        st.markdown(f"""
        <div class="cuadro-dictamen">
            <strong>DICTAMEN: APROBADO</strong><br>
            Total Asignado: ${total_asignado:,.2f} MXN | Saldo Restante: ${saldo_restante:,.2f} MXN
        </div>
        """, unsafe_allow_html=True)
        
        if total_asignado > 0:
            st.subheader("Análisis de la Distribución")
            
            datos_grafica = pd.DataFrame({
                "Problemática": ["Residuos", "Agua", "Digital"],
                "Monto": montos_asignados
            })
            
            # --- COLORES DE LAS GRÁFICAS ---
            # Si quieres cambiar los colores de las gráficas, modifica esta lista.
            # Asegúrate de poner 3 códigos HEX separados por comas.
            colores_graficas = ['#611232', '#9F2241', '#BC955C']
            
            # Fuente explícita para las gráficas de Plotly (para asegurar que sea la misma)
            fuente_graficas = dict(family="Segoe UI, Tahoma, Geneva, Verdana, sans-serif", size=12, color="#333333")

            col_g1, col_g2 = st.columns(2)
            
            with col_g1:
                fig_b = px.bar(datos_grafica, x='Problemática', y='Monto', 
                               title='Inversión en Pesos', color='Problemática', 
                               color_discrete_sequence=colores_graficas, template="plotly_white")
                fig_b.update_layout(showlegend=False, font=fuente_graficas)
                st.plotly_chart(fig_b, use_container_width=True)
                
            with col_g2:
                fig_p = px.pie(datos_grafica, values='Monto', names='Problemática', 
                               title='Proporción del Gasto', 
                               color_discrete_sequence=colores_graficas, template="plotly_white")
                fig_p.update_layout(font=fuente_graficas)
                st.plotly_chart(fig_p, use_container_width=True)
                
            st.subheader("Conclusión Automática")
            
            indice_max = montos_asignados.index(max(montos_asignados))
            indice_min = montos_asignados.index(min(montos_asignados))
            nombres = ["Residuos Sólidos", "Agua Potable", "Acceso Digital"]
            
            st.write(f"El rubro con mayor inversión es **{nombres[indice_max]}** recibiendo **${max(montos_asignados):,.2f}** ({(max(montos_asignados)/presupuesto_total)*100:.1f}% del total).")
            st.write(f"El rubro con menor inversión es **{nombres[indice_min]}** recibiendo **${min(montos_asignados):,.2f}** ({(min(montos_asignados)/presupuesto_total)*100:.1f}% del total).")
            st.write(f"El presupuesto está **dentro de los límites** y queda un saldo de **${saldo_restante:,.2f}**.")

# =========================================================
# VENTANA 2: FUNDAMENTO LEGAL
# =========================================================
elif opcion == "2. Fundamento Legal":
    st.title("Fundamento Constitucional")
    st.write("Justificación legal de la asignación presupuestal.")
    st.markdown("---")
    
    st.subheader("Artículo 4.º (Derecho al Agua y Medio Ambiente)")
    st.write("Al destinar recursos a residuos y agua, el Estado garantiza el derecho de la población a un entorno sano y al acceso al vital líquido. Es una obligación constitucional prioritaria.")
    
    st.subheader("Artículo 25 (Rectoría del Estado)")
    st.write("El Estado es el rector del desarrollo nacional. Al asignar este presupuesto, el municipio orienta el crecimiento hacia un modelo sustentable que busca el bienestar social, económico y ambiental.")
    
    st.subheader("Artículo 26 (Planeación Democrática)")
    st.write("Este simulador es un ejercicio de planeación. Asignar recursos limitados obliga a priorizar las necesidades sociales de manera organizada y justificada.")
    
    st.subheader("Artículo 6.º (Derecho a las TIC)")
    st.write("Destinar recursos al Acceso Digital Rural asegura que las comunidades marginadas tengan acceso a Internet, cerrando la brecha digital y garantizando un derecho constitucional.")

# =========================================================
# VENTANA 3: ESCENARIOS DE PRUEBA
# =========================================================
elif opcion == "3. Escenarios de Prueba":
    st.title("Matriz de Validación")
    st.write("Registro extraído del Excel para auditar el correcto funcionamiento de las validaciones del sistema.")
    st.markdown("---")
    
    tabla_limpia = df_escenarios.dropna(subset=['Escenario'])
    st.dataframe(tabla_limpia[['Escenario', 'Residuos_Solidos', 'Agua_Potable', 'Acceso_Digital', 'Resultado_Esperado']], use_container_width=True, hide_index=True)
    
    st.info("Nota: El escenario 4 demuestra que el sistema bloquea correctamente cualquier asignación que supere el millón de pesos.")
