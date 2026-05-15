# ====================================================================
# APLICACIÓN DE SEGUIMIENTO DE PRESUPUESTO DE OBRA
# Framework: Streamlit
# Lenguaje: Python 3.11+
# Propósito: Gestión profesional de albaranes y seguimiento de gastos
# ====================================================================

import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import os
from pathlib import Path
import plotly.express as px
import plotly.graph_objects as go
from utils.excel_manager import (
    crear_excel_inicial,
    agregar_registro,
    leer_datos_excel,
    obtener_trabajadores,
    obtener_partidas,
    obtener_suma_gastos,
    exportar_csv
)
from utils.email_sender import enviar_excel_por_correo, validar_credenciales_gmail

# ====================================================================
# CONFIGURACIÓN INICIAL
# ====================================================================

# Configurar página de Streamlit
st.set_page_config(
    page_title="📊 Seguimiento de Obra",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Estilos CSS personalizados
st.markdown("""
    <style>
    /* Estilos generales */
    .stApp {
        background-color: #f8f9fa;
    }
    
    /* Título principal */
    .titulo-principal {
        text-align: center;
        color: #2c3e50;
        font-size: 2.5em;
        font-weight: bold;
        margin-bottom: 0.5em;
    }
    
    /* Subtítulo */
    .subtitulo {
        text-align: center;
        color: #7f8c8d;
        font-size: 1.1em;
        margin-bottom: 2em;
    }
    
    /* Cajas de métrica */
    .metrica-box {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
        color: white;
        padding: 20px;
        border-radius: 10px;
        text-align: center;
        box-shadow: 0 4px 6px rgba(0, 0, 0, 0.1);
    }
    
    .metrica-valor {
        font-size: 2em;
        font-weight: bold;
        margin: 10px 0;
    }
    
    .metrica-etiqueta {
        font-size: 0.9em;
        opacity: 0.9;
    }
    </style>
""", unsafe_allow_html=True)

# Rutas de archivos
DATA_DIR = Path("data")
UPLOADS_DIR = Path("uploads")
ASSETS_DIR = Path("assets")
EXCEL_FILE = DATA_DIR / "seguimiento_presupuesto.xlsx"

# Crear directorios si no existen
DATA_DIR.mkdir(exist_ok=True)
UPLOADS_DIR.mkdir(exist_ok=True)
ASSETS_DIR.mkdir(exist_ok=True)

# Crear archivo Excel inicial si no existe
if not EXCEL_FILE.exists():
    crear_excel_inicial(EXCEL_FILE)

# ====================================================================
# FUNCIONES AUXILIARES
# ====================================================================

def mostrar_encabezado():
    """Muestra el encabezado con logo y título"""
    col1, col2, col3 = st.columns([1, 2, 1])
    
    with col2:
        st.markdown("""
            <div class="titulo-principal">
            📊 Seguimiento de Obra
            </div>
            <div class="subtitulo">
            Gestión profesional de presupuestos y albaranes
            </div>
        """, unsafe_allow_html=True)

def validar_formulario(numero_albaran, fecha, trabajador, partida, gasto, comentarios):
    """Valida los datos del formulario"""
    errores = []
    
    if not numero_albaran or numero_albaran.strip() == "":
        errores.append("❌ El número de albarán es obligatorio")
    
    if not trabajador or trabajador.strip() == "":
        errores.append("❌ El nombre del trabajador es obligatorio")
    
    if not partida or partida.strip() == "":
        errores.append("❌ La partida presupuestaria es obligatoria")
    
    try:
        gasto_float = float(gasto)
        if gasto_float <= 0:
            errores.append("❌ El gasto debe ser mayor a 0 €")
    except (ValueError, TypeError):
        errores.append("❌ El gasto debe ser un número válido")
    
    return errores

def mostrar_metricas():
    """Muestra las métricas principales en el dashboard"""
    try:
        df = leer_datos_excel(EXCEL_FILE)
        
        if df.empty:
            st.info("📭 No hay registros aún. ¡Crea el primer albarán!")
            return
        
        # Calcular métricas
        gasto_total = df["Gastos"].sum()
        num_albaranes = len(df)
        gasto_promedio = gasto_total / num_albaranes if num_albaranes > 0 else 0
        num_trabajadores = df["Trabajador"].nunique()
        
        # Mostrar métricas en columnas
        col1, col2, col3, col4 = st.columns(4)
        
        with col1:
            st.metric(
                label="💰 Gasto Total",
                value=f"€ {gasto_total:,.2f}",
                delta=None
            )
        
        with col2:
            st.metric(
                label="📋 Albaranes",
                value=num_albaranes,
                delta=None
            )
        
        with col3:
            st.metric(
                label="📊 Gasto Promedio",
                value=f"€ {gasto_promedio:,.2f}",
                delta=None
            )
        
        with col4:
            st.metric(
                label="👥 Trabajadores",
                value=num_trabajadores,
                delta=None
            )
    
    except Exception as e:
        st.error(f"Error al cargar métricas: {str(e)}")

def mostrar_grafico_gastos_por_partida():
    """Muestra gráfico de gastos por partida presupuestaria"""
    try:
        df = leer_datos_excel(EXCEL_FILE)
        
        if df.empty:
            st.info("📭 No hay datos para mostrar gráficos")
            return
        
        # Agrupar por partida
        gastos_por_partida = df.groupby("Partida")["Gastos"].sum().sort_values(ascending=False)
        
        # Crear gráfico de barras
        fig = px.bar(
            x=gastos_por_partida.values,
            y=gastos_por_partida.index,
            orientation='h',
            title="💶 Gastos por Partida Presupuestaria",
            labels={'x': 'Gasto (€)', 'y': 'Partida'},
            color=gastos_por_partida.values,
            color_continuous_scale='Viridis'
        )
        
        fig.update_layout(
            height=400,
            hovermode='y unified',
            showlegend=False
        )
        
        st.plotly_chart(fig, use_container_width=True)
    
    except Exception as e:
        st.error(f"Error al generar gráfico: {str(e)}")

def mostrar_grafico_evolucion_gastos():
    """Muestra gráfico de evolución acumulada de gastos"""
    try:
        df = leer_datos_excel(EXCEL_FILE)
        
        if df.empty:
            return
        
        # Ordenar por fecha
        df_sorted = df.sort_values('Fecha')
        df_sorted['Gastos_Acumulados'] = df_sorted['Gastos'].cumsum()
        
        # Crear gráfico de línea
        fig = px.line(
            df_sorted,
            x='Fecha',
            y='Gastos_Acumulados',
            title="📈 Evolución Acumulada de Gastos",
            labels={'Fecha': 'Fecha', 'Gastos_Acumulados': 'Gasto Acumulado (€)'},
            markers=True
        )
        
        fig.update_layout(
            height=400,
            hovermode='x unified'
        )
        
        st.plotly_chart(fig, use_container_width=True)
    
    except Exception as e:
        st.error(f"Error al generar gráfico de evolución: {str(e)}")

# ====================================================================
# INTERFAZ PRINCIPAL
# ====================================================================

def main():
    """Función principal de la aplicación"""
    
    # Mostrar encabezado
    mostrar_encabezado()
    
    # Sidebar
    with st.sidebar:
        st.markdown("### ⚙️ Menú Principal")
        st.markdown("---")
        
        st.info(
            "🎯 **Bienvenido**\n\n"
            "Esta aplicación permite gestionar de forma profesional "
            "el seguimiento de presupuestos y albaranes de obra.\n\n"
            "Selecciona una opción del menú para comenzar."
        )
    
    # Crear pestañas principales
    tab1, tab2, tab3, tab4, tab5 = st.tabs([
        "➕ Nuevo Registro",
        "📊 Dashboard",
        "📋 Ver Registros",
        "📧 Correo",
        "ℹ️ Ayuda"
    ])
    
    # ====================================================================
    # TAB 1: NUEVO REGISTRO
    # ====================================================================
    with tab1:
        st.markdown("### ➕ Crear Nuevo Albarán")
        st.markdown("---")
        
        # Obtener opciones de partidas
        partidas = obtener_partidas()
        
        # Formulario con st.form
        with st.form(key="formulario_albaran", clear_on_submit=True):
            # Primera fila: Número de albarán y Fecha
            col1, col2 = st.columns(2)
            with col1:
                numero_albaran = st.text_input(
                    label="Número de Albarán",
                    placeholder="Ej: ALB-001",
                    help="Número único del albarán"
                )
            with col2:
                fecha_albaran = st.date_input(
                    label="Fecha del Albarán",
                    value=datetime.now(),
                    help="Selecciona la fecha del albarán"
                )
            
            # Segunda fila: Trabajador y Partida
            col3, col4 = st.columns(2)
            with col3:
                trabajador = st.text_input(
                    label="Nombre del Trabajador",
                    placeholder="Ej: Juan García",
                    help="Nombre de quien realiza el trabajo"
                )
            with col4:
                partida = st.selectbox(
                    label="Partida Presupuestaria",
                    options=partidas,
                    help="Selecciona la partida asociada"
                )
            
            # Tercera fila: Gasto
            col5, col6 = st.columns([2, 1])
            with col5:
                gasto = st.number_input(
                    label="Gasto del Albarán (€)",
                    min_value=0.0,
                    step=0.01,
                    format="%.2f",
                    help="Cantidad en euros"
                )
            with col6:
                st.markdown("")
                st.markdown("<div style='text-align: center; margin-top: 2em; font-size: 1.5em;'>€</div>", unsafe_allow_html=True)
            
            # Cuarta fila: Comentarios
            comentarios = st.text_area(
                label="Comentarios Adicionales",
                placeholder="Ej: Reparación de puertas, incluye material",
                height=100,
                help="Detalles adicionales sobre el albarán"
            )
            
            # Quinta fila: Subida de imágenes
            st.markdown("**📸 Subir Fotos del Albarán (opcional)**")
            imagenes_subidas = st.file_uploader(
                label="Selecciona una o varias imágenes",
                type=["jpg", "jpeg", "png", "gif"],
                accept_multiple_files=True,
                help="Formatos: JPG, PNG, GIF"
            )
            
            # Botón de envío
            st.markdown("---")
            col_btn1, col_btn2 = st.columns([1, 3])
            with col_btn1:
                submit_button = st.form_submit_button(
                    label="✅ Guardar Albarán",
                    use_container_width=True
                )
        
        # Procesar formulario
        if submit_button:
            # Validar datos
            errores = validar_formulario(numero_albaran, fecha_albaran, trabajador, partida, gasto, comentarios)
            
            if errores:
                for error in errores:
                    st.error(error)
            else:
                try:
                    # Guardar imágenes
                    nombres_imagenes = []
                    if imagenes_subidas:
                        for imagen in imagenes_subidas:
                            # Crear nombre único para la imagen
                            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                            nombre_imagen = f"{numero_albaran}_{timestamp}_{imagen.name}"
                            ruta_imagen = UPLOADS_DIR / nombre_imagen
                            
                            # Guardar imagen
                            with open(ruta_imagen, "wb") as f:
                                f.write(imagen.getbuffer())
                            
                            nombres_imagenes.append(nombre_imagen)
                    
                    # Agregar registro a Excel
                    agregar_registro(
                        archivo_excel=EXCEL_FILE,
                        numero_albaran=numero_albaran,
                        fecha=fecha_albaran,
                        trabajador=trabajador,
                        partida=partida,
                        gasto=float(gasto),
                        comentarios=comentarios,
                        imagenes=", ".join(nombres_imagenes) if nombres_imagenes else ""
                    )
                    
                    # Mensaje de éxito
                    st.success(f"✅ ¡Albarán {numero_albaran} guardado correctamente!")
                    st.balloons()
                    
                    # Mostrar resumen
                    st.markdown("### 📋 Resumen del Registro")
                    col1, col2 = st.columns(2)
                    with col1:
                        st.metric("Albarán", numero_albaran)
                        st.metric("Trabajador", trabajador)
                    with col2:
                        st.metric("Fecha", fecha_albaran.strftime("%d/%m/%Y"))
                        st.metric("Gasto", f"€ {gasto:,.2f}")
                    
                    if imagenes_subidas:
                        st.markdown(f"📸 Se guardaron **{len(imagenes_subidas)}** imagen(es)")
                
                except Exception as e:
                    st.error(f"❌ Error al guardar: {str(e)}")
    
    # ====================================================================
    # TAB 2: DASHBOARD
    # ====================================================================
    with tab2:
        st.markdown("### 📊 Dashboard de Seguimiento")
        st.markdown("---")
        
        # Mostrar métricas
        mostrar_metricas()
        st.markdown("---")
        
        # Mostrar gráficos
        col1, col2 = st.columns(2)
        
        with col1:
            mostrar_grafico_gastos_por_partida()
        
        with col2:
            mostrar_grafico_evolucion_gastos()
    
    # ====================================================================
    # TAB 3: VER REGISTROS
    # ====================================================================
    with tab3:
        st.markdown("### 📋 Registros Guardados")
        st.markdown("---")
        
        try:
            df = leer_datos_excel(EXCEL_FILE)
            
            if df.empty:
                st.info("📭 No hay registros aún. Crea el primer albarán en la pestaña 'Nuevo Registro'")
            else:
                # Filtros
                col1, col2, col3 = st.columns(3)
                
                with col1:
                    trabajadores = obtener_trabajadores(EXCEL_FILE)
                    filtro_trabajador = st.selectbox(
                        "Filtrar por Trabajador",
                        ["Todos"] + sorted(trabajadores),
                        key="filtro_trabajador"
                    )
                
                with col2:
                    partidas = obtener_partidas()
                    filtro_partida = st.selectbox(
                        "Filtrar por Partida",
                        ["Todas"] + sorted(partidas),
                        key="filtro_partida"
                    )
                
                with col3:
                    # Opción para descargar
                    formato_descarga = st.radio(
                        "Formato de descarga",
                        ["Excel", "CSV"],
                        horizontal=True
                    )
                
                # Aplicar filtros
                df_filtrado = df.copy()
                
                if filtro_trabajador != "Todos":
                    df_filtrado = df_filtrado[df_filtrado["Trabajador"] == filtro_trabajador]
                
                if filtro_partida != "Todas":
                    df_filtrado = df_filtrado[df_filtrado["Partida"] == filtro_partida]
                
                # Mostrar tabla
                st.markdown(f"**📊 Registros: {len(df_filtrado)} / {len(df)}**")
                
                # Formatear para mostrar
                df_mostrar = df_filtrado.copy()
                df_mostrar['Gastos'] = df_mostrar['Gastos'].apply(lambda x: f"€ {x:,.2f}")
                df_mostrar['Fecha'] = pd.to_datetime(df_mostrar['Fecha']).dt.strftime("%d/%m/%Y")
                
                st.dataframe(
                    df_mostrar,
                    use_container_width=True,
                    hide_index=True
                )
                
                # Suma total
                st.markdown("---")
                suma_total = df_filtrado["Gastos"].sum()
                col1, col2, col3 = st.columns(3)
                with col1:
                    st.metric("Suma Total", f"€ {suma_total:,.2f}")
                with col2:
                    st.metric("Número de Registros", len(df_filtrado))
                with col3:
                    if len(df_filtrado) > 0:
                        promedio = suma_total / len(df_filtrado)
                        st.metric("Promedio", f"€ {promedio:,.2f}")
                
                # Botones de descarga
                st.markdown("---")
                st.markdown("**⬇️ Descargar Datos**")
                
                col1, col2 = st.columns(2)
                
                with col1:
                    # Descarga Excel
                    with open(EXCEL_FILE, "rb") as file:
                        st.download_button(
                            label="📥 Descargar Excel Completo",
                            data=file,
                            file_name=f"seguimiento_presupuesto_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True
                        )
                
                with col2:
                    # Descarga CSV
                    csv_data = exportar_csv(EXCEL_FILE)
                    st.download_button(
                        label="📥 Descargar como CSV",
                        data=csv_data,
                        file_name=f"seguimiento_presupuesto_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
                        mime="text/csv",
                        use_container_width=True
                    )
        
        except Exception as e:
            st.error(f"Error al cargar registros: {str(e)}")
    
    # ====================================================================
    # TAB 4: CORREO
    # ====================================================================
    with tab4:
        st.markdown("### 📧 Envío por Correo")
        st.markdown("---")
        
        st.info(
            "📧 **Envía automáticamente el archivo Excel por correo electrónico**\n\n"
            "Para usar esta función, necesitas configurar tus credenciales de Gmail "
            "en `.streamlit/secrets.toml`"
        )
        
        # Expandir para mostrar instrucciones de configuración
        with st.expander("📖 ¿Cómo configurar Gmail?", expanded=False):
            st.markdown("""
            ### Pasos para configurar Gmail:
            
            1. **Ir a Google Account:**
               - Visita: https://myaccount.google.com
               - Inicia sesión con tu cuenta de Gmail
            
            2. **Activar verificación en dos pasos:**
               - En el lado izquierdo, ve a "Seguridad"
               - Busca "Verificación en dos pasos" y actívala
            
            3. **Generar contraseña de aplicación:**
               - Vuelve a "Seguridad"
               - Busca "Contraseñas de aplicaciones"
               - Selecciona: App = Mail, Device = Windows/Mac/Linux
               - Se te generará una contraseña de 16 caracteres
            
            4. **Guardar credenciales:**
               - Crea/edita el archivo `.streamlit/secrets.toml`
               - Añade:
               ```
               EMAIL_USER = "tu_email@gmail.com"
               EMAIL_PASSWORD = "xxxx xxxx xxxx xxxx"
               EMAIL_DESTINO = "destino@ejemplo.com"
               ```
            
            5. **Guardar archivo y reiniciar:**
               - Guarda los cambios
               - Reinicia la aplicación
            """)
        
        st.markdown("---")
        
        # Formulario para envío de correo
        with st.form(key="formulario_correo"):
            st.markdown("**Configurar envío de correo:**")
            
            email_destino = st.text_input(
                "Correo Destinatario",
                placeholder="Ej: info@empresa.com",
                help="Email donde se enviará el archivo"
            )
            
            asunto = st.text_input(
                "Asunto del Correo",
                value="Seguimiento de Presupuesto - Obra",
                help="Asunto del correo electrónico"
            )
            
            mensaje = st.text_area(
                "Mensaje (Opcional)",
                placeholder="Añade un mensaje personalizado...",
                height=100,
                help="Mensaje que acompañará al archivo"
            )
            
            st.markdown("---")
            col1, col2 = st.columns(2)
            
            with col1:
                test_button = st.form_submit_button(
                    label="🧪 Probar Conexión",
                    use_container_width=True
                )
            
            with col2:
                send_button = st.form_submit_button(
                    label="📤 Enviar Excel por Correo",
                    use_container_width=True
                )
        
        # Procesar prueba de conexión
        if test_button:
            st.info("🔍 Probando credenciales de Gmail...")
            if validar_credenciales_gmail():
                st.success("✅ Credenciales válidas. ¡Todo está configurado correctamente!")
            else:
                st.error(
                    "❌ Error en las credenciales. Verifica que:" 
                    "\n- EMAIL_USER está correcto"
                    "\n- EMAIL_PASSWORD es una contraseña de aplicación (16 caracteres)"
                    "\n- La verificación en dos pasos está activada"
                )
        
        # Procesar envío
        if send_button:
            if not email_destino or "@" not in email_destino:
                st.error("❌ Por favor, ingresa un correo válido")
            else:
                with st.spinner("📤 Enviando correo..."):
                    try:
                        resultado = enviar_excel_por_correo(
                            archivo_excel=str(EXCEL_FILE),
                            email_destino=email_destino,
                            asunto=asunto,
                            mensaje=mensaje
                        )
                        
                        if resultado:
                            st.success(f"✅ Correo enviado exitosamente a {email_destino}")
                        else:
                            st.error("❌ Error al enviar el correo. Verifica las credenciales.")
                    
                    except Exception as e:
                        st.error(f"❌ Error: {str(e)}")
    
    # ====================================================================
    # TAB 5: AYUDA
    # ====================================================================
    with tab5:
        st.markdown("### ℹ️ Centro de Ayuda")
        st.markdown("---")
        
        # Preguntas frecuentes
        with st.expander("❓ ¿Cómo uso la aplicación?", expanded=True):
            st.markdown("""
            ### Pasos básicos:
            
            1. **Crear un registro:**
               - Ve a la pestaña "Nuevo Registro"
               - Completa todos los campos obligatorios
               - Opcionalmente, sube fotos del albarán
               - Haz clic en "Guardar Albarán"
            
            2. **Ver registros:**
               - Ve a la pestaña "Ver Registros"
               - Los datos se mostrarán en una tabla
               - Puedes filtrar por trabajador o partida
            
            3. **Descargar datos:**
               - En "Ver Registros" encontrarás botones para descargar
               - Formatos disponibles: Excel y CSV
            
            4. **Enviar por correo:**
               - Ve a la pestaña "Correo"
               - Configura Gmail siguiendo las instrucciones
               - Ingresa el email destinatario y envía
            """)
        
        with st.expander("❓ ¿Dónde se guardan los datos?"):
            st.markdown("""
            Los datos se guardan automáticamente en:
            
            - **Archivo principal:** `data/seguimiento_presupuesto.xlsx`
            - **Imágenes:** `uploads/` (con nombre de albarán + timestamp)
            - **Local:** Se guardan en tu computadora o servidor de Streamlit Cloud
            
            ℹ️ El archivo Excel se crea automáticamente la primera vez que guardas un registro.
            """)
        
        with st.expander("❓ ¿Cómo valida la aplicación los datos?"):
            st.markdown("""
            La aplicación valida automáticamente:
            
            ✅ **Campos obligatorios:**
               - Número de albarán (no vacío)
               - Trabajador (no vacío)
               - Partida presupuestaria (no vacío)
            
            ✅ **Validación de gasto:**
               - Debe ser un número (puede tener decimales)
               - Debe ser mayor a 0 €
            
            ✅ **Validación de correo:**
               - Debe contener @
               - Debe ser un formato válido
            
            Si algún campo no cumple, verás un mensaje de error ❌
            """)
        
        with st.expander("❓ ¿Cómo configuro la app en Streamlit Cloud?"):
            st.markdown("""
            ### Pasos para desplegar:
            
            1. **Subir a GitHub:**
               - Crea un repositorio en GitHub
               - Sube todos los archivos
            
            2. **Conectar Streamlit Cloud:**
               - Ve a https://streamlit.io/cloud
               - Haz clic en "New App"
               - Selecciona tu repositorio de GitHub
               - Elige la rama y archivo principal (app.py)
            
            3. **Agregar credenciales:**
               - En la app de Streamlit Cloud: Settings → Secrets
               - Copia el contenido de `.streamlit/secrets.toml`
               - Pega y guarda
            
            4. **¡Listo!**
               - La app estará disponible en tu URL de Streamlit Cloud
               - Los datos se guardarán en la nube
            
            ⚠️ **Nota:** En Streamlit Cloud, los archivos se resetean con cada despliegue.
            Para almacenamiento permanente, considera usar:
            - Google Drive
            - AWS S3
            - Base de datos (MongoDB, PostgreSQL, etc.)
            """)
        
        with st.expander("❓ ¿Cómo cambio las partidas presupuestarias?"):
            st.markdown("""
            Las partidas están definidas en el archivo `utils/excel_manager.py`
            
            Para cambiarlas:
            1. Abre `utils/excel_manager.py`
            2. Busca la función `obtener_partidas()`
            3. Modifica la lista de partidas según necesites
            4. Guarda y reinicia la app
            
            Ejemplo:
            ```python
            def obtener_partidas():
                return [
                    "Albañilería",
                    "Fontanería",
                    "Electricidad",
                    # Añade más aquí...
                ]
            ```
            """)
        
        with st.expander("❓ ¿Cómo manejo los errores?"):
            st.markdown("""
            ### Errores comunes:
            
            **❌ "No se puede guardar el albarán"**
            - Verifica que todos los campos obligatorios estén completos
            - Intenta nuevamente
            
            **❌ "Error al enviar correo"**
            - Verifica las credenciales en `.streamlit/secrets.toml`
            - Asegúrate de usar una contraseña de aplicación (no tu contraseña de Gmail)
            - Prueba primero con el botón "Probar Conexión"
            
            **❌ "No aparecen los datos"**
            - Recarga la página (F5)
            - Verifica que hayas guardado al menos un registro
            
            **❌ "Las imágenes no se guardan"**
            - Verifica que la carpeta `uploads/` exista
            - Intenta con un archivo más pequeño
            - Formatos soportados: JPG, PNG, GIF
            """)
        
        st.markdown("---")
        st.markdown("""
        ### 📧 Soporte
        
        Si encuentras problemas o tienes sugerencias:
        - Revisa la documentación en el `README.md`
        - Consulta la guía técnica en `STRUCTURE.md`
        - Contacta al administrador de la aplicación
        
        ### 📝 Versión
        - **Aplicación:** Seguimiento de Obra v1.0
        - **Framework:** Streamlit 1.28+
        - **Python:** 3.11+
        """)

if __name__ == "__main__":
    main()
