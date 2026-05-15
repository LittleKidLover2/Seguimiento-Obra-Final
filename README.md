# 📊 Seguimiento de Obra - Aplicación de Gestión de Presupuestos

[![Streamlit App](https://static.streamlit.io/badges/streamlit_badge_black_white.svg)](https://streamlit.io/cloud)

## Descripción

**Seguimiento de Obra** es una aplicación web profesional desarrollada con **Python y Streamlit** para el seguimiento integral de presupuestos de obra. Permite gestionar albaranes, registrar gastos, generar reportes y enviar información por correo electrónico.

### Características Principales

✅ **Gestión de Albaranes**
- Registro completo de datos del albarán
- Soporte para múltiples trabajadores
- Asociación a partidas presupuestarias
- Subida de fotos/documentos

✅ **Seguimiento de Gastos**
- Registro automático en Excel
- Cálculo de totales y promedios
- Gráficos interactivos
- Filtrado por trabajador y partida

✅ **Reportes y Exportación**
- Descarga en Excel y CSV
- Dashboard con métricas en tiempo real
- Visualización de evolución de gastos

✅ **Comunicación**
- Envío automático de reportes por correo
- Configuración segura de credenciales
- Validación de direcciones de correo

✅ **Interfaz Moderna**
- Responsive para móvil, tablet y desktop
- Diseño intuitivo y profesional
- Validaciones en tiempo real
- Mensajes visuales claros

---

## Requisitos Previos

- **Python 3.11+**
- **pip** (gestor de paquetes de Python)
- **Git** (para clonar el repositorio)
- **Cuenta de Gmail** (opcional, para envío de correos)

---

## Instalación Local

### 1. Clonar el Repositorio

```bash
git clone https://github.com/LittleKidLover2/Seguimiento-Obra-Final.git
cd Seguimiento-Obra-Final
```

### 2. Crear Entorno Virtual

**En Windows:**
```bash
python -m venv venv
venv\Scripts\activate
```

**En macOS/Linux:**
```bash
python3 -m venv venv
source venv/bin/activate
```

### 3. Instalar Dependencias

```bash
pip install -r requirements.txt
```

### 4. Ejecutar la Aplicación

```bash
streamlit run app.py
```

**Acceso:** Abre tu navegador en `http://localhost:8501`

---

## Configuración de Gmail (Opcional pero Recomendado)

Para habilitar el envío automático de correos, sigue estos pasos:

### Paso 1: Activar Verificación en Dos Pasos

1. Ve a [Google Account](https://myaccount.google.com)
2. Inicia sesión con tu cuenta de Gmail
3. En el lado izquierdo, ve a **Seguridad**
4. Busca **"Verificación en dos pasos"** y actívala
5. Sigue las instrucciones de Google

### Paso 2: Generar Contraseña de Aplicación

1. Ve nuevamente a [Google Account](https://myaccount.google.com)
2. Ve a **Seguridad**
3. Busca **"Contraseñas de aplicaciones"**
4. Selecciona:
   - **App**: Mail
   - **Device**: Windows/Mac/Linux (según tu sistema)
5. Google generará una contraseña de **16 caracteres**
6. **Copia esta contraseña** (sin espacios)

### Paso 3: Guardar Credenciales

1. En la raíz del proyecto, crea o edita `.streamlit/secrets.toml`
2. Añade:

```toml
# Configuración de Gmail
EMAIL_USER = "tu_email@gmail.com"
EMAIL_PASSWORD = "xxxx xxxx xxxx xxxx"  # Contraseña de 16 caracteres
EMAIL_DESTINO = "destino@ejemplo.com"
```

3. **Guarda el archivo**
4. Reinicia la aplicación

### Paso 4: Probar la Conexión

1. Abre la aplicación en la navegador
2. Ve a la pestaña **"📧 Correo"**
3. Haz clic en **"Probar Conexión"**
4. Si todo está correcto, verás un mensaje de éxito ✅

---

## Uso de la Aplicación

### 📝 Crear un Nuevo Albarán

1. Ve a la pestaña **"➕ Nuevo Registro"**
2. Completa los campos:
   - **Número de Albarán**: Identificador único (obligatorio)
   - **Fecha**: Selecciona la fecha (obligatorio)
   - **Trabajador**: Nombre de quien realiza el trabajo (obligatorio)
   - **Partida**: Selecciona la categoría de gasto (obligatorio)
   - **Gasto**: Cantidad en euros (obligatorio, > 0)
   - **Comentarios**: Detalles adicionales
   - **Fotos**: Sube imágenes del albarán (opcional)
3. Haz clic en **"✅ Guardar Albarán"**
4. Verás un mensaje de confirmación ✅

### 📊 Ver Dashboard

1. Ve a la pestaña **"📊 Dashboard"**
2. Verás:
   - 4 métricas principales (Gasto total, Albaranes, Promedio, Trabajadores)
   - Gráfico de gastos por partida
   - Gráfico de evolución acumulada de gastos

### 📋 Ver Registros

1. Ve a la pestaña **"📋 Ver Registros"**
2. Puedes:
   - Filtrar por trabajador
   - Filtrar por partida presupuestaria
   - Ver la suma total de gastos
   - Descargar en Excel o CSV

### 📧 Enviar por Correo

1. Ve a la pestaña **"📧 Correo"**
2. Ingresa:
   - **Correo Destinatario**: Email donde enviar
   - **Asunto**: Tema del correo
   - **Mensaje**: Contenido adicional (opcional)
3. Haz clic en **"📤 Enviar Excel por Correo"**
4. Espera a que se envíe ✅

---

## Estructura del Proyecto

```
Seguimiento-Obra-Final/
│
├── app.py                          # Aplicación principal de Streamlit
├── requirements.txt                # Dependencias del proyecto
├── README.md                       # Este archivo
├── .gitignore                      # Archivos ignorados por Git
│
├── utils/
│   ├── excel_manager.py            # Gestión de archivos Excel
│   └── email_sender.py             # Envío de correos por SMTP
│
├── .streamlit/
│   ├── config.toml                 # Configuración visual de Streamlit
│   └── secrets.toml                # Credenciales (NO compartir)
│
├── data/                           # Carpeta de datos (se crea automáticamente)
│   └── seguimiento_presupuesto.xlsx # Base de datos principal
│
├── uploads/                        # Carpeta de imágenes subidas
│   └── ALB-001_20240115_120000_foto.jpg
│
└── assets/                         # Recursos estáticos
    └── logo.png                    # Logo de la empresa
```

---

## Despliegue en Streamlit Cloud

### Paso 1: Subir a GitHub

1. Si aún no has hecho push, sigue estos pasos:

```bash
git add .
git commit -m "Initial commit: Complete budget tracking application"
git push origin main
```

### Paso 2: Conectar en Streamlit Cloud

1. Ve a [Streamlit Cloud](https://streamlit.io/cloud)
2. Haz clic en **"New App"**
3. Selecciona tu repositorio: `LittleKidLover2/Seguimiento-Obra-Final`
4. Selecciona la rama: `main`
5. Archivo principal: `app.py`
6. Haz clic en **"Deploy"**

### Paso 3: Agregar Secretos (Credenciales)

1. Una vez desplegada, haz clic en **"Settings"** (arriba a la derecha)
2. Ve a **"Secrets"**
3. Copia el contenido de `.streamlit/secrets.toml` local
4. Pégalo en el campo de secrets
5. Guarda los cambios
6. La app se reiniciará automáticamente

### ⚠️ Importante: Almacenamiento de Datos

En Streamlit Cloud, **los archivos se pierden después de cada despliegue**. Para almacenamiento permanente, considera:

- **Google Drive**: Integración sencilla
- **AWS S3**: Para empresas
- **Base de datos**: PostgreSQL, MongoDB, Firebase

---

## Troubleshooting (Solución de Problemas)

### ❌ Error: "No se puede crear el Excel"

**Solución:**
- Verifica que tengas permisos de escritura en la carpeta del proyecto
- Intenta ejecutar como administrador
- Reinicia la aplicación

### ❌ Error: "No aparecen los datos guardados"

**Solución:**
- Recarga la página en el navegador (F5)
- Verifica que el archivo `data/seguimiento_presupuesto.xlsx` exista
- Intenta crear un nuevo registro

### ❌ Error: "No se puede enviar correo"

**Solución:**
- Verifica que hayas activado la verificación en dos pasos en Gmail
- Verifica que uses una **contraseña de aplicación** (16 caracteres), no tu contraseña de Gmail
- Comprueba que el correo destinatario sea válido
- Usa el botón **"Probar Conexión"** para validar las credenciales
- Si aún no funciona:
  - Ve a [Security Checkup](https://myaccount.google.com/security-checkup)
  - Verifica que "Aplicaciones menos seguras" no esté bloqueado

### ❌ Error: "Módulo no encontrado"

**Solución:**
```bash
# Asegúrate de que el entorno virtual esté activado
venv\Scripts\activate  # Windows
source venv/bin/activate  # macOS/Linux

# Reinstala las dependencias
pip install -r requirements.txt
```

### ❌ Las imágenes no se guardan

**Solución:**
- Verifica que la carpeta `uploads/` exista
- Intenta con un archivo más pequeño
- Formatos soportados: JPG, PNG, GIF

---

## Personalización

### Cambiar Partidas Presupuestarias

1. Abre `utils/excel_manager.py`
2. Busca la variable `PARTIDAS_PRESUPUESTARIAS`
3. Modifica la lista según necesites:

```python
PARTIDAS_PRESUPUESTARIAS = [
    "Tu Partida 1",
    "Tu Partida 2",
    "Tu Partida 3",
    # ...
]
```

4. Guarda y reinicia la app

### Cambiar Colores y Diseño

1. Abre `.streamlit/config.toml`
2. Modifica los colores según necesites
3. Reinicia la aplicación

### Agregar tu Logo

1. Coloca tu logo en `assets/logo.png`
2. La app lo cargará automáticamente en el encabezado

---

## Seguridad

### 🔒 Protección de Datos

✅ **Credenciales Seguras:**
- Se almacenan en `.streamlit/secrets.toml`
- Se ignoran en Git (ver `.gitignore`)
- En producción: Streamlit Cloud Secrets

✅ **Validación de Datos:**
- Todos los campos se validan antes de guardar
- Prevención de inyección SQL
- Sanitización de nombres de archivo

✅ **Privacidad:**
- Los datos se guardan localmente (o en tu servidor)
- No se comparten con terceros
- El correo es enviado directamente desde tu cuenta de Gmail

### ⚠️ Recomendaciones

1. **Nunca compartas** `.streamlit/secrets.toml`
2. **Usa contraseñas de aplicación**, no tu contraseña de Gmail
3. **Activa la verificación en dos pasos** en tu cuenta de Google
4. **Realiza backups regulares** de tus datos

---

## Librerías Utilizadas

| Librería | Versión | Propósito |
|----------|---------|----------|
| streamlit | 1.28.1 | Framework web |
| pandas | 2.1.3 | Manipulación de datos |
| openpyxl | 3.11.0 | Gestión de archivos Excel |
| plotly | 5.18.0 | Gráficos interactivos |
| python-dateutil | 2.8.2 | Manejo de fechas |
| pytz | 2023.3 | Zonas horarias |

---

## Contribución

Si deseas contribuir al proyecto:

1. Haz un fork del repositorio
2. Crea una rama para tu feature (`git checkout -b feature/AmazingFeature`)
3. Commit tus cambios (`git commit -m 'Add some AmazingFeature'`)
4. Push a la rama (`git push origin feature/AmazingFeature`)
5. Abre un Pull Request

---

## Licencia

Este proyecto está bajo la licencia **MIT**. Ver `LICENSE` para más detalles.

---

## Autor

**LittleKidLover2**
- GitHub: [@LittleKidLover2](https://github.com/LittleKidLover2)
- Repositorio: [Seguimiento-Obra-Final](https://github.com/LittleKidLover2/Seguimiento-Obra-Final)

---

## Soporte

¿Necesitas ayuda? Consulta:

📚 **Documentación:**
- README.md (este archivo)
- STRUCTURE.md (guía técnica)
- Pestaña "ℹ️ Ayuda" dentro de la aplicación

💬 **Problemas:**
- Abre un Issue en GitHub
- Contacta al administrador del proyecto

---

## Roadmap (Próximas Mejoras)

- [ ] Base de datos en la nube (Firebase, PostgreSQL)
- [ ] Integración con Google Drive para almacenamiento de imágenes
- [ ] Generación de reportes en PDF
- [ ] Autenticación de usuarios
- [ ] Historial de cambios y auditoría
- [ ] Notificaciones por correo automáticas
- [ ] Aplicación móvil nativa

---

## Changelog

### v1.0 (2024-01-15)
- ✅ Versión inicial
- ✅ Todas las funcionalidades básicas implementadas
- ✅ Interfaz responsive
- ✅ Envío por correo funcional

---

**Última actualización:** 15 de enero de 2024

⭐ Si te resulta útil, ¡no olvides dejar una estrella en GitHub!
