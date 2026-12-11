<div align="center">

# ⚡ OVD-AUTOMATION v4.0

### Autonomous End-to-End ETL, Low-RAM OOXML Engine & Cloud Sync Suite
**Sistema Autónomo de Extracción, Depuración, Geocodificación y Sincronización Cloud con Google Drive & Looker Studio**

<p>
  <a href="https://github.com/Try2Fun">
    <img src="https://img.shields.io/badge/AUTHOR-TRY2FUN-0ea5e9?style=for-the-badge&logo=github&logoColor=white" alt="Author Try2Fun" />
  </a>
  <img src="https://img.shields.io/badge/NODE.JS-12%20--%2024-339933?style=for-the-badge&logo=nodedotjs&logoColor=white" alt="Node.js 12-24" />
  <img src="https://img.shields.io/badge/LAUNCHERS-C%23%20.NET%204.0-512BD4?style=for-the-badge&logo=dotnet&logoColor=white" alt="C# .NET 4.0" />
  <img src="https://img.shields.io/badge/LICENSE-MIT-22c55e?style=for-the-badge" alt="MIT License" />
  <br />
  <img src="https://img.shields.io/badge/RAM%20ENGINE-~40%20MB%20OOXML-dc2626?style=for-the-badge" alt="Low RAM OOXML Engine" />
  <img src="https://img.shields.io/badge/CLOUD-GOOGLE%20DRIVE%20%2B%20LOOKER%20STUDIO-f59e0b?style=for-the-badge&logo=googledrive&logoColor=white" alt="Google Drive + Looker Studio" />
  <img src="https://img.shields.io/badge/PLATFORM-WIN%207--11%20(x86%20%7C%20x64)-64748b?style=for-the-badge" alt="Windows 7-11 x86 x64" />
</p>

> *"Un solo clic para transformar horas de depuración manual en Excel en un flujo ETL autónomo, seguro y capaz de correr hasta en PCs de oficina de 2 GB de RAM con Windows 8."*

<p>
  <a href="#-para-qué-sirve-y-qué-problema-resuelve">📖 ¿Para qué sirve?</a> •
  <a href="#%EF%B8%8F-cómo-funciona-la-cadena-etl-autónoma">⚙️ ¿Cómo funciona?</a> •
  <a href="#-ingeniería-clave-y-optimizaciones">🧠 Ingeniería Clave</a> •
  <a href="#-por-qué-esto-transforma-la-operación">🏢 Impacto Operativo</a> •
  <a href="#-dashboard-interactivo-en-terminal">📊 Dashboard en Terminal</a> •
  <a href="#-inicio-rápido">🚀 Inicio Rápido</a> •
  <a href="#-arquitectura-del-proyecto">📂 Arquitectura</a>
</p>

</div>

---

## 💡 ¿Para qué sirve y qué problema resuelve?

En operaciones institucionales de alto volumen, consolidar reportes diarios suele depender de procesos manuales frágiles y lentos:

- 📥 **Descargas manuales repetitivas** desde portales web y formularios de Google con decenas de columnas dispersas (hasta 64 columnas salteadas).
- 🧹 **Errores humanos de limpieza:** nombres truncados, acentos inconsistentes, fechas convertidas a números por Excel (`"23 de Enero"` → `46045`) y filas desalineadas por saltos de línea.
- 💥 **Colapso de memoria en PCs de oficina:** Abrir y actualizar libros `.xlsx` maestros de **+120.000 filas** con librerías tradicionales (`ExcelJS` DOM) consume más de **2.4 GB de RAM**, provocando errores fatales (`JavaScript heap out of memory`) en computadoras de gama baja (2–8 GB de RAM con Windows 8).
- ⏳ **Sincronización manual múltiple:** Copiar y pegar registros en 6 hojas distintas de Google Sheets y editar manualmente la *"Fecha de Corte"* en 3 dashboards de Looker Studio todos los días.

### 🎯 La Solución: OVD-AUTOMATION v4.0

**OVD-AUTOMATION v4.0** unifica toda la tubería de datos en **un solo botón ejecutable portable (`ACTUALIZAR TODO`)** que:
1. **Extrae automáticamente** los reportes diarios del portal de origen y las respuestas del formulario desde Google Drive.
2. **Depura, normaliza y georreferencia** cada registro aplicando reglas de calidad, correlativos con fórmulas dinámicas (`=E(n-1)+1`, `SUM(V+W)`) y control estricto de fecha de corte.
3. **Actualiza bases Excel masivas con ~40 MB de RAM** mediante un motor binario OOXML propio (sin cargar millones de objetos en memoria).
4. **Sincroniza en paralelo 6 bases de Google Sheets** vía Google Apps Script con deduplicación inteligente por ID y marca temporal exacta al segundo, alimentando dashboards de **Looker Studio** que actualizan su *Fecha de Corte* automáticamente.

---

## ⚙️ ¿Cómo funciona? (La Cadena ETL Autónoma)

```text
[ PORTAL WEB DE ORIGEN ]              [ GOOGLE FORMS / SHEETS ]
          │                                       │
          ▼ (Descarga HTTPS con corte diario)     ▼ (Descarga vía Puente Cloud)
┌──────────────────────────────────────────────────────────────────────┐
│  [1] BOTÓN MAESTRO PORTABLE (MasterLauncher.cs — Win 7/8/8.1/10/11)  │
│      • Detecta arquitectura 32-bit (x86) o 64-bit (x64)              │
│      • Traductor nativo de colores ANSI para consola de Windows 8    │
└──────────────────────────────────┬───────────────────────────────────┘
                                   │
           ┌───────────────────────┴───────────────────────┐
           ▼                                               ▼
┌──────────────────────────────┐        ┌──────────────────────────────────┐
│  [2A] FUSIONADOR PARROQUIAS  │        │  [2B] DEPURADOR DE ACTIVIDADES   │
│  • Limpieza de textos/acentos│        │  • Unifica 64 cols → 27 campos   │
│  • Geocodificación Lat/Long  │        │  • Protege texto "23 de Enero"   │
│  • Fórmulas =E+1 y auditoría │        │  • Control corte Verde/Amar/Rojo │
└──────────────┬───────────────┘        └────────────────┬─────────────────┘
               │                                         │
               └────────────────────┬────────────────────┘
                                    ▼
┌──────────────────────────────────────────────────────────────────────┐
│  [3] MOTOR OOXML ULTRA-LIGERO (localBaseUpdater.js)                  │
│      • Parchea directamente los XML dentro del .xlsx (~40 MB RAM)    │
│      • Limpia filas fantasma vacías y conserva estilos y fórmulas    │
└──────────────────────────────────┬───────────────────────────────────┘
                                   ▼
┌──────────────────────────────────────────────────────────────────────┐
│  [4] PUENTE CLOUD (Google Apps Script Web App)                       │
│      ├──> Sincroniza 5 Bases de Operaciones + 1 Base de Actividades  │
│      ├──> Deduplicación por ID y timestamp exacto al segundo         │
│      └──> Looker Studio actualiza gráficas y Fecha de Corte solo     │
└──────────────────────────────────────────────────────────────────────┘
```

---

## 🧠 Ingeniería Clave y Optimizaciones

| Desafío Técnico | Enfoque Tradicional | Solución en OVD-AUTOMATION v4.0 |
| :--- | :--- | :--- |
| **Actualización de `.xlsx` (+120k filas)** | Carga DOM completa (~2.400 MB RAM, crash en PCs de 4–8 GB) | **Parcheo binario OOXML sobre `Buffer`** (~40 MB RAM, 8 segundos) |
| **Compatibilidad de Equipos** | Solo Windows 10/11 de 64 bits | **Universal: Windows 7 / 8 / 8.1 / 10 / 11 (32 y 64 bits)** |
| **Consola Clásica de Windows 8** | Códigos ANSI rotos (`←[96;1m`) y emojis ilegibles (`□`) | **Traductor C# en tiempo real** a `ConsoleColor` nativo + fuente `Consolas` |
| **Deduplicación Cloud** | Riesgo de duplicar si el Excel local está atrasado | **Consulta previa del último registro real en Google Drive** antes de subir |
| **Dashboards Looker Studio** | Edición manual diaria de la "Fecha de Corte" | **Tablas dinámicas de 1 fila** conectadas a `MAX(Fecha)` y última hora |
| **Seguridad y Portabilidad** | Rutas absolutas (`.lnk`) y credenciales fijas | **Rutas 100% relativas** + configuración desacoplada vía `.env` y `drive_config.json` |

---

## 🏢 ¿Por qué esto transforma la operación?

- ⚡ **De horas a ~90 segundos:** Reduce el procesamiento completo de dos flujos de datos complejos y la actualización de 6 hojas en la nube a un único doble clic.
- 🖥️ **Rescate de hardware de oficina (Low-RAM Ready):** Diseñado para rendir en computadoras Celeron/Pentium con 2–4 GB de RAM y Windows 8 sin instalar Node.js, Python ni dependencias.
- 🛡️ **Integridad y Auditoría 100% verificable:** Genera reportes con hoja `REVISAR`, detección automática de registros cargados tarde (amarillo) y bloqueo de registros fuera de la fecha de corte (rojo).
- 🔒 **Diseño seguro para publicación:** Cero credenciales, URLs privadas, IDs de hojas o datos reales incluidos en el código fuente.

---

## 📊 Dashboard Interactivo en Terminal

El sistema presenta el progreso en vivo con métricas de auditoría y verificación automática de cuadre:

```text
╔══════════════════════════════════════════════════════════════════════════════╗
║        ACTUALIZADOR MAESTRO OVD v4.0 • EJECUCIÓN AUTOMÁTICA (1 CLIC)         ║
║   1) Fusionador de Parroquias (Origen Web + 5 Bases Google Drive + Excel)    ║
║   2) Depurador de Actividades (Formulario Drive + BD Compilada + Excel)      ║
╚══════════════════════════════════════════════════════════════════════════════╝

  ┌── [ PASO 1 DE 4 ] 🌐 Conexión y Descarga Automática (Corte Ayer) ─────────┐
  │   ✓ 3 Reportes del mes descargados y validados en 1.6s
  │   Progreso: [████████████████████] 100%
  └───────────────────────────────────────────────────────────────────────────┘

  ┌── [ PASO 4 DE 4 ] ☁️  Sincronización Cloud con Google Drive y Excel Local ─┐
  │   ✓ [LOCAL PC] Base Maestra auto-actualizada (~40 MB RAM)
  │   ✓ [5/5] Bases Oficiales en Google Drive verificadas y sincronizadas
  │   ✓ BD ACTIVIDADES COMPILADA actualizada en Drive (0 duplicados)
  └───────────────────────────────────────────────────────────────────────────┘

╔══════════════════════════════════════════════════════════════════════════════╗
║                    RESUMEN FINAL — ACTUALIZADOR MAESTRO OVD                  ║
╠══════════════════════════════════════════════════════════════════════════════╣
║  • Módulo 1 (Parroquias + 5 Bases Drive) : COMPLETADO OK                     ║
║  • Módulo 2 (Actividades + Base Drive)   : COMPLETADO OK                     ║
║  • Tiempo total de operación             : 87,4 segundos                     ║
╚══════════════════════════════════════════════════════════════════════════════╝
```

---

## 🚀 Inicio Rápido

### Requisitos de Desarrollo / Compilación
- Node.js 12+ (compatible hasta Node.js 24)
- .NET Framework 4.x (`csc.exe`, incluido de fábrica en Windows) para compilar los lanzadores `.exe`

### Instalación y Configuración Local

> ⚠️ **Nota de Seguridad:** Este repositorio está sanitizado. Ninguna credencial, URL privada, ID de Google Sheets ni base de datos real está incluida.

```bash
# 1. Clonar el repositorio
git clone https://github.com/Try2Fun/ovd-automation-v4.git
cd ovd-automation-v4

# 2. Configurar variables de entorno y Google Drive localmente
cp .env.example .env
cp drive_config.example.json drive_config.json

# 3. Instalar dependencias de cada módulo
cd parroquias-fusionador && npm install
cd ../actividades-depurador && npm install
```

### Despliegue del Puente Google Drive
1. Abre [Google Apps Script](https://script.google.com/) y crea un nuevo proyecto.
2. Copia el contenido de `google-apps-script/bridge_drive_sync.gs` y coloca los IDs de tus hojas en `BASES_OVD`.
3. Haz clic en **Implementar → Nueva implementación → Aplicación web** y pega la URL generada en tu `drive_config.json` local.

---

## 📂 Arquitectura del Proyecto

```text
ovd-automation-v4/
├── parroquias-fusionador/      # Módulo 1: ETL de Operaciones y Parroquias
│   ├── cli.js                  # Orquestador interactivo de 4 pasos en consola
│   ├── sinadroSync.js          # Cliente HTTPS con manejo de cookies y corte diario
│   ├── baseInfo.js             # Lector streaming de bases Excel masivas
│   ├── core.js                 # Motor de limpieza, normalización y geocodificación
│   ├── localBaseUpdater.js     # Parcheador binario OOXML de ultra bajo consumo RAM
│   ├── driveSync.js            # Sincronización paralela con 5 hojas de Google Drive
│   ├── compat.js               # Capa universal (fetch, fs.rmSync, formato es-VE)
│   └── dict.example.json       # Diccionario de ejemplo de normalización
├── actividades-depurador/      # Módulo 2: ETL de Actividades de Prevención
│   ├── cli.js                  # Orquestador de 4 pasos con descarga desde Drive
│   ├── core.js                 # Consolidador de 64 columnas salteadas → 27 campos
│   ├── writer.js               # Generador de Excel con formato, colores y auditoría
│   ├── localBaseUpdater.js     # Parcheador binario OOXML para BD Compilada
│   ├── driveSync.js            # Descarga automática + sync deduplicado en Drive
│   └── compat.js               # Capa de compatibilidad universal Win 7–11
├── launchers/                  # Lanzadores C# (.NET 4.0) portables sin instalación
│   ├── MasterLauncher.cs       # Botón único maestro (ejecuta Módulo 1 → Módulo 2)
│   ├── ParroquiasLauncher.cs   # Lanzador individual del Módulo 1
│   └── ActividadesLauncher.cs  # Lanzador individual del Módulo 2
├── google-apps-script/         # Puente serverless en Google Apps Script
│   └── bridge_drive_sync.gs    # Endpoints GET/POST para sync y lectura segura
├── .env.example                # Plantilla de variables de entorno
├── drive_config.example.json   # Plantilla de configuración de hojas Drive
├── .gitignore                  # Bloqueo estricto de .xlsx, .env, .exe y secretos
└── LICENSE                     # Licencia MIT
```

---

## 👨‍💻 Autor y Contribución

Desarrollado con enfoque en ingeniería de automatización, eficiencia de memoria y resiliencia operativa por **[Try2Fun](https://github.com/Try2Fun)**.

¿Preguntas, mejoras o sugerencias? Los issues y pull requests son bienvenidos.

> *"Automate the repetitive, optimize for real-world hardware, and never trust manual copy-paste."*
