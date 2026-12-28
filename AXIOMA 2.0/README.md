# 📦 AXIOMA 2.0 Enterprise Suite

**Motor Unificado de Liquidación, Web Novedades y Despacho Automatizado BonusEngine**  
*NovaCore BPO*

---

## 🏗️ Arquitectura de Fusión (El "Hijo" de los 3 Proyectos)

AXIOMA 2.0 fusiona de forma nativa e independiente:
1. **A.X.I.O.M.A Core**:
   * Motor de reglas (`reglas_manager.py`), prorrateo por días de corte, escalas no lineales (ausentismos 1 a 30 días) y catálogo maestro de KPIs.
   * Generación y despacho oficial de los 4 paquetes BonusEngine (`01-Estructura`, `02-Programas`, `03-Hierarchy`, `04-Kpi Agentes`).
2. **Web Novedades**:
   * Gestión colaborativa de nómina por roles (Admin BMS, OM, ACM, TL, Agente).
   * Consumo y sincronización de nómina activa desde el endpoint `http://127.0.0.1:8000/`.
   * Ingesta y registro de novedades de corte (días trabajados, ausentismos, incapacidades).
3. **Proyecto BonusEngine**:
   * Dashboard interactivo y simulador de bonos en vivo.
   * Matriz omnisciente por agente: lectura de scores brutos de Querys o Plantilla 4 cruzados contra el catálogo de KPIs asignado.

---

## 🚀 Inicio Rápido Local

Para iniciar la aplicación en tu entorno local:
1. Haz doble clic en `Iniciar_AXIOMA_2.0.bat`.
2. Se abrirá automáticamente en tu navegador: `http://127.0.0.1:8000`.

---

## 📁 Estructura del Proyecto

```text
AXIOMA_2.0/
├── backend/
│   ├── app.py                  # API FastAPI unificada
│   ├── config.py               # Configuración de rutas y variables
│   ├── lector_fuentes.py       # Lector universal (Plantilla 4, Excel PB, Query SQL)
│   ├── motor_cruce_360.py      # Cruce omnisciente Agente + Reglas + Scores
│   ├── motor_novedades.py      # Roster y consumo de nómina en vivo
│   ├── reglas_axioma.py        # Catálogo maestro de KPIs, umbrales y modificadores
│   ├── despacho_BonusEngine.py    # Generador y despachador de Exports 01-04
│   └── ia_asistente.py         # Asistente de IA local con Ollama y auditoría preventiva
├── frontend/
│   ├── static/
│   │   ├── css/styles.css      # Estilos corporativos NC
│   │   └── js/app.js           # Lógica interactiva del cliente
│   └── templates/
│       └── index.html          # Interfaz web unificada
├── data/                       # Almacenamiento local aislado
│   ├── agentes_cargados.json   # Roster de nómina activa
│   ├── database_modelos.json   # Modelos de campañas de bonos
│   └── catalogo_maestro_kpis.json
├── Iniciar_AXIOMA_2.0.bat       # Lanzador en 1 clic
└── README.md
```

---

## 🔄 Flujo del Cruce Inteligente (Query ➔ Ficha 360 Agente)

1. **Ingesta**: Puedes arrastrar un archivo `.xlsx` o `.txt` de Plantilla 4, o simplemente pegar el resultado de tu Query SQL (Ctrl+V).
2. **Reconocimiento del Agente**: Por `CcmsID` o `IDBMS`, el sistema ubica al agente en Web Novedades (campaña, supervisor, días trabajados).
3. **Mapeo de KPIs**: AXIOMA sabe qué catálogo exacto de KPIs aplica a ese agente (Gateway, Umbral Core, Modificadores, Ventas).
4. **Liquidación y Auditoría**: Visualiza en pantalla la ficha completa y genera los 4 archivos oficiales para el cargue masivo.
