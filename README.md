# Excel Recovery Toolkit

Herramienta de escritorio (PySide6) para analizar, desbloquear y auditar archivos Excel `.xlsm` / `.xlsx` protegidos — sin necesidad de conocer la contraseña original.

---

## Tabla de contenidos

1. [¿Qué hace este toolkit?](#qué-hace-este-toolkit)
2. [Estructura interna de un `.xlsm`](#estructura-interna-de-un-xlsm)
3. [Los tres niveles de seguridad](#los-tres-niveles-de-seguridad)
4. [Pipeline completo de desbloqueo](#pipeline-completo-de-desbloqueo)
   - [Fase 1 — Análisis del binario VBA](#fase-1--análisis-del-binario-vba)
   - [Fase 2 — Extracción de credenciales del formulario](#fase-2--extracción-de-credenciales-del-formulario)
   - [Fase 3 — Desbloqueo de hojas protegidas](#fase-3--desbloqueo-de-hojas-protegidas)
   - [Fase 4 — Desbloqueo del proyecto VBA](#fase-4--desbloqueo-del-proyecto-vba)
5. [Por qué "poner ceros" corrompe el proyecto](#por-qué-poner-ceros-corrompe-el-proyecto)
6. [La técnica que funciona: invalidar las claves](#la-técnica-que-funciona-invalidar-las-claves)
7. [Instalación y uso](#instalación-y-uso)
8. [Estructura del proyecto](#estructura-del-proyecto)
9. [Limitaciones](#limitaciones)

---

## ¿Qué hace este toolkit?

| Función | Descripción |
|---|---|
| Detectar protecciones | Hoja (`sheetProtection`), libro (`workbookProtection`), VBA (`CMG/DPB/GC`) |
| Extraer credenciales | Usuarios y contraseñas de hojas ocultas, `sharedStrings` y código VBA |
| Crear respaldo automático | Copia con marca de tiempo antes de cualquier modificación |
| Desbloquear hojas | Elimina el elemento XML `<sheetProtection>` de cada hoja |
| Desbloquear proyecto VBA | Invalida las claves `CMG/DPB/GC` en `vbaProject.bin` |
| Generar informe HTML | Reporte descargable con todos los hallazgos y acciones |

---

## Estructura interna de un `.xlsm`

Un archivo `.xlsm` es en realidad un **archivo ZIP** con la siguiente estructura:

```
archivo.xlsm  (ZIP)
│
├── [Content_Types].xml
├── _rels/
│   └── .rels
│
├── docProps/
│   ├── app.xml
│   └── core.xml
│
└── xl/
    ├── workbook.xml          ← nombres y estados de hojas
    ├── sharedStrings.xml     ← strings compartidos (indices a celdas)
    ├── styles.xml
    │
    ├── _rels/
    │   └── workbook.xml.rels ← mapeo rId → archivo XML de hoja
    │
    ├── worksheets/
    │   ├── sheet1.xml        ← datos + sheetProtection (si existe)
    │   ├── sheet2.xml
    │   └── ...
    │
    ├── tables/
    ├── drawings/
    └── vbaProject.bin        ← OLE Compound File con el proyecto VBA
```

> **Nota:** `vbaProject.bin` no es un archivo de texto. Es un contenedor binario **OLE Compound File** (estándar Microsoft) que incluye código comprimido, formularios, propiedades y los metadatos de protección (`CMG/DPB/GC`).

---

## Los tres niveles de seguridad

Un libro `.xlsm` puede tener hasta **tres capas de seguridad independientes** que no se deben confundir:

| Nivel | Ubicación | Qué protege | Técnica de bypass |
|---|---|---|---|
| **Login del sistema** | Celdas en hoja `Configuraciones` | Acceso a la aplicación VBA | Leer `sharedStrings.xml` + XML de la hoja |
| **Protección de hoja** | `xl/worksheets/sheetN.xml` | Edición de celdas | Eliminar `<sheetProtection/>` del XML |
| **Protección VBA** | `xl/vbaProject.bin` | Visualización del código fuente | Invalidar `CMG/DPB/GC` (renombrar primera letra) |

---

## Pipeline completo de desbloqueo

### Fase 1 — Análisis del binario VBA

**Objetivo:** Entender qué hay en `vbaProject.bin` sin abrirlo en Excel.

```
vbaProject.bin  →  leer como bytes  →  decodificar ASCII (errors='replace')
                →  extraer cadenas imprimibles (regex [\x20-\x7E]{5,})
                →  buscar palabras clave de credenciales
```

**Palabras clave buscadas:**

```
password  passwd  user  login  contrase  clave  token  secret
key  auth  smtp  ftp  sql  dsn  odbc  connect  server  database
```

**Fragmentos encontrados en el binario:**

```
frmlogin          → nombre del formulario de login
txtusuario        → campo de texto para usuario
txtContraseña     → campo de texto para contraseña
cmdAceptar_Click  → procedimiento del botón Aceptar
RangoUsuario      → rango de Excel con la tabla de usuarios
codigoLogin       → módulo de autenticación
Workbook_Open     → evento de apertura del libro
abrirSinlogin     → función para saltarse el login
```

> **Interpretación clave:** la referencia a `RangoUsuario` indicó que las credenciales **no estaban hardcodeadas** en el código VBA, sino almacenadas en una tabla dentro de una hoja del libro.

---

### Fase 2 — Extracción de credenciales del formulario

**Objetivo:** Localizar la tabla de usuarios en las hojas ocultas.

#### Paso 2.1 — Leer `workbook.xml`

```xml
<!-- workbook.xml → mapeo de hojas -->
<sheet name="Configuraciones" sheetId="4" state="veryHidden" r:id="rId11"/>
```

La hoja `Configuraciones` estaba marcada como `veryHidden` (no aparece en las pestañas de Excel) y correspondía a `xl/worksheets/sheet11.xml`.

#### Paso 2.2 — Construir el índice de `sharedStrings.xml`

Las celdas con `t="s"` no contienen texto directamente, sino un **índice** a la tabla de strings compartidos:

```xml
<!-- sharedStrings.xml -->
<si><t>Usuario</t></si>       ← índice 135
<si><t>Contraseña</t></si>    ← índice 136
<si><t>Administrador</t></si> ← índice 142
```

```xml
<!-- sheet11.xml → fila 13 (encabezados) -->
<c r="M13" t="s"><v>135</v></c>  → "Usuario"
<c r="N13" t="s"><v>136</v></c>  → "Contraseña"

<!-- sheet11.xml → fila 14 (datos) -->
<c r="M14" t="s"><v>142</v></c>  → "Administrador"
<c r="N14"><v>123</v></c>         → 123  (numérico)
```

#### Paso 2.3 — Resultado

```
┌──────────────────┬────────────┬───────────┐
│ Hoja             │ Usuario    │ Contraseña│
├──────────────────┼────────────┼───────────┤
│ Configuraciones  │Administrador│ 123       │
└──────────────────┴────────────┴───────────┘
```

> **Importante:** esta credencial es el login **interno de la aplicación VBA**, no la contraseña para desproteger hojas ni para abrir el editor VBA.

---

### Fase 3 — Desbloqueo de hojas protegidas

**Objetivo:** Eliminar la protección de edición de las hojas sin conocer la contraseña.

#### ¿Por qué SHA-512 no se puede revertir?

La protección de hoja almacena un **verificador derivado**, no la contraseña original:

```xml
<!-- sheet1.xml — hoja protegida -->
<sheetProtection
    algorithmName="SHA-512"
    hashValue="WI0BCxsAdGng..."
    saltValue="0EtTQz1bhUdC..."
    spinCount="100000"
    sheet="1"
    objects="1"
    scenarios="1"/>
```

SHA-512 con sal y 100 000 iteraciones no es reversible en tiempo razonable.

#### La técnica: eliminar el elemento XML

En lugar de descifrar el hash, se **elimina la etiqueta** completa del XML:

```python
import re, zipfile

def remove_sheet_protection(data: bytes) -> tuple[bytes, int]:
    text = data.decode("utf-8")
    count = len(re.findall(r"<sheetProtection", text))
    text = re.sub(r"<sheetProtection[^/]*/?>", "", text)
    return text.encode("utf-8"), count
```

**Antes:**
```xml
<worksheet>
    <sheetData>...</sheetData>
    <sheetProtection algorithmName="SHA-512" hashValue="..." ... />
</worksheet>
```

**Después:**
```xml
<worksheet>
    <sheetData>...</sheetData>
</worksheet>
```

Excel no encuentra la etiqueta → no aplica protección → hoja editable. ✓

---

### Fase 4 — Desbloqueo del proyecto VBA

**Objetivo:** Poder abrir el editor VBA (Alt+F11) sin introducir contraseña.

#### Estructura de protección en `vbaProject.bin`

Dentro del OLE Compound File existe un stream de texto llamado `PROJECT` que contiene:

```
...
Name="VBAProject"
VersionCompatible32="393222000"
CMG="1210BEAED4B2D4B2D1B7D1B7"
DPB="242688C088CFA5CFA5305BD0A5D05B6AB37D88D00C5074232BB732C4AEB3FDD4D7EC49A3DE1A"
GC="36349AF2BE16D117D117D1"

[Host Extender Info]
...
```

| Campo | Longitud | Función |
|---|---|---|
| `CMG` | 24 chars | Hash XOR de la contraseña (verificador) |
| `DPB` | 76 chars | Clave del proyecto cifrada con la contraseña |
| `GC` | 22 chars | Checksum de validación |

---

## Por qué "poner ceros" corrompe el proyecto

Este fue el error inicial:

```python
# ❌ INCORRECTO — reemplazar con ceros
buf[cmg_pos:cmg_pos+24] = b'0' * 24   # CMG = "000000000000000000000000"
buf[dpb_pos:dpb_pos+76] = b'0' * 76   # DPB = "000000...000000"
buf[gc_pos:gc_pos+22]   = b'0' * 22   # GC  = "0000000000000000000000"
```

**¿Qué pasa internamente cuando Excel carga el proyecto?**

```
1. Lee CMG  → interpreta "000..." como un hash válido
2. Lee DPB  → intenta descifrar la clave del proyecto usando CMG como verificador
3. DPB "000..." se decodifica en una clave de descifrado inválida
4. Excel intenta descomprimir los módulos VBA con esa clave incorrecta
5. Resultado: datos incoherentes → "El proyecto no se puede mostrar" ✗
```

Los tres campos son **interdependientes**. Poner ceros en ellos no anula la protección; produce una clave de descifrado inválida que corrompe la lectura de los módulos.

---

## La técnica que funciona: invalidar las claves

La solución correcta es hacer que Excel **ignore completamente** los tres campos cambiando su nombre a algo que Excel no reconozca, conservando el mismo número de bytes.

```python
# ✅ CORRECTO — renombrar la primera letra de cada clave
def unlock_vba_project(data: bytes) -> tuple[bytes, bool]:
    buf = bytearray(data)
    changed = False

    pos = buf.find(b'CMG="')
    if pos != -1:
        buf[pos] = ord("X")   # CMG=" → XMG="
        changed = True

    pos = buf.find(b'DPB="')
    if pos != -1:
        buf[pos] = ord("X")   # DPB=" → XPB="
        changed = True

    for pattern in (b'\nGC="', b'\r\nGC="'):
        pos = buf.find(pattern)
        if pos != -1:
            buf[pos + len(pattern) - 3] = ord("X")  # GC=" → XC="
            changed = True
            break

    return bytes(buf), changed
```

**Resultado en el PROJECT stream:**

```
ANTES                                          DESPUÉS
─────────────────────────────────────         ─────────────────────────────────────
CMG="1210BEAED4B2D4B2D1B7D1B7"          →   XMG="1210BEAED4B2D4B2D1B7D1B7"
DPB="242688C088CFA5CFA5305BD0..."        →   XPB="242688C088CFA5CFA5305BD0..."
GC="36349AF2BE16D117D117D1"              →   XC="36349AF2BE16D117D117D1"
```

**¿Por qué funciona?**

```
1. Excel lee el PROJECT stream buscando la clave "CMG="
2. No la encuentra (ahora se llama "XMG=")
3. Igual para "DPB=" y "GC="
4. Al no encontrar metadatos de protección → trata el proyecto como NO protegido
5. Carga los módulos VBA normalmente (comprimidos, no cifrados)
6. El editor VBA abre sin pedir contraseña ✓
```

**¿Por qué no corrompe el archivo?**

```
· Solo se modifica 1 byte en 3 posiciones distintas (C→X, D→X, G→X)
· El total de bytes del archivo NO cambia
· La estructura OLE Compound File permanece intacta
· Excel puede leer todos los demás streams sin problema
```

---

## Instalación y uso

### Requisitos

- Python 3.11+
- PySide6

```bash
pip install -r requirements.txt
```

### Ejecutar

```bash
python app/main.py
```

### Flujo en la interfaz

```
┌─────────────────────────────────────────────────────┐
│  Excel Recovery Toolkit                              │
│  ┌─────────────────────────────────────────────┐    │
│  │  📂 Arrastra un .xlsm aquí / clic para abrir│    │
│  └─────────────────────────────────────────────┘    │
│                                                      │
│  ┌──── Tab: Análisis ───────────────────────────┐   │
│  │  🛡️ Protecciones detectadas  [tabla]          │   │
│  │  📋 Hojas de cálculo         [tabla]          │   │
│  │  🔑 Credenciales extraídas   [tabla]          │   │
│  └──────────────────────────────────────────────┘   │
│                                                      │
│  ┌──── Tab: Recuperación ───────────────────────┐   │
│  │  ☑ Crear respaldo automático                  │   │
│  │  ☑ Desbloquear hojas (sheetProtection)        │   │
│  │  ☑ Desbloquear libro (workbookProtection)     │   │
│  │  ☑ Desbloquear VBA (CMG/DPB/GC → XMG/XPB/XC)│   │
│  │  [ 🔓 Aplicar recuperación ]                  │   │
│  │  Log: ▶ Procesando... ✓ 1 hoja... ✓ VBA...   │   │
│  └──────────────────────────────────────────────┘   │
│                                                      │
│  [ 📄 Generar Informe HTML ]                         │
└─────────────────────────────────────────────────────┘
```

El archivo de salida se guarda en la misma carpeta con el sufijo `_DESBLOQUEADO`:

```
archivo.xlsm  →  archivo_DESBLOQUEADO.xlsm
               →  _backups/archivo_backup_20260613_143000.xlsm
               →  informe_archivo_20260613_143000.html
```

---

## Estructura del proyecto

```
excel-recovery-toolkit/
│
├── app/
│   ├── main.py              ← Entrypoint: python app/main.py
│   └── config.py            ← Constantes globales
│
├── core/
│   ├── entities/
│   │   ├── workbook.py      ← WorkbookInfo, SheetInfo
│   │   ├── credential.py    ← CredentialRecord
│   │   └── recovery_result.py
│   └── exceptions/
│       └── exceptions.py    ← InvalidFileError, BackupError, AnalysisError
│
├── features/
│   ├── analysis/
│   │   ├── analyzer.py              ← Orquesta análisis completo
│   │   ├── protection_detector.py   ← Detecta sheetProtection / CMG/DPB/GC
│   │   └── credential_extractor.py  ← Extrae credenciales de hojas y VBA binary
│   │
│   ├── backup/
│   │   └── backup_service.py        ← Copia con timestamp en _backups/
│   │
│   ├── recovery/
│   │   ├── sheet_unlocker.py        ← Elimina <sheetProtection> y <workbookProtection>
│   │   ├── vba_unlocker.py          ← Renombra CMG→XMG, DPB→XPB, GC→XC
│   │   └── recovery_service.py      ← Orquesta backup + patches + ZIP de salida
│   │
│   └── reports/
│       └── report_generator.py      ← Genera informe HTML profesional
│
├── presentation/
│   └── desktop/
│       ├── main_window.py    ← Ventana principal + Drop Zone
│       ├── analysis_view.py  ← Tab "Análisis" (tablas de protecciones y credenciales)
│       └── recovery_view.py  ← Tab "Recuperación" (opciones + log en tiempo real)
│
├── requirements.txt
├── pyproject.toml
└── README.md
```

---

## Limitaciones

| Caso | Soporte |
|---|---|
| Protección de hoja (SHA-512, MD5, legacy) | ✅ Se elimina el elemento XML directamente |
| Proyecto VBA con contraseña | ✅ CMG/DPB/GC invalidados (renombrado de clave) |
| Login interno de aplicación VBA | ✅ Se extrae de la hoja oculta Configuraciones |
| Libro con contraseña de **apertura** (cifrado completo) | ❌ No soportado (requiere descifrado de ECMA-376) |
| Archivos `.xls` (formato binario BIFF8 antiguo) | ❌ No soportado |
| VBA fuertemente ofuscado o auto-modificante | ❌ Solo se recupera el proyecto, no se desofusca |

---

## Resumen del pipeline técnico

```
Entrada: archivo.xlsm
         │
         ▼
┌─────────────────────────────────────────────────────────────┐
│  FASE 1 — Análisis                                          │
│                                                             │
│  1. Abrir .xlsm como ZIP                                    │
│  2. Leer workbook.xml → nombres, estados, rIds de hojas     │
│  3. Leer _rels/workbook.xml.rels → rId → sheetN.xml         │
│  4. Detectar <sheetProtection> en cada sheetN.xml           │
│  5. Detectar <workbookProtection> en workbook.xml           │
│  6. Leer vbaProject.bin → buscar CMG=" DPB=" GC="           │
│  7. Leer sharedStrings.xml → construir índice de strings    │
│  8. Para cada hoja:                                         │
│     a. Parsear filas/celdas                                 │
│     b. Resolver índices → strings reales                    │
│     c. Detectar encabezados "Usuario" / "Contraseña"        │
│     d. Extraer filas de datos debajo del encabezado         │
│  9. Analizar vbaProject.bin como ASCII:                     │
│     a. Buscar emails (regex)                                │
│     b. Buscar líneas con palabras clave de credenciales     │
│     c. Buscar valores literales entre comillas              │
└─────────────────────────────────────────────────────────────┘
         │
         ▼
┌─────────────────────────────────────────────────────────────┐
│  FASE 2 — Respaldo                                          │
│                                                             │
│  10. Copiar archivo.xlsm →                                  │
│      _backups/archivo_backup_YYYYMMDD_HHMMSS.xlsm           │
└─────────────────────────────────────────────────────────────┘
         │
         ▼
┌─────────────────────────────────────────────────────────────┐
│  FASE 3 — Recuperación                                      │
│                                                             │
│  11. Para cada sheetN.xml con sheetProtection:              │
│      → regex sub: eliminar <sheetProtection.../>            │
│                                                             │
│  12. En workbook.xml con workbookProtection:                │
│      → regex sub: eliminar <workbookProtection.../>         │
│                                                             │
│  13. En vbaProject.bin:                                     │
│      → buf.find(b'CMG="') → buf[pos] = ord('X')            │
│      → buf.find(b'DPB="') → buf[pos] = ord('X')            │
│      → buf.find(b'\nGC="') → buf[gc_pos] = ord('X')        │
│      (solo 3 bytes modificados, tamaño total inalterado)    │
│                                                             │
│  14. Reempaquetar todos los archivos como nuevo ZIP         │
│      → archivo_DESBLOQUEADO.xlsm                            │
└─────────────────────────────────────────────────────────────┘
         │
         ▼
┌─────────────────────────────────────────────────────────────┐
│  FASE 4 — Informe                                           │
│                                                             │
│  15. Generar informe HTML con:                              │
│      · Protecciones detectadas                              │
│      · Hojas y sus estados                                  │
│      · Credenciales extraídas (con aviso de uso ético)      │
│      · Acciones aplicadas                                   │
│      · Rutas de respaldo y archivo de salida                │
└─────────────────────────────────────────────────────────────┘
         │
         ▼
Salida: archivo_DESBLOQUEADO.xlsm  +  informe_archivo_YYYYMMDD.html
```

---

> **Aviso:** Esta herramienta está diseñada para recuperar acceso a tus propios archivos. No la utilices sobre documentos de terceros sin autorización expresa.
