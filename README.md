# RecoverMail — MBOX Forensics Toolkit 📨

![License](https://img.shields.io/badge/license-MIT-green)
![Python](https://img.shields.io/badge/Python-3.9%2B-3776AB?logo=python&logoColor=white)
![Forensics](https://img.shields.io/badge/MBOX-forense-556B2F)
![Version](https://img.shields.io/badge/version-4.1.0-blue)

Suite forense para **analizar archivos MBOX** (aunque no tengan extensión), extraer metadatos, cuerpos y adjuntos (solo metadatos), y generar informes **PDF / HTML / JSON** sin modificar el original.

> Pensado para respuesta a incidentes, e-discovery, auditorías y análisis post-mortem.

---

## Características

- Detección de MBOX por firma (`From `) y extensiones comunes.
- Extracción robusta de:
  - `From / To / Cc / Bcc`
  - `Subject` (decodifica MIME headers)
  - `Date` (normaliza a **UTC ISO 8601** cuando se puede)
  - `Message-ID`
  - `Body` (`text/plain` o `text/html` convertido a texto)
  - Adjuntos, también los `inline` y los correos reenviados (**solo metadatos**: nombre, tipo, tamaño y SHA-256)
- **Integridad de la evidencia**: SHA-256 del MBOX antes y después del análisis
- Métricas útiles:
  - Top remitentes/destinatarios/asuntos/dominios
  - Duplicados por `sha256` del cuerpo completo (si se incluye body)
  - Conteo de adjuntos
- Informes:
  - **HTML** con búsqueda y detalles desplegables
  - **JSON** estructurado (ideal para automatizar)
  - **PDF** con resumen y tablas

---

## Requisitos

- Python **3.9+** (recomendado 3.11+)
- Dependencias:
  - `rich`
  - `reportlab` (solo para exportar PDF)

Instalación rápida:

```bash
pip install -r requirements.txt
```

---

## Uso

### Analizar un MBOX y generar informes

```bash
python RecoverMail.py correo.mbox -o informe
```

Genera (por defecto) en el directorio actual:

- `informe.html`
- `informe.json`
- `informe.pdf`

### Analizar varios archivos

```bash
python RecoverMail.py correo1.mbox correo2.mbox -o caso_001 --outdir resultados
```

### Analizar una carpeta (y subcarpetas)

```bash
python RecoverMail.py ./evidencias_mail/ --recursive -o caso_002 --outdir resultados
```

---

## Opciones CLI

- `-o, --output`: prefijo de salida (sin extensión)
- `--outdir`: carpeta de salida (se crea si no existe)
- `--recursive`: buscar MBOX dentro de subcarpetas
- `--max-body-chars`: límite de caracteres del body en HTML/JSON (`0` = sin límite)
- `--top`: tamaño de listas “Top” (remitentes/asuntos/dominios)
- `--no-body`: **no** extraer body (más rápido y ligero)
- `--prefer-html`: prioriza `text/html` convertido a texto sobre `text/plain`
- `--no-html`, `--no-json`, `--no-pdf`: desactivar salidas

Ejemplo “solo JSON, sin body”:

```bash
python RecoverMail.py correo.mbox --no-body --no-html --no-pdf -o salida --outdir out
```

---

## Formato del JSON (resumen)

El JSON es una lista de “artifacts” (uno por MBOX). Campos principales:

- `file`, `count`, `size_bytes`
- `sha256` del MBOX e `integrity_ok` (si seguía igual al terminar)
- `first_date_utc_iso`, `last_date_utc_iso`
- `top_senders`, `top_recipients`, `top_subjects`, `top_sender_domains`
- `attachments_total`, `duplicates_by_hash`
- `emails[]` con:
  - `from_`, `to`, `subject`, `date_utc_iso`, `message_id`
  - `body`, `body_sha256`
  - `attachments[]` (`filename`, `content_type`, `size_bytes`, `sha256`)
  - `parse_warnings[]`

---

## Códigos de salida

- `0`: todo correcto.
- `1`: no había correos, o algún fichero o informe ha dado problemas (se detallan en pantalla).
- `2`: no se encontró ninguna ruta válida.

## Pruebas

```bash
python -m unittest discover -s tests
```

---

## Licencia

Distribuido bajo licencia [MIT](LICENSE). © 2026 Miguel Ángel Roldán de Haro ([Mayky23](https://github.com/Mayky23)).
