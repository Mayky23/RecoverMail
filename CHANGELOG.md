# Changelog

El formato sigue [Keep a Changelog](https://keepachangelog.com/es-ES/1.1.0/)
y las versiones, el [Versionado Semántico](https://semver.org/lang/es/).

## [4.1.0] - 2026-12-25

### Corregido
- Una cabecera con tildes sin codificar (por ejemplo, `From: José`) abortaba el informe entero.
- El hash del cuerpo se calculaba sobre el texto recortado: correos distintos con el mismo principio salían como duplicados. Los correos vacíos también contaban como duplicados entre sí.
- Los adjuntos marcados como `inline` y los correos reenviados no aparecían en el informe.
- El texto de los correos en HTML incluía el contenido de estilos y scripts.
- Los ficheros ilegibles o sin correos se descartaban sin avisar, y un PDF fallido se anunciaba como generado.
- El mismo fichero indicado dos veces se analizaba por duplicado.
- La tabla de correos del PDF se salía de la página.

### Añadido
- SHA-256 del MBOX antes y después del análisis, y SHA-256 de cada adjunto.
- Códigos de salida distintos según el resultado.
- Pruebas automáticas.

## 4.0 - 2025-12-04

### Cambiado
- Reescritura del análisis y de los informes. En enero de 2026 se amplió con búsqueda en el HTML, métricas y nuevas opciones de línea de comandos.

## 3.0 - 2025-04-25

### Añadido
- Primera versión publicada: análisis de ficheros MBOX con informes en PDF, HTML y JSON.

[4.1.0]: https://github.com/Mayky23/RecoverMail/releases/tag/v4.1.0
