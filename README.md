# Agentes de Apoyo a la Gestión – UPROGE

Programa de escritorio de la Unidad de Programación y Gestión Presupuestaria (UPROGE) del Ministerio de Agricultura de Chile. Reúne agentes que automatizan informes presupuestarios. Por ahora trae dos:

- **Ejecución Presupuestaria - Power BI**: arma el consolidado mensual MINAGRI que alimenta el Informe de Ejecución en Power BI, a partir de los informes de SIGFE/ERP de los servicios y de las planillas de Presupuesto Vigente.
- **Control y Seguimiento Glosas** (desde la 2.5): muestra los plazos, los insumos por pedir y los pendientes de las glosas de información de la Partida 13 en los próximos 60 días, y registra el cumplimiento de cada entrega en el libro de control de UPROGE (ruta en `config.ini`, clave `archivo_control_glosas`). El libro no forma parte de este repositorio.

## Qué hay en este repositorio

Solo el programa: código (`programa/`), íconos y logo (`recursos/`), los accesos `.bat` y un `config.ini` sin rutas. **No contiene datos institucionales**: el Catálogo Maestro, el manual de usuario, el historial de versiones y los informes se distribuyen solo dentro de UPROGE.

## Actualizaciones

Cada versión se publica en la rama `main` (con su etiqueta `vX.Y`). Al abrirse, el programa lee `version.json` de esta rama y, si la versión es más nueva que la instalada, ofrece descargarla e instalarla. La instalación conserva `config.ini` y el Catálogo Maestro, y respalda la versión anterior. Las novedades de cada versión están en `version.json`.

## Requisitos

Windows con Python 3.10 o superior. La primera vez se ejecuta `1_INSTALAR.bat`.
