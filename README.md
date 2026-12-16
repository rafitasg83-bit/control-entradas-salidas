# Aulya Pass · Control de Entradas y Salidas Escolares

Aplicación web del **Ecosistema Aulya** con estética estilo **Apple (macOS / iPadOS)** pensada para tablets en recepción/conserjería de colegios, con soporte **multi-colegio** donde cada centro guarda sus registros y firmas en su propia carpeta de **Google Drive**.

**URL pública (GitHub Pages):** https://rafitasg83-bit.github.io/control-entradas-salidas/

## Características principales
- **Registro táctil para tablet**: fecha y hora automáticas, selector Entrada/Salida, cursos configurables por etapas (Infantil, Primaria, ESO, Bachillerato) y líneas (1 a 4), nombre del familiar, validación de **DNI / NIE** y **firma táctil** (dedo o Apple Pencil).
- **Protección por PIN (estilo iPad)** y **Modo privacidad RGPD**: PIN inicial `1234` (editable en Ajustes), ocultación de datos de otras familias en pantalla de recepción, reseteo automático tras firmar y bloqueo automático al regresar a *Registro*.
- **Historial y exportación**: buscador instantáneo, filtros por fecha/curso/tipo, visor ampliado de firmas en PNG y exportación a **CSV compatible con Excel en español**.
- **Un Drive por colegio (opcional)**: sin configurar Drive, la app guarda los datos localmente en la tablet con exportación a CSV/Excel. Si el centro quiere copia automática en su Drive, pega su `Code.gs` en Google Apps Script con el ID de su carpeta y conecta la URL `/exec` en *Ajustes*.
- **Configuración en 1 clic para varias tablets**: desde *Ajustes* puedes copiar un enlace de configuración rápida para clonar el nombre, etapas, líneas y Drive del colegio en otras tablets u ordenadores del mismo centro.

## Puesta en marcha para cada colegio (2 minutos)
1. Abre la app en la tablet del colegio y entra en **Ajustes** (arriba a la derecha, PIN inicial `1234`).
2. Configura el **Nombre del colegio**, sus **Etapas**, su **Número de líneas** y cambia el **PIN** por uno propio.
3. *(Opcional, para copia automática en Google Drive)* Crea una carpeta en el Google Drive del colegio y copia su ID (el texto después de `/folders/`).
4. En *Ajustes → Google Drive (opcional)* pulsa **Copiar código Code.gs**, pégalo en [script.google.com](https://script.google.com) (*Nuevo proyecto*), pon el ID de tu carpeta en `FOLDER_ID` e impleméntalo como **Aplicación web** (*Ejecutar como: Yo* · *Acceso: Cualquier usuario*).
5. Pega la URL `/exec` resultante en *Ajustes* y pulsa **Conectar y probar**.

## Autoría y propiedad intelectual
© 2026 **Rafael Sánchez Guzmán** (Ecosistema Aulya). Todos los derechos reservados. Consulta el archivo [LICENSE](./LICENSE) para más información.
