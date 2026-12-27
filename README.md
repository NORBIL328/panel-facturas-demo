# Panel de facturación, con GitHub Pages

Página pública de demostración: 60 clientes **ficticios**, sus facturas y sus correos de cobranza. Sirve para mostrar el panel sin instalar nada.

> **Todo lo que suba aquí es público.** No agregue clientes, facturas, correos ni claves reales. Para trabajar con sus datos, use la versión sin Pages.

## Verla antes de publicar

Doble clic en `probar.bat` (necesita Python). Se abre en `http://localhost:8000`. Para detenerla, cierre la ventana negra.

## Publicarla

1. En [github.com/new](https://github.com/new), cree un repositorio **Public**, por ejemplo `panel-facturas-demo`.
2. Pulse **uploading an existing file** y arrastre **el contenido** de esta carpeta, incluidas las carpetas `datos`, `programa`, `ejemplo` y `.github`. Pulse **Commit changes**.
3. Vaya a **Settings → Pages**. En *Source* elija **GitHub Actions**.
4. Vaya a **Actions → Ejecución diaria → Run workflow**. La ejecución que empezó al subir los archivos pudo fallar porque Pages aún no estaba activo: es normal.
5. Cuando aparezca el visto verde, la página está en `https://SU-USUARIO.github.io/panel-facturas-demo/`

Para cambiar algo, suba el archivo nuevo encima del anterior: la página se actualiza sola.

## Ejecución automática

GitHub ejecuta `automatico.py` todos los días a las 7:07 a. m., hora de Lima, con su computadora apagada: crea las facturas ficticias al día de hoy, las revisa y renueva la página. **No envía correos.**

- **Revisar:** en la página, abra **Ejecuciones**. El detalle técnico está en GitHub, pestaña **Actions**.
- **Ejecutar ahora:** Actions → Ejecución diaria → **Run workflow**.
- **Cambiar la hora:** edite `cron` en `.github/workflows/diario.yml`. El primer número son los minutos y el segundo, la hora.
- GitHub puede retrasarse unos minutos. Es gratis en repositorios públicos.
- **Pausar:** Actions → Ejecución diaria → menú «…» → **Disable workflow**.

## Enviar un correo de prueba con Gmail

1. En **Correos**, escriba su propio correo. Se guarda solo en su navegador.
2. Elija un cliente, pulse **Preparar** y revise el texto.
3. Descargue los PDF.
4. Pulse **Abrir en Gmail**. El correo aparece escrito, en la cuenta de Gmail abierta en ese navegador.
5. Adjunte los PDF y envíe.

En el celular, si Gmail no muestra el texto, use **Usar otra aplicación de correo**.

## Qué no hace

- No adjunta los PDF: un enlace de Gmail no lo permite.
- No sabe si usted envió el correo. Por eso existe el botón **Marcar como enviado**.
- No corrige ni emite facturas: no está conectada a su computadora ni a Claude.

## Siguiente paso, si lo necesita

Para que la página cree el correo con sus adjuntos hay que agregar «Conectar con Google»: un proyecto en Google Cloud con la API de Gmail y un identificador de cliente web. Mientras Google no verifique la aplicación, admite hasta 100 usuarios de prueba y el permiso vence a los 7 días. No está incluido.

Las facturas son muestras sin valor tributario: no reemplazan a las electrónicas de SUNAT.
