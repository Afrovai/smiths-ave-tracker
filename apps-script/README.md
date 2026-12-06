# Desplegar el backend (Google Apps Script)

Esto conecta la app web con tu planilla real. Se hace una sola vez, toma ~5 minutos, y **tiene que hacerlo tu cuenta de Google** (no se puede automatizar desde afuera — Google exige que tú autorices el acceso a tu propia planilla).

## Pasos

1. Abre la planilla **"10 Smiths Avenue, Redcliffe"** en Google Sheets.
2. Menú **Extensiones → Apps Script**.
3. Se abre un editor con un archivo `Code.gs` vacío (o con contenido de ejemplo). Borra todo y pega el contenido completo del archivo [`Code.gs`](./Code.gs) de esta carpeta.
4. Guarda (ícono de disco o Ctrl+S). Ponle un nombre al proyecto, ej. "Smiths Ave API".
5. Arriba a la derecha, botón **Implementar → Nueva implementación**.
6. Click en el ícono de engranaje junto a "Seleccionar tipo" → elige **Aplicación web**.
7. Configura:
   - **Ejecutar como:** Yo (tu cuenta)
   - **Quién tiene acceso:** Cualquier usuario ("Anyone")
8. Click **Implementar**. Google te va a pedir autorizar permisos la primera vez — acepta (es tu propia planilla, es seguro).
9. Copia la **URL de la aplicación web** que te muestra al final (termina en `/exec`). Esa es la URL que vas a pegar en la app web, en la pantalla de configuración inicial.

## La clave (secreto compartido)

La clave **no está escrita en el código** (este repo es público). Vive en **Script Properties** del proyecto de Apps Script, con el nombre `SECRET`.

Para crearla o cambiarla:

1. En el editor de Apps Script, elige la función `generarClaveNueva` y toca **Ejecutar**.
2. En el registro de ejecución aparece un **link de configuración**. Ábrelo una vez en cada teléfono o iPad: la app queda conectada sola. No lo compartas.
3. La clave anterior deja de funcionar en ese momento.

Si el servidor no tiene clave configurada, responde "Falta configurar la clave en el servidor".

## Si necesitas volver a desplegar después de editar `Code.gs`

Cada vez que cambies el código: **Implementar → Administrar implementaciones → ícono de lápiz → Nueva versión → Implementar**. Si creas una implementación totalmente nueva en vez de editar la existente, la URL cambia y hay que actualizarla en la app web.

## Cómo probar que quedó bien

Con la URL ya copiada, puedes probar desde el navegador (reemplaza `TU_URL` y `TU_CLAVE`):

```
TU_URL?secret=TU_CLAVE&recent=3
```

Si responde con JSON (`{"ok":true,"recent":{...}}`) en vez de un error de Google, quedó bien desplegado.
