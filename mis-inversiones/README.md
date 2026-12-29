# Mis Inversiones Jose — página web

Carcasa sin datos: entra con Google (alcances `drive.readonly` (bajar) + `drive.file` (guardar el elegido)),
Jose elige una vez `DondeInvertirJose.xlsx` de su carpeta de respaldo de Drive
(el Excel encadenado que la app v2.2.0 guarda junto a los JSON) con
Google Picker, lo ve y lo modifica en tablas compactas claro/oscuro,
y Guardar baja ese mismo archivo, fusiona cambio por cambio y lo
sube. La app jala los cambios al sincronizar. Fechas tal cual,
formato original conservado, conflicto perdedor guardado en
Ajustes > Sincronización de la app.

Ningún dato, token ni cantidad vive en este código. El token de
Google queda solo en memoria del navegador; solo se guarda el id
del archivo elegido en ese navegador.

## Publicar (GitHub Pages, solo la carcasa)

Repo público nuevo `msa-luis/mis-inversiones-web` con estos archivos
(`index.html`, `app.js`, `config.js`, `.nojekyll`) y Pages desde
`main` raíz. Queda en `https://msa-luis.github.io/mis-inversiones-web/`
y abre directo en cualquier Windows, sin login de Muse.

Registro Google hecho (proyecto `correo-jose-518722`, Drive API +
Picker API, cliente web con origen `https://msa-luis.github.io`);
identificadores públicos en `config.js`. Como el consentimiento no
está verificado, Google puede mostrar «app no verificada» una vez.
