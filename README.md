# Gestión de productos · 3D Backdraft

Panel para cargar productos en Google Sheets, crear sus carpetas en Drive y alimentar el catálogo.

## Conexión inicial

1. Abrir la planilla de productos y copiar el ID comprendido entre `/d/` y `/edit`.
2. Abrir `Extensiones > Apps Script`.
3. Copiar allí `Code.gs` y activar el manifiesto para copiar `appsscript.json`.
4. Reemplazar `PEGAR_ID_DE_LA_PLANILLA` y confirmar el nombre de la pestaña en `SHEET_NAME`.
5. Ejecutar `setup` una vez y aceptar los permisos.
6. Elegir `Implementar > Nueva implementación > Aplicación web`.
7. Ejecutar como propietario y permitir acceso a cualquier persona que tenga el enlace.
8. Copiar la URL terminada en `/exec` en `config.js` y en el `config.js` del catálogo.

La carpeta de Drive ya está configurada con el ID de `CATÁLOGO`.

## Seguridad

La implementación anónima facilita el catálogo público. Antes de publicar el panel de carga conviene
proteger su URL o incorporar autenticación. No incluir el enlace del panel en el catálogo público.
