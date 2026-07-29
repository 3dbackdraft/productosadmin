# Gestión de productos · 3D Backdraft

Panel para cargar productos en Google Sheets, crear sus carpetas en Drive y alimentar el catálogo.

Las carpetas se nombran con el formato `Código - Categoría - Producto`.
La tabla utiliza: Código, Categoría, Sub categoría, Producto, Unidad/Pack,
Descripción, Material, Tamaño, STL, FOTOS, Precio de costo, Beneficio,
Precio sugerido, PRECIO VENTA y Fecha actualización.

El panel permite agregar productos nuevos y editar los existentes. Al editar,
las fotos nuevas se agregan a la carpeta actual y los datos se actualizan sobre
la misma fila.

## Conexión inicial

1. La planilla `PRODUCTOS` y la carpeta `CATÁLOGO` ya están configuradas en `Code.gs`.
2. Abrir `Extensiones > Apps Script`.
3. Copiar allí `Code.gs` y activar el manifiesto para copiar `appsscript.json`.
4. Ejecutar `setup` una vez y aceptar los permisos. Si la tabla todavía no
   tiene Subcategoría, se insertará automáticamente después de Categoría sin
   borrar los datos existentes.
5. Ejecutar `crearCarpetasParaProductosExistentes` una vez para procesar las filas actuales.
6. Ejecutar `prepararFotosDelCatalogo` después de cargar fotos manualmente.
7. Ejecutar `instalarSincronizacionAutomatica` una vez para crear carpetas faltantes, revisar fotos cada hora y registrar las fechas de edición.
8. Elegir `Implementar > Nueva implementación > Aplicación web`.
9. Ejecutar como propietario y permitir acceso a cualquier persona que tenga el enlace.
10. Copiar la URL terminada en `/exec` en `config.js` y en el `config.js` del catálogo.

La carpeta de Drive ya está configurada con el ID de `CATÁLOGO`.

## Seguridad

La implementación anónima facilita el catálogo público. Antes de publicar el panel de carga conviene
proteger su URL o incorporar autenticación. No incluir el enlace del panel en el catálogo público.
