# Buscador mensual para Excel Online

Selecciona tu pestaña mensual, abre **Buscador mensual** en la cinta Inicio y pulsa **Activar y ocultar el panel**. Desde una celda, pulsa **Ctrl + Alt + B**. También puedes abrir el cuadro con el botón del panel.

- **Buscar siguiente** o **Enter** selecciona la siguiente coincidencia. Al final, vuelve a la primera.
- **Buscar todo** lista las coincidencias y enfoca el primer resultado. Usa **Tab**, **Enter** y **Esc** para navegar, seleccionar y cerrar.
- La búsqueda ignora espacios, saltos de línea, mayúsculas y tildes. Conserva la ñ. En texto alfanumérico con números y guiones admite cédulas con o sin separadores. El resultado muestra el texto original y la dirección de la celda.
- La pestaña activa debe llamarse como **DICIEMBRE 2026** o **ENERO 2027**. Durante la sesión, el complemento reconoce por identificador las pestañas que ya cargó aunque se renombren.

## Publicación e instalación

1. Sube el contenido de esta carpeta a un repositorio de GitHub. Publica el sitio con GitHub Pages desde la rama principal y la raíz. Sube únicamente el código del complemento.
2. Cuando Pages publique la URL HTTPS, abre PowerShell en esta carpeta y ejecuta `./generar-manifiesto.ps1 -Url https://USUARIO.github.io/REPOSITORIO/` con tu URL real. El archivo de instalación es `manifest.xml`.
3. En Excel para la web, abre el libro. En la sección de complementos, entra a **Mis complementos** y elige **Cargar mi complemento**. Selecciona el archivo generado. Si esta opción está deshabilitada en tu cuenta, la instalación depende de la configuración de Microsoft 365.
4. Activa el complemento y verifica el atajo con el foco en la cuadrícula. Si Excel muestra un conflicto de teclas, elige la acción del buscador o usa el botón del panel.

## Datos y conexión

El código se aloja en Pages. El complemento procesa las celdas en la memoria de la sesión y mantiene los resultados dentro de Excel. El repositorio no contiene datos del libro. Excel requiere permiso de lectura y escritura en el manifiesto para seleccionar una celda desde el complemento.

Al abrir el cuadro, el complemento vuelve a leer la pestaña por lotes. Las búsquedas se resuelven contra el índice en memoria. Para incorporar cambios mientras está abierto, cierra y vuelve a abrir el cuadro. Si Excel deja de responder, puedes consultar la última carga mientras se mantenga viva la sesión. Revisa el nombre de la pestaña que aparece en el cuadro. Saltar a una celda requiere que Excel responda, y recargar el navegador borra el índice en memoria.

## Referencias

- [Atajos personalizados en Office](https://learn.microsoft.com/en-us/office/dev/add-ins/design/keyboard-shortcuts)
- [Entorno de ejecución compartido](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/configure-your-add-in-to-use-a-shared-runtime)
- [Instalación de un complemento de prueba en Office Online](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-office-add-ins-for-testing)
