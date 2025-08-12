# Sistema de Inventario - Google Apps Script

Este proyecto es un sistema de gestión de inventario implementado con Google Apps Script conectado a una API. Permite administrar artículos de ropa, ventas y realizar operaciones CRUD mediante una interfaz en Google Sheets.

## Funcionalidades

- Carga datos de artículos de ropa desde la API en la hoja **"Ropa"**.
- Gestión de artículos: crear, actualizar y eliminar.
- Registro de ventas y visualización en la hoja **"Ventas"**.
- Validaciones de datos y una interfaz amigable con formularios modales.

## Instrucciones de Configuración

### Configuración de botones

- **Botón Registrar Producto:**  
  Configura un botón personalizado en Google Sheets que abra el formulario para registrar un producto. Este botón debe llamar a la función `showForm()` para mostrar el modal del formulario.

- **Botón Crear Venta:**  
  Configura otro botón para procesar ventas. Este botón debe llamar a la función `executeSale()` que procesa los productos seleccionados y envía los datos de la venta.

### Configuración de activadores (triggers)

Debes configurar los siguientes activadores desde el editor de Apps Script:

- **Al abrir (On Open):**  
  Vincula este activador a las funciones `loadApiData()` y `loadSalesData()` para cargar automáticamente los datos más recientes de ropa y ventas cuando se abra la hoja de cálculo.

- **Al editar (On Edit):**  
  Vincula este activador a las funciones `executeAction(e)` y `executeDelete(e)` para manejar actualizaciones y eliminaciones cuando se editen las celdas relevantes en las hojas.

## Consideraciones importantes

- Las hojas deben llamarse exactamente **"Ropa"** y **"Ventas"** para que las funciones trabajen correctamente.
- La URL base de la API debe configurarse en la hoja **"Config"**, celda A1.
- El backend de la API está expuesto a través de **ngrok** para facilitar el desarrollo y pruebas desde Google Apps Script.
