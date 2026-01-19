# Registro Maestro Pezcadería

Este proyecto es una aplicación web basada en Google Apps Script para la gestión de clientes, domicilios y ventas de una pescadería.

## Características

*   **Gestión de Clientes**: Registro de clientes de Bodega y Punto de Venta (PDV).
*   **Ventas y Domicilios**: Registro de transacciones con cálculo de totales.
*   **Dashboard**: Visualización de ventas diarias, ticket promedio y nuevos clientes.
*   **Edición**: Capacidad de buscar y actualizar registros existentes.
*   **Base de Datos en Sheets**: Todos los datos se almacenan en hojas de cálculo de Google.

## Instalación

1.  Abra el archivo en Google Sheets.
2.  Vaya a `Extensiones > Apps Script`.
3.  Copie el contenido de los archivos de este repositorio (`Codigo.gs`, `Index.html`, `JavaScript.html`) en el editor de Apps Script.
4.  Implemente como aplicación web:
    *   Clic en `Implementar > Nueva implementación`.
    *   Tipo: `Aplicación web`.
    *   Acceso: `Cualquier persona` (o según necesidad).

## Uso

### Dashboard
Muestra las métricas clave del día:
*   **Ventas Hoy**: Suma total de ventas y domicilios.
*   **Ticket Promedio**: Valor promedio por transacción.
*   **Nuevos Clientes**: Conteo de clientes marcados como "Nuevo".

### Registro
Seleccione la pestaña correspondiente (Domicilios, Ventas, etc.) y complete el formulario.

### Edición
1.  Use el buscador en la parte superior derecha.
2.  Ingrese el ID del registro.
3.  Modifique los datos cargados.
4.  Guarde los cambios (el sistema detectará que es una actualización).

## Estructura del Proyecto

*   `Codigo.gs`: Lógica del servidor (backend).
*   `Index.html`: Estructura visual (frontend).
*   `JavaScript.html`: Lógica del cliente (scripts).

## Notas
*   Asegúrese de que las hojas de cálculo tengan los nombres correctos: `Cliente_Bodega`, `Cliente_Pdv`, `Domicilios`, `Ventas`.
