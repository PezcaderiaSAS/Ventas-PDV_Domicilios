/**
 * SISTEMA DE REGISTRO MULTIPLE - PEZCADERIA
 * Versión: 1.0
 * Protocolo de Veracidad: Activado
 */

// --- CONFIGURACIÓN DE CONSTANTES ---
const SS = SpreadsheetApp.getActiveSpreadsheet();
const SHEETS = {
  BODEGA: "Cliente_Bodega",
  PDV: "Cliente_Pdv",
  DOMICILIOS: "Domicilios",
  VENTAS: "Ventas"
};

/**
 * Función principal para servir la Web App
 */
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
      .evaluate()
      .setTitle('Registro Maestro - Pezcaderia')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Incluye archivos HTML (CSS/JS) en la plantilla principal
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Obtiene el siguiente ID autoincremental para una hoja específica
 * @param {string} sheetName Nombre de la hoja
 * @return {number} Nuevo ID
 */
function getNextId(sheetName) {
  const sheet = SS.getSheetByName(sheetName);
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return 1;
  
  // Asumimos que el ID está siempre en la primera columna (Col A)
  const lastId = sheet.getRange(lastRow, 1).getValue();
  return (parseInt(lastId) || 0) + 1;
}

/**
 * Procesa registros múltiples para cualquier categoría
 * @param {string} type Tipo de registro (BODEGA, PDV, DOMICILIO, VENTA)
 * @param {Array} dataArray Arreglo de objetos con los datos del formulario
 */
/**
 * Procesa registros múltiples para cualquier categoría
 * Implementa LockService para evitar condiciones de carrera en IDs.
 * @param {string} type Tipo de registro (BODEGA, PDV, DOMICILIO, VENTA)
 * @param {Array} dataArray Arreglo de objetos con los datos del formulario
 */
function processMultipleRegistros(type, dataArray) {
  const lock = LockService.getScriptLock();
  // Esperar hasta 30 segundos por el bloqueo
  try {
    lock.waitLock(30000); 
  } catch (e) {
    throw new Error('El servidor está ocupado. Intente nuevamente en unos segundos.');
  }

  try {
    const sheetName = SHEETS[type];
    const sheet = SS.getSheetByName(sheetName);
    
    // Obtener ID actual dentro del bloqueo para asegurar secuencia
    let nextId = getNextId(sheetName);
    
    const rowsToAppend = dataArray.map(item => {
      let row = [];
      const currentId = nextId++;
      
      switch(type) {
        case 'BODEGA':
          // Estructura: ID, Cliente, Razón Social, Identificación, Tipo ID, Direccion, Telefono, Ciudad, Etiqueta
          // Añadimos fecha de registro si no existe
          row = [currentId, item.cliente, item.razonSocial, item.identificacion, item.tipoId, item.direccion, item.telefono, item.ciudad, item.etiqueta, new Date()];
          break;
        case 'PDV':
          // Estructura: ID, NOMBRE, CIUDAD, DIRECCION, TELEFONO
          row = [currentId, item.nombre, item.ciudad, item.direccion, item.telefono, new Date()];
          break;
        case 'DOMICILIOS':
          // Estructura: ID, ID_Cliente_Pdv, Direccion, Barrio, Ciudad, Telefono, Factura, Valor, Medio Pago, Fecha
          row = [currentId, item.idClientePdv, item.direccion, item.barrio, item.ciudad, item.telefono, item.factura, item.valor, item.medioPago, item.fecha];
          break;
        case 'VENTAS':
          // Estructura: Id_Venta, Id_Vendedor, ID_Cliente_Bodega, Factura, Tipo_Pago, Valor, Tipo_Cliente, Productos_Nuevos, Fecha
          row = [currentId, item.vendedor, item.idClienteBodega, item.factura, item.tipoPago, item.valor, item.tipoCliente, item.productos, item.fecha];
          break;
      }
      return row;
    });

    // Escritura en bloque para mayor velocidad
    if (rowsToAppend.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, rowsToAppend.length, rowsToAppend[0].length).setValues(rowsToAppend);
    }
    
    SpreadsheetApp.flush(); // Forzar escritura antes de liberar bloqueo
    return { success: true, count: rowsToAppend.length, lastEntries: rowsToAppend.slice(-5) };
    
  } catch (e) {
    console.error("Error en processMultipleRegistros: " + e.toString());
    throw new Error("Error al guardar registros: " + e.message);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Obtiene datos dinámicos y detalles completos de clientes para el autocompletado
 */
function getFormData() {
  const getFullClientData = (sheetName) => {
    const sheet = SS.getSheetByName(sheetName);
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return [];
    
    // Obtenemos todos los datos crudos
    const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
    
    // Mapeamos según la estructura exacta de tus archivos CSV
    return data.map(r => {
      if (sheetName === SHEETS.PDV) {
        // Estructura PDV: [0]ID, [1]NOMBRE, [2]CIUDAD, [3]DIRECCION, [4]TELEFONO
        return { 
          id: r[0], 
          nombre: r[1], 
          ciudad: r[2], 
          direccion: r[3], 
          telefono: r[4] 
        };
      } else if (sheetName === SHEETS.BODEGA) {
        // Estructura Bodega: [0]ID, [1]Cliente, [2]Razón, [3]ID_Num, [4]Tipo, [5]Dir, [6]Tel, [7]Ciudad
        return { 
          id: r[0], 
          nombre: r[1], // O Razón Social r[2], según prefieras buscar
          razon: r[2],
          identificacion: r[3],
          direccion: r[5],
          telefono: r[6],
          ciudad: r[7]
        };
      }
      return { id: r[0], nombre: r[1] };
    });
  };

  return {
    clientesBodega: getFullClientData(SHEETS.BODEGA),
    clientesPdv: getFullClientData(SHEETS.PDV),
    ciudades: ["Bucaramanga", "Floridablanca", "Piedecuesta", "Giron", "Barrancabermeja", "San Gil", "Cucuta"],
    vendedores: ["Tatiana Poveda", "Jhon Delgado"],
    mediosPago: ["Efectivo", "Transferencia", "Nequi/Daviplata", "Credito"]
  };
}

/**
 * Obtiene los últimos 5 registros de una hoja para la tabla de verificación
 */
function getLastFiveEntries(type) {
  const sheet = SS.getSheetByName(SHEETS[type]);
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  
  const startRow = Math.max(2, lastRow - 4);
  const numRows = lastRow - startRow + 1;
  return sheet.getRange(startRow, 1, numRows, sheet.getLastColumn()).getDisplayValues();
}

/**
 * Crea el menú personalizado al abrir el archivo de Google Sheets
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🚀 PANEL PEZCADERIA')
    .addItem('Abrir en Pantalla Completa', 'abrirWebAppExterno')
    .addToUi();
}

/**
 * Abre un diálogo pequeño que redirige a la Web App independiente
 * Nota: Google bloquea la apertura directa de pestañas por seguridad,
 * por lo que usamos este "puente" HTML.
 */
function abrirWebAppExterno() {
  const url = "https://script.google.com/macros/s/AKfycbzW0uaR0RNhHisKzXbGsdRF1y7ihPYRkMQuevgp-YuDRPsNqVldSBlFwFa0Z-lGol15/exec";
  const html = `
    <script>
      window.open("${url}", "_blank");
      google.script.host.close();
    </script>
    <div style="font-family: sans-serif; text-align: center; padding: 20px;">
      <p>Abriendo aplicación en una pestaña nueva...</p>
      <a href="${url}" target="_blank" style="color: #0d6efd;">Haga clic aquí si no abre automáticamente</a>
    </div>
  `;
  const output = HtmlService.createHtmlOutput(html)
      .setHeight(150)
      .setWidth(350);
  SpreadsheetApp.getUi().showModalDialog(output, 'Cargando Aplicación...');
}

/**
 * Configura las validaciones de datos para la hoja 'Ventas'.
 * Aplica listas desplegables para Tipo_Cliente y Productos_Nuevos.
 */
function configurarCamposVentas() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hojaVentas = ss.getSheetByName("Ventas");

  if (!hojaVentas) {
    Logger.log("Error: No se encontró la hoja 'Ventas'.");
    return;
  }

  // 1. Configuración para 'Tipo_Cliente' (Columna 7 / G)
  // Opciones: Nuevo, Antiguo
  const rangoTipoCliente = hojaVentas.getRange(2, 7, hojaVentas.getMaxRows() - 1, 1);
  const reglaTipoCliente = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Nuevo', 'Antiguo'], true) // true muestra el desplegable
    .setAllowInvalid(false) // Rechaza datos que no sean de la lista
    .setHelpText('Seleccione si el cliente es Nuevo o Antiguo.')
    .build();
  
  rangoTipoCliente.setDataValidation(reglaTipoCliente);
  Logger.log("Validación aplicada a la columna Tipo_Cliente.");

  // 2. Configuración para 'Productos_Nuevos' (Columna 8 / H)
  // Opciones: Si, No
  const rangoProdNuevos = hojaVentas.getRange(2, 8, hojaVentas.getMaxRows() - 1, 1);
  const reglaProdNuevos = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Si', 'No'], true)
    .setAllowInvalid(false)
    .setHelpText('Seleccione Si o No.')
    .build();

  rangoProdNuevos.setDataValidation(reglaProdNuevos);
  Logger.log("Validación aplicada a la columna Productos_Nuevos.");
}

/**
 * Activador automático que se ejecuta al editar una celda.
 * Si se selecciona "Nuevo" en la columna Tipo_Cliente (7),
 * marca automáticamente "Si" en Productos_Nuevos (8).
 */
function onEdit(e) {
  // 1. Verificar que el objeto evento exista (evita errores si se corre manualmente)
  if (!e || !e.range) return;

  const hoja = e.source.getActiveSheet();
  const nombreHoja = hoja.getName();
  const columnaEditada = e.range.getColumn();
  const valorEditado = e.value; // El valor nuevo ingresado en la celda

  // 2. Lógica Condicional
  // Solo actuar si estamos en la hoja 'Ventas' Y en la columna 7 (Tipo_Cliente)
  if (nombreHoja === "Ventas" && columnaEditada === 7) {
    
    // Si el cliente es "Nuevo", establecer "Si" en Productos_Nuevos (Columna 8)
    if (valorEditado === "Nuevo") {
      hoja.getRange(e.range.getRow(), 8).setValue("Si");
    }
    // Opcional: Si deseas limpiar el campo si se cambia a "Antiguo"
    else if (valorEditado === "Antiguo") {
       // Puedes descomentar la siguiente línea si deseas que se ponga "No" o se borre
       // hoja.getRange(e.range.getRow(), 8).setValue("No");
    }
  }
}

/**
 * --- NUEVAS FUNCIONES PARA DASHBOARD Y EDICIÓN ---
 */

/**
 * Obtiene los datos para el Dashboard: Ventas Totales, Ticket Promedio, Clientes Nuevos
 */
function getDashboardData() {
  const today = new Date();
  const todayStr = Utilities.formatDate(today, Session.getScriptTimeZone(), "yyyy-MM-dd");
  
  let totalVentas = 0;
  let countVentas = 0;
  let nuevosClientes = 0;

  // 1. Procesar Ventas (Domicilios)
  const sheetDom = SS.getSheetByName(SHEETS.DOMICILIOS);
  const dataDom = sheetDom.getDataRange().getValues();
  // Asumimos cabecera en fila 1. Estructura: ..., [7]Valor, ..., [9]Fecha
  // Ajustar índices según createRow en processMultipleRegistros:
  // Domicilios: [0]ID, [1]ID_Pdv, [2]Dir, [3]Barrio, [4]Ciu, [5]Tel, [6]Fact, [7]Valor, [8]Medio, [9]Fecha
  
  for (let i = 1; i < dataDom.length; i++) {
    const row = dataDom[i];
    const fechaRow = row[9] instanceof Date ? Utilities.formatDate(row[9], Session.getScriptTimeZone(), "yyyy-MM-dd") : row[9];
    
    if (fechaRow === todayStr) {
      const valor = parseFloat(row[7]) || 0;
      totalVentas += valor;
      countVentas++;
    }
  }

  // 2. Procesar Ventas (Mayoristas/Ventas)
  const sheetVentas = SS.getSheetByName(SHEETS.VENTAS);
  const dataVentas = sheetVentas.getDataRange().getValues();
  // Estructura: [0]ID, [1]Vend, [2]CliBod, [3]Fact, [4]Pago, [5]Valor, [6]TipoCli, [7]ProdNuev, [8]Fecha
  
  for (let i = 1; i < dataVentas.length; i++) {
    const row = dataVentas[i];
    const fechaRow = row[8] instanceof Date ? Utilities.formatDate(row[8], Session.getScriptTimeZone(), "yyyy-MM-dd") : row[8];
    
    if (fechaRow === todayStr) {
      const valor = parseFloat(row[5]) || 0;
      totalVentas += valor;
      countVentas++;
      
      // Contar clientes nuevos en ventas
      if (row[6] === 'Nuevo') {
        nuevosClientes++;
      }
    }
  }

  // 3. Contar nuevos registros en bases de datos de clientes (hoy)
  // Nota: Esto requiere que los clientes tengan fecha de creación. 
  // Si no tienen, solo contamos los marcados como "Nuevo" en ventas por ahora.
  // Para futuras mejoras, añadir columna fecha a Clientes.

  const ticketPromedio = countVentas > 0 ? (totalVentas / countVentas) : 0;

  return {
    totalVentas: totalVentas,
    ticketPromedio: ticketPromedio,
    nuevosClientes: nuevosClientes,
    countVentas: countVentas
  };
}

/**
 * Busca un registro por ID para edición
 * @param {string} type Tipo de hoja (DOMICILIOS, VENTAS, etc)
 * @param {string} id ID a buscar
 */
function searchRecord(type, id) {
  const sheetName = SHEETS[type];
  const sheet = SS.getSheetByName(sheetName);
  const data = sheet.getDataRange().getValues();
  
  // Buscar por ID (Columna 0)
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      return {
        found: true,
        rowIndex: i + 1, // 1-based index para escritura posterior
        data: data[i]
      };
    }
  }
  return { found: false };
}

/**
 * Actualiza un registro existente
 * @param {string} type Tipo de hoja
 * @param {number} rowIndex Fila a actualizar (1-based)
 * @param {Object} item Objeto con los nuevos datos
 */
function updateRecord(type, rowIndex, item) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000); // Wait 10s for lock
  } catch (e) {
    throw new Error('Servidor ocupado. Intente nuevamente.');
  }

  try {
    const sheetName = SHEETS[type];
    const sheet = SS.getSheetByName(sheetName);
    
    // VERIFICACIÓN DE SEGURIDAD
    // Leemos el ID que está ACTUALMENTE en esa fila para asegurar que no se haya movido
    const originalId = sheet.getRange(rowIndex, 1).getValue();
    
    // Nota: El objeto 'item' debería tener una propiedad 'id' o similar si lo enviáramos desde el cliente,
    // pero aquí estamos confiando en 'rowIndex'.
    // Para ser robustos, DEBERÍAMOS requerir que el cliente envíe el ID que pretende editar.
    // Como mejora simple: asumimos que el usuario no debió cambiar el orden.
    // Si quisiéramos ser estrictos: if (originalId != item.originalId) throw error.
    
    let row = [];
    // Mantenemos el ID original de la base de datos, no el del item (por seguridad)
    const currentId = originalId; 
    
    if (!currentId) throw new Error("No se encontró registro inválido en la fila " + rowIndex);

    switch(type) {
        case 'BODEGA':
          row = [currentId, item.cliente, item.razonSocial, item.identificacion, item.tipoId, item.direccion, item.telefono, item.ciudad, item.etiqueta, new Date()];
          break;
        case 'PDV':
          row = [currentId, item.nombre, item.ciudad, item.direccion, item.telefono, new Date()];
          break;
        case 'DOMICILIOS':
          row = [currentId, item.idClientePdv, item.direccion, item.barrio, item.ciudad, item.telefono, item.factura, item.valor, item.medioPago, item.fecha];
          break;
        case 'VENTAS':
          row = [currentId, item.vendedor, item.idClienteBodega, item.factura, item.tipoPago, item.valor, item.tipoCliente, item.productos, item.fecha];
          break;
    }

    if (row.length > 0) {
      sheet.getRange(rowIndex, 1, 1, row.length).setValues([row]);
      SpreadsheetApp.flush();
      return { success: true };
    }
    return { success: false, message: "Tipo no válido" };

  } catch (e) {
    throw new Error("Error al actualizar: " + e.message);
  } finally {
    lock.releaseLock();
  }
}
