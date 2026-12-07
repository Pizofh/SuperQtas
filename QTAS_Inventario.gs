const QTAS_INVENTARIO_DASHBOARD_CACHE_NAMESPACE = 'inventario_dashboard_v1';
const QTAS_INVENTARIO_DASHBOARD_CACHE_TTL_SECONDS = 60;

function getDashboardInventarioQTAS(payload) {
  const settings = Object.assign({
    forceRefresh: false
  }, payload || {});
  const cacheado = settings.forceRefresh
    ? null
    : leerCacheDocumentoQTAS_(QTAS_INVENTARIO_DASHBOARD_CACHE_NAMESPACE);
  if (cacheado) return cacheado;

  const ss = validarModeloSoloLecturaQTAS_({
    sheetNames: [
      QTAS.sheets.inventarioControl,
      QTAS.sheets.producciones,
      QTAS.sheets.inventarioMovimientos,
      QTAS.sheets.inventarioSnapshot
    ],
    validarConfig: false
  });
  const movimientosRef = resolverHojaCanonicaOperativaQTAS_(ss, QTAS.sheets.inventarioMovimientos);
  const snapshotRef = resolverHojaCanonicaOperativaQTAS_(ss, QTAS.sheets.inventarioSnapshot);

  if (movimientosRef.ok && snapshotRef.ok && movimientosRef.sheet.getLastRow() <= 1 && snapshotRef.sheet.getLastRow() <= 1) {
    reconstruirInventarioInternoQTAS_({ ss: ss });
  }

  const controles = listarControlesInventarioQTAS_(ss);
  const stock = listarSnapshotInventarioQTAS_(ss);
  const alertas = stock
    .filter(row => row.estadoStock !== 'OK')
    .sort((a, b) => {
      const prioridad = prioridadEstadoStockInventarioQTAS_(a.estadoStock) - prioridadEstadoStockInventarioQTAS_(b.estadoStock);
      if (prioridad !== 0) return prioridad;
      return a.item.localeCompare(b.item);
    });
  const movimientosRecientes = listarMovimientosInventarioRecientesQTAS_(ss);
  const produccionesRecientes = listarProduccionesRecientesQTAS_(ss);
  const fabricados = controles
    .filter(row =>
      row.activo &&
      row.tipoItem === 'Producto' &&
      row.modoStock === 'Fabricado'
    )
    .sort((a, b) => a.item.localeCompare(b.item))
    .map(row => ({
      controlId: row.controlId,
      producto: row.item,
      unidad: row.unidad,
      stockMinimo: row.stockMinimo,
      stockObjetivo: row.stockObjetivo,
      nota: row.nota
    }));

  const dashboard = {
    ok: true,
    hoy: fechaInput_(new Date()),
    sincronizacion: estadoSincronizacionInventarioQTAS(),
    resumen: {
      itemsActivos: stock.length,
      alertas: alertas.length,
      sinStock: stock.filter(row => row.estadoStock === 'Sin stock').length,
      fabricados: fabricados.length,
      controlesPendientes: controles.filter(row =>
        row.activo &&
        row.modoStock !== 'NoControlado' &&
        numero_(row.stockMinimo) <= 0 &&
        numero_(row.stockObjetivo) <= 0
      ).length
    },
    stockInicialPendiente: stock.some(row => numero_(row.stockActual) < 0),
    alertas: alertas.slice(0, 40),
    stock: stock,
    movimientosRecientes: movimientosRecientes,
    produccionesRecientes: produccionesRecientes,
    productosFabricados: fabricados
  };

  guardarCacheDocumentoQTAS_(
    QTAS_INVENTARIO_DASHBOARD_CACHE_NAMESPACE,
    dashboard,
    QTAS_INVENTARIO_DASHBOARD_CACHE_TTL_SECONDS
  );
  return dashboard;
}

function pausarInventarioParaCargaHistoricaQTAS() {
  const estado = establecerSincronizacionInventarioQTAS_(false);
  SpreadsheetApp.getActive().toast(
    'Las compras, ventas y producciones se guardaran sin alterar inventario hasta reanudarlo.',
    'Inventario en pausa',
    8
  );
  return estado;
}

function reanudarInventarioOperativoQTAS() {
  const estado = establecerSincronizacionInventarioQTAS_(true);
  SpreadsheetApp.getActive().toast(
    'Las nuevas compras, ventas y producciones volveran a actualizar inventario.',
    'Inventario operativo',
    8
  );
  return estado;
}

function estadoSincronizacionInventarioQTAS() {
  const habilitada = sincronizacionInventarioHabilitadaQTAS_();
  return {
    ok: true,
    habilitada: habilitada,
    modo: habilitada ? 'Operativo' : 'Carga historica',
    mensaje: habilitada
      ? 'Las nuevas operaciones actualizan inventario.'
      : 'Las operaciones se guardan sin crear movimientos de inventario.'
  };
}

function mostrarEstadoSincronizacionInventarioQTAS() {
  const estado = estadoSincronizacionInventarioQTAS();
  SpreadsheetApp.getActive().toast(estado.mensaje, `Inventario: ${estado.modo}`, 6);
  return estado;
}

// Correccion contabilizada como movimiento nuevo: no reescribe compras, ventas ni saldos anteriores.
function ajustarStockInventarioQTAS(payload) {
  return withScriptLock_('ajustar stock de inventario', () => {
    const tipoItem = normalizarTipoCompraItemQTAS_(payload && payload.tipoItem);
    const item = normalizarItemInventarioQTAS_(tipoItem, payload && payload.item);
    const unidad = normalizarUnidadCanonicaQTAS_(payload && payload.unidad);
    const motivo = texto_(payload && payload.motivo);
    const nuevoRaw = payload && payload.stockNuevo;
    const esperadoRaw = payload && payload.stockEsperado;
    const nuevo = Number(nuevoRaw);
    const esperado = Number(esperadoRaw);

    if (!item || !unidad || !motivo || motivo.length < 8) {
      throw new Error('Selecciona un insumo y escribe un motivo de al menos 8 caracteres.');
    }
    if (nuevoRaw === '' || nuevoRaw === null || nuevoRaw === undefined ||
        !Number.isFinite(nuevo) || nuevo < 0 ||
        esperadoRaw === '' || esperadoRaw === null || esperadoRaw === undefined ||
        !Number.isFinite(esperado)) {
      throw new Error('El stock nuevo y el esperado deben ser valores numericos validos.');
    }
    if (!sincronizacionInventarioHabilitadaQTAS_()) {
      throw new Error('El inventario esta pausado para carga historica. No se pueden crear ajustes.');
    }

    const ss = validarModeloSoloLecturaQTAS_({
      sheetNames: [QTAS.sheets.inventarioControl, QTAS.sheets.inventarioMovimientos, QTAS.sheets.inventarioSnapshot],
      validarConfig: false
    });
    const ref = resolverHojaCanonicaOperativaQTAS_(ss, QTAS.sheets.inventarioMovimientos);
    if (!ref.ok) throw new Error(ref.reason || 'No se puede acceder al ledger de inventario.');

    const controles = listarControlesInventarioQTAS_(ss);
    const index = construirIndiceControlesInventarioQTAS_(controles);
    const key = claveControlInventarioQTAS_(tipoItem, item, unidad);
    const control = index[key];
    if (!control || !control.activo || control.modoStock === 'NoControlado') {
      throw new Error('El item no tiene un control de inventario activo.');
    }

    // Leer el ledger bajo lock, no confiar en el snapshot cacheado del navegador.
    const movimientos = leerObjetos_(ref.sheet);
    const actualRow = construirSnapshotInventarioQTAS_(movimientos, index)
      .find(row => claveControlInventarioQTAS_(row.Tipo_Item, row.Item, row.Unidad) === key);
    const actual = actualRow ? redondear_(numero_(actualRow.Stock_Actual)) : 0;
    if (Math.abs(actual - esperado) > 0.009) {
      throw new Error('El stock cambio desde que se cargo la pantalla. Recarga el inventario y vuelve a intentar.');
    }

    const delta = redondear_(nuevo - actual);
    if (Math.abs(delta) > 0.009) {
      appendMovimientosInventarioQTAS_(ref.sheet, ref.headers, [crearMovimientoInventarioQTAS_({
        fechaMovimiento: new Date(),
        fuenteTipo: 'AjusteInventario',
        fuenteId: 'AJUSTE-MANUAL-' + Utilities.getUuid(),
        operacion: delta > 0 ? 'Entrada' : 'Salida',
        tipoItem: tipoItem,
        item: item,
        cantidad: Math.abs(delta),
        unidad: unidad,
        nota: 'Ajuste manual. Anterior=' + actual + ', nuevo=' + redondear_(nuevo) + '. Motivo: ' + motivo
      })]);
    }

    reconstruirSnapshotInventarioQTAS_({ ss: ss });
    return { ok: true, item: item, unidad: unidad, anterior: actual,
      nuevo: redondear_(nuevo), diferencia: delta, movimientoCreado: Math.abs(delta) > 0.009 };
  });
}

function guardarControlInventarioQTAS(payload) {
  return withScriptLock_('guardar control inventario', () => {
    asegurarModeloOperativoQTAS_();
    asegurarControlesInventarioBaseQTAS_();

    const tipoItem = normalizarTipoCompraItemQTAS_(payload && payload.tipoItem);
    const item = texto_(payload && payload.item);
    const unidad = normalizarUnidadCanonicaQTAS_(payload && payload.unidad);
    const modoStock = normalizarModoStockInventarioQTAS_(payload && payload.modoStock);
    const stockMinimo = redondear_(Math.max(0, numero_(payload && payload.stockMinimo)));
    const stockObjetivo = redondear_(Math.max(0, numero_(payload && payload.stockObjetivo)));
    const activo = !payload || payload.activo !== false;
    const nota = texto_(payload && payload.nota);
    const controlIdBuscado = texto_(payload && payload.controlId);

    if (!item) throw new Error('Falta el item.');
    if (!unidad) throw new Error('Falta la unidad.');
    if (!modoStock) throw new Error('Falta el modo de stock.');

    const ss = SpreadsheetApp.getActive();
    const sheet = ss.getSheetByName(QTAS.sheets.inventarioControl);
    const headers = getHeaders_(sheet);
    const rows = leerObjetosConMeta_(sheet);
    const existente = controlIdBuscado
      ? rows.find(row => texto_(row.Control_ID) === controlIdBuscado)
      : rows.find(row =>
        normalizarClaveTexto_(row.Tipo_Item) === normalizarClaveTexto_(tipoItem) &&
        normalizarClaveTexto_(row.Item) === normalizarClaveTexto_(item) &&
        normalizarClaveTexto_(row.Unidad) === normalizarClaveTexto_(unidad)
      );

    const normalizado = {
      Control_ID: existente
        ? texto_(existente.Control_ID)
        : siguienteIdConPrefijo_(sheet, 'Control_ID', 'INVCTRL-', 4),
      Tipo_Item: tipoItem,
      Item: item,
      Unidad: unidad,
      Modo_Stock: modoStock,
      Stock_Minimo: stockMinimo,
      Stock_Objetivo: stockObjetivo,
      Activo: activo,
      Nota: nota
    };

    if (existente) {
      actualizarFilaObjeto_(sheet, existente.__rowNumber, headers, Object.assign({}, existente, normalizado));
    } else {
      escribirFilas_(sheet, [filaDesdeHeaders_(headers, normalizado)]);
    }

    reconstruirSnapshotInventarioQTAS_({ ss: ss });

    return {
      ok: true,
      controlId: normalizado.Control_ID,
      dashboard: getDashboardInventarioQTAS()
    };
  });
}

// TEMPORAL: retirar en GitHub despues de ejecutar una vez y verificar el conteo.
function corregirProduccionPRD000074TemporalQTAS() {
  // Backup nativo verificado antes de cualquier cambio sobre el libro activo.
  const respaldo = crearBackupManualQTAS();
  if (!respaldo || !respaldo.ok || !respaldo.backupFileId) {
    throw new Error('No hay backup manual verificado. No se modifico nada.');
  }

  return withScriptLock_('corregir PRD-000074', () => {
    const ss = validarModeloSoloLecturaQTAS_({
      sheetNames: [
        QTAS.sheets.producciones,
        QTAS.sheets.produccionDetalle,
        QTAS.sheets.inventarioMovimientos,
        QTAS.sheets.inventarioSnapshot
      ],
      validarConfig: false
    });
    const definir = (nombre, predicado) => {
      const sheet = ss.getSheetByName(nombre);
      const headers = getHeaders_(sheet);
      const rows = leerObjetosConMeta_(sheet).filter(predicado);
      return { sheet: sheet, headers: headers, rows: rows };
    };
    const produccionId = 'PRD-000074';
    const produccion = definir(QTAS.sheets.producciones,
      row => texto_(row.Produccion_ID) === produccionId);
    const detalles = definir(QTAS.sheets.produccionDetalle,
      row => texto_(row.Produccion_ID) === produccionId);
    const movimientos = definir(QTAS.sheets.inventarioMovimientos,
      row => texto_(row.Produccion_ID) === produccionId);

    // Evitar modificar una copia antigua, una segunda ejecucion o una produccion
    // que haya sido cambiada por alguien mas desde el respaldo de referencia.
    const exigir = (condicion, mensaje) => {
      if (!condicion) throw new Error('Correccion cancelada sin cambios: ' + mensaje);
    };
    const check = (row, operacion, tipo, item, cantidad, unidad) =>
      texto_(row.Operacion) === operacion &&
      normalizarTipoCompraItemQTAS_(row.Tipo_Item) === tipo &&
      normalizarClaveTexto_(row.Item) === normalizarClaveTexto_(item) &&
      Math.abs(numero_(row.Cantidad) - cantidad) < 0.0001 &&
      normalizarUnidadCanonicaQTAS_(row.Unidad) === unidad;
    exigir(produccion.rows.length === 1, 'Se esperaba una produccion unica.');
    exigir(texto_(produccion.rows[0].Producto_Estandar) === 'Choco' &&
      normalizarUnidadCanonicaQTAS_(produccion.rows[0].Unidad) === 'und' &&
      numero_(produccion.rows[0].Cantidad_Producida) === 60 &&
      !esRegistroAnulado_(produccion.rows[0].Estado_Registro),
      'La produccion no coincide con Choco 60 und activa.');
    exigir(detalles.rows.length === 3 && movimientos.rows.length === 3,
      'Se esperaban exactamente tres detalles y tres movimientos.');
    const detalleEsperado = [
      ['Entrada', 'Producto', 'Choco', 60, 'und'],
      ['Salida', 'Insumo', 'Chocolate', 420, 'g'],
      ['Salida', 'Producto', 'AcSup', 42, 'g']
    ];
    const detalleOrdenado = detalles.rows.slice().sort((a, b) =>
      texto_(a.Produccion_Detalle_ID).localeCompare(texto_(b.Produccion_Detalle_ID))
    );
    const movimientoOrdenado = movimientos.rows.slice().sort((a, b) =>
      texto_(a.Detalle_ID).localeCompare(texto_(b.Detalle_ID))
    );
    detalleEsperado.forEach((esperado, index) => {
      exigir(check(detalleOrdenado[index], ...esperado), 'Detalle ' + (index + 1) + ' inesperado.');
      exigir(check(movimientoOrdenado[index], ...esperado), 'Movimiento ' + (index + 1) + ' inesperado.');
      exigir(texto_(movimientoOrdenado[index].Detalle_ID) ===
        texto_(detalleOrdenado[index].Produccion_Detalle_ID),
        'Detalle y movimiento no coinciden.');
    });
    const stock = listarSnapshotInventarioQTAS_(ss);
    const choco = stock.find(row => row.tipoItem === 'Producto' &&
      normalizarClaveTexto_(row.item) === 'choco' && row.unidad === 'und');
    exigir(choco && numero_(choco.stockActual) === 28,
      'El stock de Choco cambio respecto al respaldo exportado (28). Recalcular antes.');
    exigir(sincronizacionInventarioHabilitadaQTAS_(),
      'El inventario esta pausado, no procede la correccion.');
    // Solo despues de pasar todas las validaciones aplicamos las seis filas.
    const ahora = new Date();
    const nuevos = [37, 259, 25.9];
    const antiguo = [60, 420, 42];
    const cambios = [37, -259, -25.9];
    const detalleNuevo = detalleOrdenado.map((row, i) =>
      Object.assign({}, row, { Cantidad: nuevos[i] }));
    const movimientoNuevo = movimientoOrdenado.map((row, i) =>
      Object.assign({}, row, { Cantidad: nuevos[i], Cantidad_Signada: cambios[i] }));
    const produccionNueva = Object.assign({}, produccion.rows[0], {
      Cantidad_Producida: 37,
      Comentario_Produccion: unirUnicos_([
        texto_(produccion.rows[0].Comentario_Produccion),
        'Correccion de 60 a 37 por conteo fisico de 5 Choco; backup ' + respaldo.backupFileId
      ])
    });
    actualizarFilaObjeto_(produccion.sheet, produccion.rows[0].__rowNumber,
      produccion.headers, produccionNueva);
    detalleNuevo.forEach(row => actualizarFilaObjeto_(detalles.sheet, row.__rowNumber,
      detalles.headers, row));
    movimientoNuevo.forEach(row => actualizarFilaObjeto_(movimientos.sheet, row.__rowNumber,
      movimientos.headers, row));
    const snapshot = reconstruirSnapshotInventarioQTAS_({ ss: ss });
    const stockNuevo = snapshot.find(row => row.Tipo_Item === 'Producto' &&
      normalizarClaveTexto_(row.Item) === 'choco' &&
      normalizarUnidadCanonicaQTAS_(row.Unidad) === 'und');
    exigir(stockNuevo && Math.abs(numero_(stockNuevo.Stock_Actual) - 5) < 0.0001,
      'Se actualizaron filas pero el stock final no es 5: revisar backup ' + respaldo.backupFileId);
    limpiarCachesEjecucionQTAS_();
    return {
      ok: true,
      produccionId: produccionId,
      anterior: 60,
      corregida: 37,
      chocosStock: stockNuevo.Stock_Actual,
      chocolateConsumoAnterior: 420,
      chocolateConsumoNuevo: 259,
      acSupConsumoAnterior: 42,
      acSupConsumoNuevo: 25.9,
      backupId: respaldo.backupFileId,
      actualizadoEn: ahora.toISOString()
    };
  });
}

function registrarProduccionQTAS(payload) {
  return withScriptLock_('registrar produccion', () => {
    validarModeloSoloLecturaQTAS_({
      sheetNames: [
        QTAS.sheets.productoComponentes,
        QTAS.sheets.inventarioControl,
        QTAS.sheets.producciones,
        QTAS.sheets.produccionDetalle,
        QTAS.sheets.inventarioMovimientos,
        QTAS.sheets.inventarioSnapshot
      ],
      validarConfig: false
    });
    const ss = SpreadsheetApp.getActive();
    const producto = texto_(payload && payload.producto);
    const unidad = normalizarUnidadCanonicaQTAS_(payload && payload.unidad);
    const componentes = leerComponentesProductoActivosQTAS_(ss);
    const receta = componentes.filter(row =>
      esMismaClaveProductoQTAS_(row.producto, row.unidadVenta, producto, unidad)
    );
    asegurarControlesInventarioBaseQTAS_(
      [{ tipoItem: 'Producto', item: producto, unidad: unidad }].concat(receta.map(row => ({
        tipoItem: row.tipoComponente,
        item: row.itemComponente,
        unidad: row.unidadComponente
      }))),
      ss,
      { incluirModeloCompleto: false }
    );

    const resultado = registrarProduccionInternaQTAS_(Object.assign({}, payload || {}, {
      ss: ss,
      componentes: componentes,
      ahora: new Date()
    }));

    return Object.assign(resultado, {
      dashboardPendiente: true
    });
  });
}

function registrarProduccionInternaQTAS_(payload) {
  const settings = Object.assign({
    ss: SpreadsheetApp.getActive(),
    producto: '',
    unidad: '',
    cantidad: 0,
    fechaProduccion: '',
    comentarioProduccion: '',
    componentes: null,
    componentesProduccion: null,
    ahora: new Date(),
    reconstruirSnapshot: true,
    produccionIdExistente: ''
  }, payload || {});
  const ss = settings.ss || SpreadsheetApp.getActive();
  const producto = texto_(settings.producto);
  const unidad = normalizarUnidadCanonicaQTAS_(settings.unidad);
  const cantidad = redondear_(Math.max(0, numero_(settings.cantidad)));
  const comentario = texto_(settings.comentarioProduccion);
  const ahora = settings.ahora || new Date();
  const fechaProduccionBase = resolverFechaOperacion_(settings.fechaProduccion, ahora);
  const fechaProduccion = combinarFechaYHora_(fechaProduccionBase, ahora);

  if (!producto) throw new Error('Falta el producto fabricado.');
  if (!unidad) throw new Error('Falta la unidad del producto.');
  if (cantidad <= 0) throw new Error('La cantidad fabricada debe ser mayor a cero.');

  const controlesIndex = construirIndiceControlesInventarioQTAS_(listarControlesInventarioQTAS_(ss));
  const control = obtenerControlInventarioEfectivoQTAS_('Producto', producto, unidad, controlesIndex);
  if (control.modoStock !== 'Fabricado') {
    throw new Error(`El producto ${producto} no esta marcado como Fabricado en Inventario_Control.`);
  }

  const componentes = settings.componentes || leerComponentesProductoActivosQTAS_(ss);
  const receta = settings.componentesProduccion || componentes.filter(row =>
    esMismaClaveProductoQTAS_(row.producto, row.unidadVenta, producto, unidad)
  );
  if (!receta.length) {
    throw new Error(`No existe receta activa para ${producto} (${unidad}).`);
  }

  const produccionesSheet = ss.getSheetByName(QTAS.sheets.producciones);
  const produccionDetalleSheet = ss.getSheetByName(QTAS.sheets.produccionDetalle);
  const produccionesHeaders = getHeaders_(produccionesSheet);
  const detalleHeaders = getHeaders_(produccionDetalleSheet);
  const produccionIdExistente = texto_(settings.produccionIdExistente);
  const produccionId = produccionIdExistente || siguienteIdConPrefijoPersistenteQTAS_(
    'produccion_id',
    produccionesSheet,
    'Produccion_ID',
    'PRD-',
    6
  );
  const detallesMaterializados = construirDetalleProduccionMaterializadoQTAS_({
    ss: ss,
    produccionId: produccionId,
    producto: producto,
    unidad: unidad,
    cantidad: cantidad,
    fechaProduccion: fechaProduccionBase,
    comentario: comentario,
    componentes: componentes,
    componentesProduccion: receta,
    controlsIndex: controlesIndex,
    disponibilidadCalcas: construirDisponibilidadCalcasInventarioQTAS_(ss)
  });

  let detalleParaMovimientos = detallesMaterializados;
  if (produccionIdExistente) {
    const existentes = leerObjetos_(produccionesSheet)
      .filter(row => texto_(row.Produccion_ID) === produccionId);
    if (existentes.length !== 1 ||
        !esMismaClaveProductoQTAS_(existentes[0].Producto_Estandar, existentes[0].Unidad, producto, unidad) ||
        numero_(existentes[0].Cantidad_Producida) !== cantidad ||
        esRegistroAnulado_(existentes[0].Estado_Registro)) {
      throw new Error('La produccion automatica parcial no coincide con el registro esperado.');
    }
    const detalleExistente = leerObjetos_(produccionDetalleSheet)
      .filter(row => texto_(row.Produccion_ID) === produccionId);
    const detalleFaltante = seleccionarFilasPendientesProduccionQTAS_(
      detallesMaterializados, detalleExistente, 'Produccion_Detalle_ID'
    );
    // Validar TODOS los detalles y movimientos existentes antes de escribir
    // una sola fila, para evitar cambios parciales ante inconsistencias.
    // Un detalle persistido puede tener su movimiento pendiente: comparar ledger por ID.
    const ledger = ss.getSheetByName(QTAS.sheets.inventarioMovimientos);
    const movimientosExistentes = leerObjetos_(ledger)
      .filter(row => texto_(row.Produccion_ID) === produccionId);
    const esperados = construirMovimientosInventarioDesdeProduccionDetalleRowsQTAS_(
      detallesMaterializados, fechaProduccionBase
    );
    const movimientosFaltantes = seleccionarFilasPendientesProduccionQTAS_(
      esperados, movimientosExistentes, 'Detalle_ID'
    );
    if (detalleFaltante.length) {
      escribirFilas_(produccionDetalleSheet,
        detalleFaltante.map(row => filaDesdeHeaders_(detalleHeaders, row)));
    }
    detalleParaMovimientos = detallesMaterializados.filter(row =>
      movimientosFaltantes.some(mov => texto_(mov.Detalle_ID) === texto_(row.Produccion_Detalle_ID))
    );
  } else {
    escribirFilas_(produccionesSheet, [filaDesdeHeaders_(produccionesHeaders, {
      Produccion_ID: produccionId,
      Fecha_Produccion: fechaProduccion,
      Producto_Estandar: producto,
      Cantidad_Producida: cantidad,
      Unidad: unidad,
      Comentario_Produccion: comentario,
      Estado_Registro: QTAS.status.registro.activo
    })]);
    escribirFilas_(
      produccionDetalleSheet,
      detallesMaterializados.map(row => filaDesdeHeaders_(detalleHeaders, row))
    );
  }

  const inventario = detalleParaMovimientos.length
    ? sincronizarInventarioDesdeProduccionDetalleQTAS_({
        ss: ss,
        produccionId: produccionId,
        fechaProduccion: fechaProduccionBase,
        detalleRows: detalleParaMovimientos,
        reconstruirSnapshot: settings.reconstruirSnapshot !== false
      })
    : { ok: true, skipped: true, movimientos: 0 };
  // Reconciliar desde ledger completo si hubo un registro incompleto previo.
  if (produccionIdExistente && inventario.ok && settings.reconstruirSnapshot !== false) {
    reconstruirSnapshotInventarioQTAS_({ ss: ss });
  }

  return {
    ok: inventario.ok === true,
    produccionId: produccionId,
    producto: producto,
    cantidad: cantidad,
    unidad: unidad,
    detalleLineas: detallesMaterializados.length,
    recuperada: Boolean(produccionIdExistente),
    inventario: inventario
  };
}

// Reconciliacion estricta: nunca sustituir datos historicos ni duplicar IDs.
function seleccionarFilasPendientesProduccionQTAS_(esperadas, existentes, campoId) {
  const esperadasPorId = {};
  (esperadas || []).forEach(row => {
    const id = texto_(row[campoId]);
    if (!id || esperadasPorId[id]) throw new Error('ID esperado de produccion vacio o duplicado.');
    esperadasPorId[id] = row;
  });
  const existentesPorId = {};
  (existentes || []).forEach(row => {
    const id = texto_(row[campoId]);
    if (!id || !esperadasPorId[id] || existentesPorId[id]) {
      throw new Error('La produccion parcial contiene un ID inesperado o duplicado: ' + id);
    }
    existentesPorId[id] = row;
    const esperado = esperadasPorId[id];
    // Verificar campos operativos; fechas y notas pueden tener formatos distintos en Sheets.
    ['Operacion', 'Tipo_Item', 'Item', 'Unidad', 'Cantidad'].forEach(campo => {
      if (campo === 'Cantidad') {
        if (Math.abs(numero_(row[campo]) - numero_(esperado[campo])) > 0.0001) {
          throw new Error('Cantidad inconsistente para el detalle de produccion ' + id);
        }
      } else if (texto_(row[campo]) !== texto_(esperado[campo])) {
        throw new Error('Campo ' + campo + ' inconsistente para el detalle de produccion ' + id);
      }
    });
    if (campoId === 'Detalle_ID' &&
        Math.abs(numero_(row.Cantidad_Signada) - numero_(esperado.Cantidad_Signada)) > 0.0001) {
      throw new Error('Movimiento de inventario inconsistente para ' + id);
    }
  });
  return (esperadas || []).filter(row => !existentesPorId[texto_(row[campoId])]);
}

function eliminarMovimientosInventarioPorFuentesQTAS_(payload) {
  const settings = Object.assign({
    ss: SpreadsheetApp.getActive(),
    compraId: 0,
    ventaId: 0,
    produccionId: '',
    detalleIds: []
  }, payload || {});
  const ss = settings.ss || SpreadsheetApp.getActive();
  const movimientosRef = resolverHojaCanonicaOperativaQTAS_(ss, QTAS.sheets.inventarioMovimientos);
  if (!movimientosRef.ok) {
    return {
      ok: false,
      skipped: true,
      reason: movimientosRef.reason,
      movimientos: 0
    };
  }

  const compraId = numero_(settings.compraId);
  const ventaId = numero_(settings.ventaId);
  const produccionId = texto_(settings.produccionId);
  const detalleIds = (settings.detalleIds || []).reduce((index, value) => {
    const id = texto_(value);
    if (id) index[id] = true;
    return index;
  }, {});
  const antes = leerObjetosConMeta_(movimientosRef.sheet);
  const despues = antes.filter(row => {
    if (compraId > 0 && numero_(row.Compra_ID) === compraId) return false;
    if (ventaId > 0 && numero_(row.Venta_ID) === ventaId) return false;
    if (produccionId && texto_(row.Produccion_ID) === produccionId) return false;
    return !detalleIds[texto_(row.Detalle_ID)];
  });
  const eliminados = antes.length - despues.length;

  if (eliminados) {
    const sobrevivientes = new Set(despues.map(row => row.__rowNumber));
    const plan = planificarEliminacionFilasQTAS_(movimientosRef.sheet, movimientosRef.headers,
      antes.filter(row => !sobrevivientes.has(row.__rowNumber)));
    ejecutarEliminacionFilasQTAS_(plan);
    reconstruirSnapshotInventarioQTAS_({ ss: ss, movimientos: despues });
  }

  return {
    ok: true,
    skipped: false,
    movimientos: eliminados,
    snapshot: eliminados ? listarSnapshotInventarioQTAS_().length : 0
  };
}

function reconstruirInventarioInternoQTAS_(payload) {
  const settings = Object.assign({
    ss: SpreadsheetApp.getActive()
  }, payload || {});
  const ss = settings.ss || SpreadsheetApp.getActive();

  if (!sincronizacionInventarioHabilitadaQTAS_()) {
    return resultadoInventarioEnPausaQTAS_();
  }

  asegurarControlesInventarioBaseQTAS_(null, ss);

  const movimientosRef = resolverHojaCanonicaOperativaQTAS_(ss, QTAS.sheets.inventarioMovimientos);
  const snapshotRef = resolverHojaCanonicaOperativaQTAS_(ss, QTAS.sheets.inventarioSnapshot);
  if (!movimientosRef.ok || !snapshotRef.ok) {
    return {
      ok: false,
      skipped: true,
      reason: unirUnicos_([movimientosRef.reason, snapshotRef.reason]),
      movimientos: 0,
      snapshot: 0
    };
  }

  // Conservar ajustes por conteo fisico al reconstruir el ledger desde fuentes comerciales.
  // Esos ajustes tienen una identidad unica y no son regenerables desde compras o ventas.
  const ajustesExistentes = leerObjetos_(movimientosRef.sheet)
    .filter(row => normalizarClaveTexto_(row.Fuente_Tipo) === 'ajusteinventario')
    .filter(row => texto_(row.Fuente_ID));
  const ajustesUnicos = ajustesExistentes.filter((row, index, rows) =>
    rows.findIndex(other => texto_(other.Fuente_ID) === texto_(row.Fuente_ID)) === index
  );
  const movimientos = []
    .concat(construirMovimientosInventarioDesdeComprasQTAS_({ ss: ss }))
    .concat(construirMovimientosInventarioDesdeProduccionesQTAS_({ ss: ss }))
    .concat(construirMovimientosInventarioDesdeVentasQTAS_({ ss: ss }))
    .concat(ajustesUnicos)
    .sort((a, b) => {
      const fechaA = resolverFechaOperacion_(a.Fecha_Movimiento, new Date());
      const fechaB = resolverFechaOperacion_(b.Fecha_Movimiento, new Date());
      if (fechaA.getTime() !== fechaB.getTime()) return fechaA - fechaB;
      if (texto_(a.Fuente_Tipo) !== texto_(b.Fuente_Tipo)) {
        return texto_(a.Fuente_Tipo).localeCompare(texto_(b.Fuente_Tipo));
      }
      return texto_(a.Fuente_ID).localeCompare(texto_(b.Fuente_ID));
    });

  sobrescribirObjetosHojaQTAS_(movimientosRef.sheet, movimientosRef.headers, asignarIdsMovimientosInventarioQTAS_(movimientos));
  const snapshotRows = reconstruirSnapshotInventarioQTAS_({ ss: ss });
  limpiarCachesEjecucionQTAS_();

  return {
    ok: true,
    skipped: false,
    movimientos: movimientos.length,
    snapshot: snapshotRows.length
  };
}

function sincronizarInventarioDesdeCompraQTAS_(context) {
  const settings = Object.assign({
    ss: SpreadsheetApp.getActive()
  }, context || {});
  const ss = settings.ss || SpreadsheetApp.getActive();

  if (!sincronizacionInventarioHabilitadaQTAS_()) {
    return resultadoInventarioEnPausaQTAS_();
  }

  const controles = asegurarControlesInventarioBaseQTAS_((settings.lineas || []).map(linea => ({
    tipoItem: linea.Tipo_Item,
    item: linea.Item,
    unidad: linea.Unidad
  })), ss);

  const movimientosRef = resolverHojaCanonicaOperativaQTAS_(ss, QTAS.sheets.inventarioMovimientos);
  if (!movimientosRef.ok) {
    return {
      ok: false,
      skipped: true,
      reason: movimientosRef.reason,
      movimientos: 0
    };
  }

  const controlsIndex = construirIndiceControlesInventarioQTAS_(controles);
  const ledger = leerObjetos_(movimientosRef.sheet);
  const detallesConMovimiento = ledger
    .filter(row => normalizarClaveTexto_(row.Fuente_Tipo) === normalizarClaveTexto_('Compra'))
    .reduce((index, row) => {
      const detalleId = texto_(row.Detalle_ID) || texto_(row.Fuente_ID);
      if (detalleId) index[detalleId] = true;
      return index;
    }, {});
  const lineasPendientes = (settings.lineas || []).filter(linea =>
    texto_(linea.Compra_Detalle_ID) && !detallesConMovimiento[texto_(linea.Compra_Detalle_ID)]
  );
  const movimientos = construirMovimientosInventarioCompraDetalleQTAS_(
    lineasPendientes,
    {
      compraId: settings.compraId,
      fechaCompra: settings.fechaCompra,
      controlsIndex: controlsIndex
    }
  );

  if (movimientos.length) {
    appendMovimientosInventarioQTAS_(movimientosRef.sheet, movimientosRef.headers, movimientos);
  }
  // Recomputar desde el ledger ya leido, no sumar sobre un snapshot posiblemente
  // incompleto. En un reintento se repara aun cuando el append ya se ejecuto.
  if (movimientos.length || (settings.lineas || []).some(row => detallesConMovimiento[texto_(row.Compra_Detalle_ID)])) {
    reconstruirSnapshotInventarioQTAS_({ ss: ss, movimientos: ledger.concat(movimientos), controles: controles });
  }

  return {
    ok: true,
    skipped: false,
    movimientos: movimientos.length
  };
}

function sincronizarInventarioDesdeVentaQTAS_(context) {
  const settings = Object.assign({
    ss: SpreadsheetApp.getActive()
  }, context || {});
  const ss = settings.ss || SpreadsheetApp.getActive();

  if (!sincronizacionInventarioHabilitadaQTAS_()) {
    return resultadoInventarioEnPausaQTAS_();
  }

  asegurarControlesInventarioBaseQTAS_(null, ss);

  const movimientosRef = resolverHojaCanonicaOperativaQTAS_(ss, QTAS.sheets.inventarioMovimientos);
  if (!movimientosRef.ok) {
    return {
      ok: false,
      skipped: true,
      reason: movimientosRef.reason,
      movimientos: 0
    };
  }

  const ledger = leerObjetos_(movimientosRef.sheet);
  const detalleIdsConMovimiento = ledger
    .filter(row => normalizarClaveTexto_(row.Fuente_Tipo) === normalizarClaveTexto_('Venta'))
    .reduce((index, row) => {
      const detalleId = texto_(row.Detalle_ID) || texto_(row.Fuente_ID);
      if (detalleId) index[detalleId] = true;
      return index;
    }, {});
  const detallePendiente = (settings.detalleRows || []).filter(row =>
    texto_(row.Detalle_ID) && !detalleIdsConMovimiento[texto_(row.Detalle_ID)]
  );
  const yaRegistrados = (settings.detalleRows || []).some(row => detalleIdsConMovimiento[texto_(row.Detalle_ID)]);
  // Si un intento anterior alcanzo a escribir el ledger, recuperar el snapshot
  // antes de consultar stock para autoproduccion y calcas.
  if (yaRegistrados) reconstruirSnapshotInventarioQTAS_({ ss: ss, movimientos: ledger });
  const autoproduccion = detallePendiente.length ? registrarProduccionesAutomaticasDesdeVentaQTAS_({
    ss: ss,
    detalleRows: detallePendiente
  }) : { ok: true, producciones: [], faltantesFabricados: 0, desdeMaster: 0, desdeReceta: 0 };
  if (!autoproduccion.ok) {
    return {
      ok: false,
      skipped: false,
      reason: autoproduccion.reason,
      movimientos: 0,
      detallesOmitidos: (settings.detalleRows || []).length - detallePendiente.length,
      autoproduccion: autoproduccion
    };
  }
  const movimientos = detallePendiente.length ? construirMovimientosInventarioVentaLoteQTAS_(detallePendiente, {
    ss: ss,
    limitarCalcas: true
  }) : [];

  if (movimientos.length) {
    appendMovimientosInventarioQTAS_(movimientosRef.sheet, movimientosRef.headers, movimientos);
    // Una autoproduccion puede haber agregado movimientos al ledger.
    if (autoproduccion.producciones.length) reconstruirSnapshotInventarioQTAS_({ ss: ss });
    else reconstruirSnapshotInventarioQTAS_({ ss: ss, movimientos: ledger.concat(movimientos) });
  }

  return {
    ok: true,
    skipped: false,
    movimientos: movimientos.length,
    detallesOmitidos: (settings.detalleRows || []).length - detallePendiente.length,
    autoproduccion: autoproduccion
  };
}

function registrarProduccionesAutomaticasDesdeVentaQTAS_(context) {
  const settings = Object.assign({
    ss: SpreadsheetApp.getActive(),
    detalleRows: []
  }, context || {});
  const ss = settings.ss || SpreadsheetApp.getActive();
  const resumen = {
    ok: true,
    producciones: [],
    faltantesFabricados: 0,
    desdeMaster: 0,
    desdeReceta: 0
  };
  const componentes = leerComponentesProductoActivosQTAS_(ss);
  const controlesIndex = construirIndiceControlesInventarioQTAS_(listarControlesInventarioQTAS_(ss));
  const stockIndex = construirIndiceStockInventarioQTAS_(listarSnapshotInventarioQTAS_(ss));
  const produccionesAnteriores = leerObjetos_(ss.getSheetByName(QTAS.sheets.producciones))
    .filter(row => texto_(row.Comentario_Produccion).indexOf('Produccion automatica por venta V') === 0 &&
      !esRegistroAnulado_(row.Estado_Registro));
  const requeridos = {};

  (settings.detalleRows || []).forEach(row => {
    const producto = texto_(row.Producto_Estandar);
    const unidad = normalizarUnidadCanonicaQTAS_(row.Unidad);
    const cantidad = redondear_(Math.max(0, numero_(row.Cantidad)));
    const control = obtenerControlInventarioEfectivoQTAS_('Producto', producto, unidad, controlesIndex);
    if (
      !producto ||
      !unidad ||
      cantidad <= 0 ||
      control.modoStock !== 'Fabricado' ||
      !esProductoAutoproduciblePorVentaQTAS_(producto)
    ) return;

    const key = claveControlInventarioQTAS_('Producto', producto, unidad);
    if (!requeridos[key]) {
      requeridos[key] = {
        producto: producto,
        unidad: unidad,
        cantidad: 0,
        fechaProduccion: valorFechaVentaCanonicaQTAS_(row, new Date()),
        ventaIds: {},
        detalleIds: []
      };
    }
    requeridos[key].cantidad = redondear_(requeridos[key].cantidad + cantidad);
    requeridos[key].ventaIds[numero_(row.Venta_ID)] = true;
    requeridos[key].detalleIds.push(texto_(row.Detalle_ID));
  });

  Object.keys(requeridos).sort().forEach(key => {
    const requerido = requeridos[key];
    const stockActual = numero_(stockIndex[key] && stockIndex[key].stockActual);
    const faltante = redondear_(Math.max(0, requerido.cantidad - stockActual));
    if (faltante <= 0.009) return;

    const recetaBase = componentes.filter(row =>
      esMismaClaveProductoQTAS_(row.producto, row.unidadVenta, requerido.producto, requerido.unidad)
    );
    if (!recetaBase.length) {
      throw new Error(`No existe receta activa para producir ${requerido.producto} bajo pedido.`);
    }

    const receta = construirRecetaAutoproduccionVentaQTAS_(
      requerido.producto,
      requerido.unidad,
      faltante,
      recetaBase,
      stockIndex
    );
    const ventaIds = Object.keys(requerido.ventaIds).filter(Boolean).join(', ');
    const detalleIds = requerido.detalleIds.filter(Boolean).sort().join(', ');
    const comentarioOrigen = 'Produccion automatica por venta V' + ventaIds;
    const produccionesMismas = produccionesAnteriores.filter(row => {
      const partes = texto_(row.Comentario_Produccion).split(' | ');
      return partes[0] === comentarioOrigen && partes[1] === detalleIds &&
        esMismaClaveProductoQTAS_(row.Producto_Estandar, row.Unidad, requerido.producto, requerido.unidad);
    });
    if (produccionesMismas.length > 1) {
      throw new Error('Hay producciones automaticas duplicadas para ' + detalleIds + '. Revisar antes de continuar.');
    }
    const produccion = registrarProduccionInternaQTAS_({
      ss: ss,
      producto: requerido.producto,
      unidad: requerido.unidad,
      cantidad: faltante,
      produccionIdExistente: produccionesMismas.length
        ? texto_(produccionesMismas[0].Produccion_ID) : '',
      fechaProduccion: requerido.fechaProduccion,
      comentarioProduccion: unirUnicos_([
        `Produccion automatica por venta V${ventaIds}`,
        detalleIds,
        receta.origen === 'Master' ? `Desde ${receta.masterItem}` : 'Desde receta base'
      ]),
      componentes: componentes,
      componentesProduccion: receta.componentes,
      ahora: new Date()
    });

    if (!produccion.ok) {
      throw new Error('No se completo el inventario de la produccion ' + produccion.produccionId);
    }
    resumen.producciones.push({
      produccionId: produccion.produccionId,
      producto: requerido.producto,
      cantidad: faltante,
      unidad: requerido.unidad,
      origen: receta.origen,
      masterItem: receta.masterItem || ''
    });
    resumen.faltantesFabricados = redondear_(resumen.faltantesFabricados + faltante);
    if (receta.origen === 'Master') {
      resumen.desdeMaster += 1;
    } else {
      resumen.desdeReceta += 1;
    }
  });

  return resumen;
}

function esProductoAutoproduciblePorVentaQTAS_(producto) {
  return (PRODUCTOS_AUTOPRODUCCION_VENTA_QTAS || []).some(item =>
    normalizarClaveTexto_(item) === normalizarClaveTexto_(producto)
  );
}

function construirIndiceStockInventarioQTAS_(rows) {
  return (rows || []).reduce((index, row) => {
    const key = claveControlInventarioQTAS_(row.tipoItem, row.item, row.unidad);
    if (key) index[key] = row;
    return index;
  }, {});
}

function construirRecetaAutoproduccionVentaQTAS_(producto, unidad, cantidad, recetaBase, stockIndex) {
  const masterItem = texto_((EXTRACTOS_MASTER_INVENTARIO_QTAS || {})[producto]);
  if (!masterItem) {
    return {
      origen: 'Receta',
      masterItem: '',
      componentes: recetaBase
    };
  }

  const keyMaster = claveControlInventarioQTAS_('Insumo', masterItem, 'g');
  const stockMaster = numero_(stockIndex[keyMaster] && stockIndex[keyMaster].stockActual);
  const cantidadMaster = redondear_(cantidad * numero_(CONTENIDO_UNIDAD_EXTRACTO_MASTER_QTAS));
  if (stockMaster + 0.009 < cantidadMaster) {
    return {
      origen: 'Receta',
      masterItem: masterItem,
      componentes: recetaBase
    };
  }

  const empaques = (recetaBase || []).filter(row => {
    if (normalizarTipoCompraItemQTAS_(row.tipoComponente) !== 'Insumo') return false;
    const item = normalizarClaveTexto_(row.itemComponente);
    return item !== normalizarClaveTexto_('Alcohol') && item !== normalizarClaveTexto_('Agua');
  });
  const componenteMaster = {
    producto: producto,
    unidadVenta: unidad,
    orden: 1,
    tipoComponente: 'Insumo',
    itemComponente: masterItem,
    cantidadComponente: numero_(CONTENIDO_UNIDAD_EXTRACTO_MASTER_QTAS),
    unidadComponente: 'g',
    mermaPct: 0
  };

  return {
    origen: 'Master',
    masterItem: masterItem,
    componentes: [componenteMaster].concat(empaques)
  };
}

function sincronizarInventarioDesdeProduccionDetalleQTAS_(context) {
  const settings = Object.assign({
    ss: SpreadsheetApp.getActive(),
    reconstruirSnapshot: true
  }, context || {});
  const ss = settings.ss || SpreadsheetApp.getActive();

  if (!sincronizacionInventarioHabilitadaQTAS_()) {
    return resultadoInventarioEnPausaQTAS_();
  }
  const movimientosRef = resolverHojaCanonicaOperativaQTAS_(ss, QTAS.sheets.inventarioMovimientos);
  if (!movimientosRef.ok) {
    return {
      ok: false,
      skipped: true,
      reason: movimientosRef.reason,
      movimientos: 0
    };
  }

  const movimientos = construirMovimientosInventarioDesdeProduccionDetalleRowsQTAS_(
    settings.detalleRows || [],
    settings.fechaProduccion
  );

  if (movimientos.length) {
    appendMovimientosInventarioQTAS_(movimientosRef.sheet, movimientosRef.headers, movimientos);
    if (settings.reconstruirSnapshot !== false) {
      actualizarSnapshotInventarioIncrementalQTAS_({
        ss: ss,
        movimientos: movimientos
      });
    }
  }

  return {
    ok: true,
    skipped: false,
    movimientos: movimientos.length
  };
}

function asegurarControlesInventarioBaseQTAS_(candidatosAdicionales, spreadsheet, options) {
  const settings = Object.assign({
    incluirModeloCompleto: true
  }, options || {});
  const ss = spreadsheet || SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(QTAS.sheets.inventarioControl);
  if (!sheet) return [];

  const headers = getHeaders_(sheet);
  const existentes = leerObjetosConMeta_(sheet);
  const index = construirIndiceControlesInventarioQTAS_(
    existentes.map(row => normalizarControlInventarioQTAS_(row))
  );
  const candidatosBase = settings.incluirModeloCompleto === false
    ? []
    : construirCandidatosControlInventarioQTAS_(ss);
  const candidatos = candidatosBase
    .concat((candidatosAdicionales || []).map(row => ({
      tipoItem: normalizarTipoCompraItemQTAS_(row.tipoItem || row.Tipo_Item),
      item: texto_(row.item || row.Item),
      unidad: normalizarUnidadCanonicaQTAS_(row.unidad || row.Unidad)
    })));
  const nuevos = [];
  let nextId = siguienteIdConPrefijo_(sheet, 'Control_ID', 'INVCTRL-', 4);

  candidatos.forEach(candidato => {
    const key = claveControlInventarioQTAS_(candidato.tipoItem, candidato.item, candidato.unidad);
    if (!candidato.item || !candidato.unidad || candidato.tipoItem === 'Gasto' || !key || index[key]) return;

    nuevos.push(filaDesdeHeaders_(headers, {
      Control_ID: nextId,
      Tipo_Item: candidato.tipoItem,
      Item: candidato.item,
      Unidad: candidato.unidad,
      Modo_Stock: obtenerModoStockPorDefectoInventarioQTAS_(candidato.tipoItem, candidato.item, candidato.unidad),
      Stock_Minimo: 0,
      Stock_Objetivo: 0,
      Activo: true,
      Nota: ''
    }));
    index[key] = true;
    nextId = siguienteIdConPrefijoDesdeValorQTAS_(nextId, 'INVCTRL-', 4);
  });

  if (nuevos.length) {
    escribirFilas_(sheet, nuevos);
  }

  return listarControlesInventarioQTAS_(ss);
}

function listarControlesInventarioQTAS_(spreadsheet) {
  const ss = spreadsheet || SpreadsheetApp.getActive();
  const ref = resolverHojaCanonicaOperativaQTAS_(ss, QTAS.sheets.inventarioControl);
  if (!ref.ok) return [];

  return leerObjetos_(ref.sheet)
    .map(row => normalizarControlInventarioQTAS_(row))
    .filter(row => row.item && row.unidad)
    .filter((row, index, all) => all.findIndex(candidate =>
      claveControlInventarioQTAS_(candidate.tipoItem, candidate.item, candidate.unidad) ===
      claveControlInventarioQTAS_(row.tipoItem, row.item, row.unidad)
    ) === index)
    .sort((a, b) => {
      if (a.tipoItem !== b.tipoItem) return a.tipoItem.localeCompare(b.tipoItem);
      if (a.item !== b.item) return a.item.localeCompare(b.item);
      return a.unidad.localeCompare(b.unidad);
    });
}

function listarSnapshotInventarioQTAS_(spreadsheet) {
  const ss = spreadsheet || SpreadsheetApp.getActive();
  const ref = resolverHojaCanonicaOperativaQTAS_(ss, QTAS.sheets.inventarioSnapshot);
  if (!ref.ok) return [];

  return leerObjetos_(ref.sheet)
    .map(row => ({
      inventarioId: texto_(row.Inventario_ID),
      tipoItem: normalizarTipoCompraItemQTAS_(row.Tipo_Item),
      item: texto_(row.Item),
      unidad: normalizarUnidadCanonicaQTAS_(row.Unidad),
      modoStock: normalizarModoStockInventarioQTAS_(row.Modo_Stock),
      entradas: redondear_(numero_(row.Entradas)),
      salidas: redondear_(numero_(row.Salidas)),
      stockActual: redondear_(numero_(row.Stock_Actual)),
      stockMinimo: redondear_(numero_(row.Stock_Minimo)),
      stockObjetivo: redondear_(numero_(row.Stock_Objetivo)),
      estadoStock: texto_(row.Estado_Stock) || 'OK',
      ultimoMovimiento: row.Ultimo_Movimiento ? fechaTextoPlanoQTAS_(row.Ultimo_Movimiento) : '',
      activo: estaActivo_(row.Activo),
      nota: texto_(row.Nota)
    }))
    .filter(row => row.item && row.unidad && row.activo)
    .sort((a, b) => {
      const prioridad = prioridadEstadoStockInventarioQTAS_(a.estadoStock) - prioridadEstadoStockInventarioQTAS_(b.estadoStock);
      if (prioridad !== 0) return prioridad;
      if (a.tipoItem !== b.tipoItem) return a.tipoItem.localeCompare(b.tipoItem);
      return a.item.localeCompare(b.item);
    });
}

function listarMovimientosInventarioRecientesQTAS_(spreadsheet) {
  const ss = spreadsheet || SpreadsheetApp.getActive();
  const ref = resolverHojaCanonicaOperativaQTAS_(ss, QTAS.sheets.inventarioMovimientos);
  if (!ref.ok) return [];

  return leerObjetos_(ref.sheet)
    .map(row => ({
      movimientoId: texto_(row.Movimiento_ID),
      fechaMovimiento: row.Fecha_Movimiento ? fechaInput_(row.Fecha_Movimiento) : '',
      fuenteTipo: texto_(row.Fuente_Tipo),
      fuenteId: texto_(row.Fuente_ID),
      operacion: texto_(row.Operacion),
      tipoItem: normalizarTipoCompraItemQTAS_(row.Tipo_Item),
      item: texto_(row.Item),
      cantidad: redondear_(numero_(row.Cantidad)),
      unidad: normalizarUnidadCanonicaQTAS_(row.Unidad),
      cantidadSignada: redondear_(numero_(row.Cantidad_Signada)),
      compraId: numero_(row.Compra_ID),
      ventaId: numero_(row.Venta_ID),
      produccionId: texto_(row.Produccion_ID),
      detalleId: texto_(row.Detalle_ID),
      nota: texto_(row.Nota)
    }))
    .filter(row => row.movimientoId)
    .sort((a, b) => {
      const fechaA = a.fechaMovimiento ? fecha_(a.fechaMovimiento) : new Date(0);
      const fechaB = b.fechaMovimiento ? fecha_(b.fechaMovimiento) : new Date(0);
      if (fechaA.getTime() !== fechaB.getTime()) return fechaB - fechaA;
      return rowSortDescQTAS_(a.movimientoId, b.movimientoId);
    })
    .slice(0, 30);
}

function listarProduccionesRecientesQTAS_(spreadsheet) {
  const ss = spreadsheet || SpreadsheetApp.getActive();
  const ref = resolverHojaCanonicaOperativaQTAS_(ss, QTAS.sheets.producciones);
  if (!ref.ok) return [];

  return leerObjetos_(ref.sheet)
    .filter(row => texto_(row.Produccion_ID) && !esRegistroAnulado_(row.Estado_Registro))
    .map(row => ({
      produccionId: texto_(row.Produccion_ID),
      fechaProduccion: fechaInput_(row.Fecha_Produccion),
      producto: texto_(row.Producto_Estandar),
      cantidad: redondear_(numero_(row.Cantidad_Producida)),
      unidad: normalizarUnidadCanonicaQTAS_(row.Unidad),
      comentario: texto_(row.Comentario_Produccion)
    }))
    .sort((a, b) => {
      const fechaA = fecha_(a.fechaProduccion);
      const fechaB = fecha_(b.fechaProduccion);
      if (fechaA.getTime() !== fechaB.getTime()) return fechaB - fechaA;
      return rowSortDescQTAS_(a.produccionId, b.produccionId);
    })
    .slice(0, 20);
}

function reconstruirSnapshotInventarioQTAS_(payload) {
  const settings = Object.assign({
    ss: SpreadsheetApp.getActive()
  }, payload || {});
  const ss = settings.ss || SpreadsheetApp.getActive();
  const snapshotRef = resolverHojaCanonicaOperativaQTAS_(ss, QTAS.sheets.inventarioSnapshot);
  if (!snapshotRef.ok) return [];

  const controles = settings.controles || listarControlesInventarioQTAS_(ss);
  const controlsIndex = construirIndiceControlesInventarioQTAS_(controles);
  const movimientos = settings.movimientos || leerObjetos_(ss.getSheetByName(QTAS.sheets.inventarioMovimientos));
  const rows = construirSnapshotInventarioQTAS_(movimientos, controlsIndex);

  escribirSnapshotInventarioDiferencialQTAS_(snapshotRef.sheet, snapshotRef.headers, rows);
  invalidarCacheDocumentoQTAS_(QTAS_INVENTARIO_DASHBOARD_CACHE_NAMESPACE);
  return rows;
}

// Solo para la vista derivada de inventario, nunca para el ledger. No borrar
// el cuerpo antes de escribir. Mantener el mismo orden que la reconstruccion.
function escribirSnapshotInventarioDiferencialQTAS_(sheet, headers, rows) {
  const before = leerObjetosConMeta_(sheet);
  const after = rows.map(row => filaDesdeHeaders_(headers, row));
  const previousByRow = new Map(before.map(row => [row.__rowNumber, filaDesdeHeaders_(headers, row)]));
  let start = 0;
  let pending = [];
  const flush = () => {
    if (pending.length) escribirFilasDesdeFilaQTAS_(sheet, start, pending);
    pending = [];
  };
  after.forEach((row, index) => {
    const rowNumber = index + 2;
    if (JSON.stringify(previousByRow.get(rowNumber)) === JSON.stringify(row)) { flush(); return; }
    if (!pending.length) start = rowNumber;
    pending.push(row);
  });
  flush();
  // Retirar exclusivamente filas sobrantes de la vista derivada.
  const stale = sheet.getLastRow() - (after.length + 1);
  if (stale > 0) sheet.getRange(after.length + 2, 1, stale, headers.length).clearContent();
}

function actualizarSnapshotInventarioIncrementalQTAS_(payload) {
  const settings = Object.assign({
    ss: SpreadsheetApp.getActive(),
    movimientos: []
  }, payload || {});
  const ss = settings.ss || SpreadsheetApp.getActive();
  const movimientos = settings.movimientos || [];
  const snapshotRef = resolverHojaCanonicaOperativaQTAS_(ss, QTAS.sheets.inventarioSnapshot);
  if (!snapshotRef.ok || !movimientos.length) return [];

  const controles = listarControlesInventarioQTAS_(ss);
  const controlesIndex = construirIndiceControlesInventarioQTAS_(controles);
  const rows = leerObjetos_(snapshotRef.sheet).map(row => Object.assign({}, row));
  const rowsPorClave = rows.reduce((index, row) => {
    const key = claveControlInventarioQTAS_(row.Tipo_Item, row.Item, row.Unidad);
    if (key) index[key] = row;
    return index;
  }, {});

  // A snapshot incompleto se recompone desde movimientos para no acumular un saldo incorrecto.
  const requiereReconstruccion = movimientos.some(movimiento => {
    const key = claveControlInventarioQTAS_(
      movimiento.Tipo_Item,
      movimiento.Item,
      movimiento.Unidad
    );
    const control = controlesIndex[key];
    return control && control.activo && control.modoStock !== 'NoControlado' && !rowsPorClave[key];
  });
  if (requiereReconstruccion) {
    return reconstruirSnapshotInventarioQTAS_({ ss: ss });
  }

  movimientos.forEach(movimiento => {
    const key = claveControlInventarioQTAS_(
      movimiento.Tipo_Item,
      movimiento.Item,
      movimiento.Unidad
    );
    const control = controlesIndex[key];
    const row = rowsPorClave[key];
    if (!control || !row || !control.activo || control.modoStock === 'NoControlado') return;

    const signada = redondear_(numero_(movimiento.Cantidad_Signada));
    const entradas = redondear_(numero_(row.Entradas) + Math.max(0, signada));
    const salidas = redondear_(numero_(row.Salidas) + Math.abs(Math.min(0, signada)));
    const fechaMovimiento = resolverFechaOperacion_(movimiento.Fecha_Movimiento, new Date());
    const fechaAnterior = row.Ultimo_Movimiento
      ? resolverFechaOperacion_(row.Ultimo_Movimiento, new Date(0))
      : null;

    Object.assign(row, {
      Inventario_ID: texto_(row.Inventario_ID) || `STK-${normalizarClaveProductoQTAS_(control.item, control.unidad)}`.slice(0, 99),
      Tipo_Item: control.tipoItem,
      Item: control.item,
      Unidad: control.unidad,
      Modo_Stock: control.modoStock,
      Entradas: entradas,
      Salidas: salidas,
      Stock_Actual: redondear_(entradas - salidas),
      Stock_Minimo: control.stockMinimo,
      Stock_Objetivo: control.stockObjetivo,
      Estado_Stock: clasificarEstadoStockInventarioQTAS_(entradas - salidas, control.stockMinimo, control.stockObjetivo),
      Ultimo_Movimiento: !fechaAnterior || fechaMovimiento > fechaAnterior
        ? fechaMovimiento
        : fechaAnterior,
      Activo: control.activo,
      Nota: control.nota
    });
  });

  rows.sort((a, b) => {
    const prioridad = prioridadEstadoStockInventarioQTAS_(a.Estado_Stock) - prioridadEstadoStockInventarioQTAS_(b.Estado_Stock);
    if (prioridad !== 0) return prioridad;
    if (texto_(a.Tipo_Item) !== texto_(b.Tipo_Item)) {
      return texto_(a.Tipo_Item).localeCompare(texto_(b.Tipo_Item));
    }
    return texto_(a.Item).localeCompare(texto_(b.Item));
  });

  sobrescribirObjetosHojaQTAS_(snapshotRef.sheet, snapshotRef.headers, rows);
  invalidarCacheDocumentoQTAS_(QTAS_INVENTARIO_DASHBOARD_CACHE_NAMESPACE);
  return rows;
}

function construirSnapshotInventarioQTAS_(movimientosRaw, controlsIndex) {
  const movimientos = (movimientosRaw || [])
    .map(row => ({
      fechaMovimiento: row.Fecha_Movimiento || row.fechaMovimiento || '',
      tipoItem: normalizarTipoCompraItemQTAS_(row.Tipo_Item || row.tipoItem),
      item: normalizarItemInventarioQTAS_(row.Tipo_Item || row.tipoItem, row.Item || row.item),
      unidad: normalizarUnidadCanonicaQTAS_(row.Unidad || row.unidad),
      cantidadSignada: redondear_(numero_(row.Cantidad_Signada || row.cantidadSignada))
    }))
    .filter(row => row.item && row.unidad && row.tipoItem);
  const keys = {};
  const movimientosPorClave = {};

  movimientos.forEach(row => {
    const key = claveControlInventarioQTAS_(row.tipoItem, row.item, row.unidad);
    if (!movimientosPorClave[key]) movimientosPorClave[key] = [];
    movimientosPorClave[key].push(row);
  });

  Object.keys(controlsIndex || {}).forEach(key => {
    const control = controlsIndex[key];
    if (!control || control.activo !== true) return;
    if (control.modoStock === 'NoControlado') return;
    keys[key] = true;
  });

  return Object.keys(keys)
    .map(key => construirFilaSnapshotInventarioQTAS_(key, movimientosPorClave[key] || [], controlsIndex))
    .filter(Boolean)
    .sort((a, b) => {
      if (texto_(a.Estado_Stock) !== texto_(b.Estado_Stock)) {
        return prioridadEstadoStockInventarioQTAS_(a.Estado_Stock) - prioridadEstadoStockInventarioQTAS_(b.Estado_Stock);
      }
      if (texto_(a.Tipo_Item) !== texto_(b.Tipo_Item)) {
        return texto_(a.Tipo_Item).localeCompare(texto_(b.Tipo_Item));
      }
      return texto_(a.Item).localeCompare(texto_(b.Item));
    });
}

function construirFilaSnapshotInventarioQTAS_(key, movimientos, controlsIndex) {
  const parts = texto_(key).split('|');
  if (parts.length < 3) return null;

  const tipoItem = parts[0];
  const item = parts[1];
  const unidad = parts[2];
  const control = obtenerControlInventarioEfectivoQTAS_(tipoItem, item, unidad, controlsIndex);
  if (control.modoStock === 'NoControlado') return null;

  const rows = movimientos || [];
  const entradas = redondear_(sumar_(rows.filter(row => numero_(row.cantidadSignada) > 0).map(row => row.cantidadSignada)));
  const salidas = redondear_(Math.abs(sumar_(rows.filter(row => numero_(row.cantidadSignada) < 0).map(row => row.cantidadSignada))));
  const stockActual = redondear_(entradas - salidas);
  const ultimaFecha = rows.length
    ? rows
      .map(row => resolverFechaOperacion_(row.fechaMovimiento, new Date(0)))
      .sort((a, b) => b - a)[0]
    : '';

  return {
    Inventario_ID: `STK-${normalizarClaveProductoQTAS_(item, unidad)}`.slice(0, 99),
    Tipo_Item: tipoItem,
    Item: item,
    Unidad: unidad,
    Modo_Stock: control.modoStock,
    Entradas: entradas,
    Salidas: salidas,
    Stock_Actual: stockActual,
    Stock_Minimo: control.stockMinimo,
    Stock_Objetivo: control.stockObjetivo,
    Estado_Stock: clasificarEstadoStockInventarioQTAS_(stockActual, control.stockMinimo, control.stockObjetivo),
    Ultimo_Movimiento: ultimaFecha || '',
    Activo: control.activo,
    Nota: control.nota
  };
}

function construirMovimientosInventarioDesdeComprasQTAS_(payload) {
  const settings = Object.assign({
    ss: SpreadsheetApp.getActive()
  }, payload || {});
  const ss = settings.ss || SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(QTAS.sheets.compraDetalle);
  const controlsIndex = construirIndiceControlesInventarioQTAS_(listarControlesInventarioQTAS_(ss));

  return leerObjetos_(sheet)
    .filter(row => texto_(row.Compra_Detalle_ID) && !esRegistroAnulado_(row.Estado_Registro))
    .reduce((acc, row) => acc.concat(
      construirMovimientosInventarioCompraDetalleQTAS_([row], {
        compraId: numero_(row.Compra_ID),
        fechaCompra: valorFechaCompraCanonicaQTAS_(row, new Date()),
        controlsIndex: controlsIndex
      })
    ), []);
}

function construirMovimientosInventarioCompraDetalleQTAS_(lineas, context) {
  const controlsIndex = context && context.controlsIndex
    ? context.controlsIndex
    : construirIndiceControlesInventarioQTAS_(listarControlesInventarioQTAS_());

  return (lineas || [])
    .filter(linea => !esRegistroAnulado_(linea.Estado_Registro))
    .filter(linea => normalizarTipoCompraItemQTAS_(linea.Tipo_Item) !== 'Gasto')
    .filter(linea => numero_(linea.Cantidad) > 0)
    .map(linea => {
      const tipoItem = normalizarTipoCompraItemQTAS_(linea.Tipo_Item);
      const item = texto_(linea.Item);
      const unidad = normalizarUnidadCanonicaQTAS_(linea.Unidad);
      const control = obtenerControlInventarioEfectivoQTAS_(tipoItem, item, unidad, controlsIndex);
      if (!control.activo || control.modoStock === 'NoControlado') return null;

      return crearMovimientoInventarioQTAS_({
        fechaMovimiento: context && context.fechaCompra ? context.fechaCompra : valorFechaCompraCanonicaQTAS_(linea, new Date()),
        fuenteTipo: 'Compra',
        fuenteId: texto_(linea.Compra_Detalle_ID),
        operacion: 'Entrada',
        tipoItem: tipoItem,
        item: item,
        cantidad: numero_(linea.Cantidad),
        unidad: unidad,
        compraId: context && context.compraId ? context.compraId : numero_(linea.Compra_ID),
        detalleId: texto_(linea.Compra_Detalle_ID),
        nota: texto_(linea.Comentario_Linea)
      });
    })
    .filter(Boolean);
}

function construirMovimientosInventarioDesdeProduccionesQTAS_(payload) {
  const settings = Object.assign({
    ss: SpreadsheetApp.getActive()
  }, payload || {});
  const ss = settings.ss || SpreadsheetApp.getActive();
  const detalleSheet = ss.getSheetByName(QTAS.sheets.produccionDetalle);

  return construirMovimientosInventarioDesdeProduccionDetalleRowsQTAS_(
    leerObjetos_(detalleSheet).filter(row => texto_(row.Produccion_Detalle_ID)),
    null
  );
}

function construirMovimientosInventarioDesdeProduccionDetalleRowsQTAS_(rows, fallbackDate) {
  return (rows || [])
    .map(row => {
      const cantidad = redondear_(Math.abs(numero_(row.Cantidad)));
      if (cantidad <= 0) return null;

      return crearMovimientoInventarioQTAS_({
        fechaMovimiento: row.Fecha_Produccion || fallbackDate || new Date(),
        fuenteTipo: 'Produccion',
        fuenteId: texto_(row.Produccion_Detalle_ID),
        operacion: texto_(row.Operacion) || 'Salida',
        tipoItem: normalizarTipoCompraItemQTAS_(row.Tipo_Item),
        item: texto_(row.Item),
        cantidad: cantidad,
        unidad: normalizarUnidadCanonicaQTAS_(row.Unidad),
        produccionId: texto_(row.Produccion_ID),
        detalleId: texto_(row.Produccion_Detalle_ID),
        nota: texto_(row.Nota)
      });
    })
    .filter(Boolean);
}

function construirMovimientosInventarioDesdeVentasQTAS_(payload) {
  const settings = Object.assign({
    ss: SpreadsheetApp.getActive()
  }, payload || {});
  const ss = settings.ss || SpreadsheetApp.getActive();
  const detalleSheet = ss.getSheetByName(QTAS.sheets.detalle);
  return construirMovimientosInventarioVentaLoteQTAS_(
    leerObjetos_(detalleSheet).filter(row => texto_(row.Detalle_ID) && !esRegistroAnulado_(row.Estado_Registro)),
    { ss: ss }
  );
}

function construirMovimientosInventarioVentaLoteQTAS_(detalleRows, payload) {
  const settings = Object.assign({
    ss: SpreadsheetApp.getActive()
  }, payload || {});
  const ss = settings.ss || SpreadsheetApp.getActive();
  const componentes = settings.componentes || leerComponentesProductoActivosQTAS_(ss);
  const reglas = settings.reglas || leerReglasCostoProductoActivasQTAS_(ss);
  const controlsIndex = settings.controlsIndex || construirIndiceControlesInventarioQTAS_(listarControlesInventarioQTAS_(ss));
  const disponibilidadCalcas = settings.limitarCalcas === true
    ? (settings.disponibilidadCalcas || construirDisponibilidadCalcasInventarioQTAS_(ss))
    : null;

  return (detalleRows || []).reduce((acc, row) => {
    const movimientos = construirMovimientosInventarioVentaDesdeDetalleQTAS_(row, {
      componentes: componentes,
      reglas: reglas,
      controlsIndex: controlsIndex
    });
    const ajustados = disponibilidadCalcas
      ? limitarMovimientosCalcasPorDisponibilidadQTAS_(movimientos, disponibilidadCalcas)
      : movimientos;
    return acc.concat(ajustados);
  }, []);
}

function construirMovimientosInventarioVentaDesdeDetalleQTAS_(row, context) {
  const detalleId = texto_(row && row.Detalle_ID);
  const producto = texto_(row && row.Producto_Estandar);
  const unidad = normalizarUnidadCanonicaQTAS_(row && row.Unidad);
  const cantidadVenta = redondear_(Math.max(0, numero_(row && row.Cantidad)));
  const fechaVenta = valorFechaVentaCanonicaQTAS_(row, new Date());
  if (!detalleId || !producto || !unidad || cantidadVenta <= 0 || esRegistroAnulado_(row && row.Estado_Registro)) {
    return [];
  }

  const control = obtenerControlInventarioEfectivoQTAS_('Producto', producto, unidad, context.controlsIndex);
  const movimientos = [];

  if (control.activo && control.modoStock !== 'NoControlado') {
    if (control.modoStock === 'Directo' || control.modoStock === 'Fabricado') {
      movimientos.push(crearMovimientoInventarioQTAS_({
        fechaMovimiento: fechaVenta,
        fuenteTipo: 'Venta',
        fuenteId: detalleId,
        operacion: 'Salida',
        tipoItem: 'Producto',
        item: producto,
        cantidad: cantidadVenta,
        unidad: unidad,
        ventaId: numero_(row && row.Venta_ID),
        detalleId: detalleId,
        nota: 'Salida por venta'
      }));
    } else if (control.modoStock === 'PorRecetaVenta') {
      movimientos.push.apply(movimientos, construirMovimientosBaseRecetaVentaQTAS_({
        producto: producto,
        unidad: unidad,
        cantidadVenta: cantidadVenta,
        fechaBase: fechaVenta,
        ventaId: numero_(row && row.Venta_ID),
        detalleId: detalleId,
        componentes: context.componentes,
        controlesIndex: context.controlsIndex
      }));
    }

    movimientos.push.apply(movimientos, construirMovimientosReglasVentaInventarioQTAS_({
      producto: producto,
      unidad: unidad,
      cantidadVenta: cantidadVenta,
      fechaBase: fechaVenta,
      ventaId: numero_(row && row.Venta_ID),
      detalleId: detalleId,
      reglas: context.reglas,
      controlesIndex: context.controlsIndex,
      componentes: context.componentes
    }));
  }

  return movimientos;
}

function construirMovimientosBaseRecetaVentaQTAS_(context) {
  const componentesProducto = (context.componentes || [])
    .filter(row =>
      esMismaClaveProductoQTAS_(row.producto, row.unidadVenta, context.producto, context.unidad)
    );

  return componentesProducto.reduce((acc, row) => acc.concat(
    construirMovimientosSalidaDesdeComponenteInventarioQTAS_(row, {
      multiplicador: context.cantidadVenta,
      fechaBase: context.fechaBase,
      fuenteTipo: 'Venta',
      fuenteId: context.detalleId,
      ventaId: context.ventaId,
      detalleId: context.detalleId,
      controlesIndex: context.controlesIndex,
      componentes: context.componentes,
      stack: [normalizarClaveProductoQTAS_(context.producto, context.unidad)],
      nota: 'Consumo por receta de venta'
    })
  ), []);
}

function construirMovimientosReglasVentaInventarioQTAS_(context) {
  const reglasAplicadas = seleccionarReglasCostoProductoQTAS_(
    context.producto,
    context.unidad,
    context.fechaBase,
    context.cantidadVenta,
    context.reglas || []
  );

  return reglasAplicadas.reduce((acc, row) => acc.concat(
    construirMovimientosSalidaDesdeComponenteInventarioQTAS_(row, {
      multiplicador: row.aplicacion === 'PorLinea' ? 1 : context.cantidadVenta,
      fechaBase: context.fechaBase,
      fuenteTipo: 'Venta',
      fuenteId: context.detalleId,
      ventaId: context.ventaId,
      detalleId: context.detalleId,
      controlesIndex: context.controlesIndex,
      componentes: context.componentes,
      stack: [normalizarClaveProductoQTAS_(context.producto, context.unidad)],
      nota: `Consumo por regla ${row.aplicacion || 'PorUnidad'}`
    })
  ), []);
}

function construirMovimientosSalidaDesdeComponenteInventarioQTAS_(row, context) {
  const cantidadAplicada = redondear_(
    numero_(row.cantidadComponente) *
    numero_(context.multiplicador) *
    (1 + Math.max(0, numero_(row.mermaPct)) / 100)
  );
  if (cantidadAplicada <= 0) return [];

  return expandirSalidaInventarioStockeableQTAS_({
    tipoItem: row.tipoComponente,
    item: row.itemComponente,
    cantidad: cantidadAplicada,
    unidad: row.unidadComponente,
    fechaBase: context.fechaBase,
    fuenteTipo: context.fuenteTipo,
    fuenteId: context.fuenteId,
    ventaId: context.ventaId || 0,
    detalleId: context.detalleId || '',
    produccionId: context.produccionId || '',
    controlesIndex: context.controlesIndex,
    componentes: context.componentes,
    stack: (context.stack || []).slice(),
    nota: context.nota
  });
}

function expandirSalidaInventarioStockeableQTAS_(context) {
  const tipoItem = normalizarTipoCompraItemQTAS_(context.tipoItem);
  const item = texto_(context.item);
  const unidad = normalizarUnidadCanonicaQTAS_(context.unidad);
  const cantidad = redondear_(Math.max(0, numero_(context.cantidad)));
  if (!item || !unidad || cantidad <= 0 || tipoItem === 'Gasto') return [];

  const control = obtenerControlInventarioEfectivoQTAS_(tipoItem, item, unidad, context.controlesIndex);
  if (!control.activo || control.modoStock === 'NoControlado') return [];

  if (tipoItem !== 'Producto' || control.modoStock === 'Directo' || control.modoStock === 'Fabricado') {
    return [crearMovimientoInventarioQTAS_({
      fechaMovimiento: context.fechaBase,
      fuenteTipo: context.fuenteTipo,
      fuenteId: context.fuenteId,
      operacion: 'Salida',
      tipoItem: tipoItem,
      item: item,
      cantidad: cantidad,
      unidad: unidad,
      ventaId: context.ventaId,
      detalleId: context.detalleId,
      produccionId: context.produccionId,
      nota: context.nota
    })];
  }

  const stack = (context.stack || []).slice();
  const currentKey = normalizarClaveProductoQTAS_(item, unidad);
  if (stack.indexOf(currentKey) >= 0) {
    return [crearMovimientoInventarioQTAS_({
      fechaMovimiento: context.fechaBase,
      fuenteTipo: context.fuenteTipo,
      fuenteId: context.fuenteId,
      operacion: 'Salida',
      tipoItem: tipoItem,
      item: item,
      cantidad: cantidad,
      unidad: unidad,
      ventaId: context.ventaId,
      detalleId: context.detalleId,
      produccionId: context.produccionId,
      nota: unirUnicos_([context.nota, 'Fallback por recursion'])
    })];
  }

  const componentes = (context.componentes || leerComponentesProductoActivosQTAS_())
    .filter(row => esMismaClaveProductoQTAS_(row.producto, row.unidadVenta, item, unidad));
  if (!componentes.length) {
    return [crearMovimientoInventarioQTAS_({
      fechaMovimiento: context.fechaBase,
      fuenteTipo: context.fuenteTipo,
      fuenteId: context.fuenteId,
      operacion: 'Salida',
      tipoItem: tipoItem,
      item: item,
      cantidad: cantidad,
      unidad: unidad,
      ventaId: context.ventaId,
      detalleId: context.detalleId,
      produccionId: context.produccionId,
      nota: unirUnicos_([context.nota, 'Fallback sin receta activa'])
    })];
  }

  return componentes.reduce((acc, row) => acc.concat(
    construirMovimientosSalidaDesdeComponenteInventarioQTAS_(row, {
      multiplicador: cantidad,
      fechaBase: context.fechaBase,
      fuenteTipo: context.fuenteTipo,
      fuenteId: context.fuenteId,
      ventaId: context.ventaId,
      detalleId: context.detalleId,
      produccionId: context.produccionId,
      controlesIndex: context.controlesIndex,
      componentes: context.componentes,
      stack: stack.concat([currentKey]),
      nota: context.nota
    })
  ), []);
}

function construirDetalleProduccionMaterializadoQTAS_(context) {
  const componentes = (context.componentesProduccion || context.componentes || [])
    .filter(row =>
      esMismaClaveProductoQTAS_(row.producto, row.unidadVenta, context.producto, context.unidad)
    );
  const controlsIndex = context.controlsIndex || construirIndiceControlesInventarioQTAS_(
    listarControlesInventarioQTAS_(context.ss)
  );
  const disponibilidadCalcas = context.disponibilidadCalcas || construirDisponibilidadCalcasInventarioQTAS_(context.ss);
  const rows = [{
    Produccion_Detalle_ID: produccionDetalleIdQTAS_(context.produccionId, 1),
    Produccion_ID: context.produccionId,
    Fecha_Produccion: context.fechaProduccion,
    Operacion: 'Entrada',
    Tipo_Item: 'Producto',
    Item: context.producto,
    Cantidad: context.cantidad,
    Unidad: context.unidad,
    Nota: unirUnicos_([context.comentario, 'Ingreso de producto terminado'])
  }];

  let correlativo = 2;
  componentes.forEach(row => {
    const movimientos = construirMovimientosSalidaDesdeComponenteInventarioQTAS_(row, {
      multiplicador: context.cantidad,
      fechaBase: context.fechaProduccion,
      fuenteTipo: 'Produccion',
      fuenteId: context.produccionId,
      produccionId: context.produccionId,
      controlesIndex: controlsIndex,
      componentes: context.componentes,
      stack: [normalizarClaveProductoQTAS_(context.producto, context.unidad)],
      nota: 'Consumo por produccion'
    });

    limitarMovimientosCalcasPorDisponibilidadQTAS_(movimientos, disponibilidadCalcas).forEach(mov => {
      rows.push({
        Produccion_Detalle_ID: produccionDetalleIdQTAS_(context.produccionId, correlativo++),
        Produccion_ID: context.produccionId,
        Fecha_Produccion: context.fechaProduccion,
        Operacion: 'Salida',
        Tipo_Item: mov.Tipo_Item,
        Item: mov.Item,
        Cantidad: Math.abs(numero_(mov.Cantidad)),
        Unidad: mov.Unidad,
        Nota: mov.Nota
      });
    });
  });

  return rows;
}

function construirDisponibilidadCalcasInventarioQTAS_(spreadsheet) {
  return (listarSnapshotInventarioQTAS_(spreadsheet) || []).reduce((index, row) => {
    if (!esCalcaInventarioQTAS_(row.item)) return index;
    const key = claveControlInventarioQTAS_(row.tipoItem, row.item, row.unidad);
    index[key] = Math.max(0, numero_(row.stockActual));
    return index;
  }, {});
}

function limitarMovimientosCalcasPorDisponibilidadQTAS_(movimientos, disponibilidad) {
  return (movimientos || []).reduce((rows, movimiento) => {
    const limitado = limitarMovimientoCalcaPorDisponibilidadQTAS_(movimiento, disponibilidad);
    if (limitado) rows.push(limitado);
    return rows;
  }, []);
}

function limitarMovimientoCalcaPorDisponibilidadQTAS_(movimiento, disponibilidad) {
  if (!movimiento || texto_(movimiento.Operacion) !== 'Salida' || !esCalcaInventarioQTAS_(movimiento.Item)) {
    return movimiento;
  }

  const key = claveControlInventarioQTAS_(movimiento.Tipo_Item, movimiento.Item, movimiento.Unidad);
  const disponible = Math.max(0, numero_(disponibilidad && disponibilidad[key]));
  const solicitado = Math.abs(numero_(movimiento.Cantidad));
  const aplicado = redondear_(Math.min(disponible, solicitado));
  if (aplicado <= 0.009) return null;

  disponibilidad[key] = redondear_(disponible - aplicado);
  return Object.assign({}, movimiento, {
    Cantidad: aplicado,
    Cantidad_Signada: redondear_(-aplicado),
    Nota: aplicado + 0.009 < solicitado
      ? unirUnicos_([movimiento.Nota, 'Calca parcial por stock disponible'])
      : movimiento.Nota
  });
}

function esCalcaInventarioQTAS_(item) {
  return normalizarClaveTexto_(item).indexOf('calca') === 0;
}

function appendMovimientosInventarioQTAS_(sheet, headers, rows) {
  if (!sheet || !headers || !headers.length || !rows || !rows.length) return;

  let nextId = siguienteIdConPrefijo_(sheet, 'Movimiento_ID', 'INV-', 6);
  const objects = rows.map(row => {
    const withId = Object.assign({}, row, {
      Movimiento_ID: nextId
    });
    nextId = siguienteIdConPrefijoDesdeValorQTAS_(nextId, 'INV-', 6);
    return withId;
  });

  escribirFilas_(sheet, objects.map(obj => filaDesdeHeaders_(headers, obj)));
}

function asignarIdsMovimientosInventarioQTAS_(rows) {
  let currentId = 'INV-000001';
  return (rows || []).map((row, index) => {
    if (index === 0) {
      currentId = 'INV-000001';
    } else {
      currentId = siguienteIdConPrefijoDesdeValorQTAS_(currentId, 'INV-', 6);
    }
    return Object.assign({}, row, {
      Movimiento_ID: currentId
    });
  });
}

function construirCandidatosControlInventarioQTAS_(ss) {
  const spreadsheet = ss || SpreadsheetApp.getActive();
  const mapa = {};
  const add = function(tipoItem, item, unidad) {
    const tipo = normalizarTipoCompraItemQTAS_(tipoItem);
    const nombre = normalizarItemInventarioQTAS_(tipo, item);
    const unidadCanonica = normalizarUnidadCanonicaQTAS_(unidad);
    if (!nombre || !unidadCanonica || tipo === 'Gasto') return;
    mapa[claveControlInventarioQTAS_(tipo, nombre, unidadCanonica)] = {
      tipoItem: tipo,
      item: nombre,
      unidad: unidadCanonica
    };
  };

  leerObjetos_(spreadsheet.getSheetByName(QTAS.sheets.productos))
    .filter(row => texto_(row.Producto_Estandar))
    .filter(row => estaActivo_(row.Activo))
    .forEach(row => add('Producto', row.Producto_Estandar, row.Unidad_Default));

  leerComponentesProductoActivosQTAS_(spreadsheet).forEach(row => {
    add(row.tipoComponente, row.itemComponente, row.unidadComponente);
  });

  leerReglasCostoProductoActivasQTAS_(spreadsheet).forEach(row => {
    add(row.tipoComponente, row.itemComponente, row.unidadComponente);
  });

  return Object.keys(mapa).map(key => mapa[key]);
}

function construirIndiceControlesInventarioQTAS_(rows) {
  return (rows || []).reduce((acc, row) => {
    const normalized = normalizarControlInventarioQTAS_(row);
    const key = claveControlInventarioQTAS_(normalized.tipoItem, normalized.item, normalized.unidad);
    if (key && !acc[key]) {
      acc[key] = normalized;
    }
    return acc;
  }, {});
}

function obtenerControlInventarioEfectivoQTAS_(tipoItem, item, unidad, controlsIndex) {
  const key = claveControlInventarioQTAS_(tipoItem, item, unidad);
  const existente = controlsIndex && controlsIndex[key] ? controlsIndex[key] : null;
  if (existente) return existente;

  const tipo = normalizarTipoCompraItemQTAS_(tipoItem);
  const nombre = texto_(item);
  const unidadCanonica = normalizarUnidadCanonicaQTAS_(unidad);

  return {
    controlId: '',
    tipoItem: tipo,
    item: nombre,
    unidad: unidadCanonica,
    modoStock: obtenerModoStockPorDefectoInventarioQTAS_(tipo, nombre, unidadCanonica),
    stockMinimo: 0,
    stockObjetivo: 0,
    activo: tipo !== 'Gasto',
    nota: ''
  };
}

function normalizarControlInventarioQTAS_(row) {
  return {
    controlId: texto_(row.Control_ID || row.controlId),
    tipoItem: normalizarTipoCompraItemQTAS_(row.Tipo_Item || row.tipoItem),
    item: normalizarItemInventarioQTAS_(row.Tipo_Item || row.tipoItem, row.Item || row.item),
    unidad: normalizarUnidadCanonicaQTAS_(row.Unidad || row.unidad),
    modoStock: normalizarModoStockInventarioQTAS_(row.Modo_Stock || row.modoStock),
    stockMinimo: redondear_(Math.max(0, numero_(row.Stock_Minimo || row.stockMinimo))),
    stockObjetivo: redondear_(Math.max(0, numero_(row.Stock_Objetivo || row.stockObjetivo))),
    activo: estaActivo_(row.Activo !== undefined ? row.Activo : row.activo),
    nota: texto_(row.Nota || row.nota)
  };
}

function normalizarModoStockInventarioQTAS_(value) {
  const key = normalizarClaveTexto_(value);
  if (!key) return 'Directo';
  if (key === normalizarClaveTexto_('Directo')) return 'Directo';
  if (key === normalizarClaveTexto_('Fabricado')) return 'Fabricado';
  if (key === normalizarClaveTexto_('PorRecetaVenta') || key === normalizarClaveTexto_('Por receta venta')) {
    return 'PorRecetaVenta';
  }
  if (key === normalizarClaveTexto_('NoControlado') || key === normalizarClaveTexto_('No controlado')) {
    return 'NoControlado';
  }
  return 'Directo';
}

function obtenerModoStockPorDefectoInventarioQTAS_(tipoItem, item, unidad) {
  const tipo = normalizarTipoCompraItemQTAS_(tipoItem);
  const producto = texto_(item);
  const unidadCanonica = normalizarUnidadCanonicaQTAS_(unidad);

  if (tipo === 'Gasto') return 'NoControlado';
  if (tipo === 'Insumo') return 'Directo';
  if (PRODUCTOS_RECETA_VENTA_INVENTARIO_QTAS.some(nombre =>
    normalizarClaveTexto_(nombre) === normalizarClaveTexto_(producto)
  )) {
    return 'PorRecetaVenta';
  }
  if (PRODUCTOS_FABRICADOS_INVENTARIO_QTAS.some(nombre =>
    normalizarClaveTexto_(nombre) === normalizarClaveTexto_(producto)
  )) {
    return 'Fabricado';
  }
  return unidadCanonica ? 'Directo' : 'NoControlado';
}

// Identidad estable del insumo, independiente de tildes en registros historicos.
// No cambiamos filas del libro: el ledger conserva trazabilidad y el snapshot agrega ambas variantes.
function normalizarItemInventarioQTAS_(tipoItem, item) {
  const nombre = texto_(item);
  if (
    normalizarTipoCompraItemQTAS_(tipoItem) === 'Insumo' &&
    normalizarClaveTexto_(nombre) === 'capsulas'
  ) {
    return 'Cápsulas';
  }
  return nombre;
}

function claveControlInventarioQTAS_(tipoItem, item, unidad) {
  return [
    normalizarTipoCompraItemQTAS_(tipoItem),
    normalizarItemInventarioQTAS_(tipoItem, item),
    normalizarUnidadCanonicaQTAS_(unidad)
  ].join('|');
}

function crearMovimientoInventarioQTAS_(context) {
  const operacion = texto_(context.operacion) === 'Entrada' ? 'Entrada' : 'Salida';
  const cantidad = redondear_(Math.abs(numero_(context.cantidad)));
  const cantidadSignada = operacion === 'Entrada' ? cantidad : redondear_(-cantidad);

  return {
    Movimiento_ID: '',
    Fecha_Movimiento: resolverFechaOperacion_(context.fechaMovimiento, new Date()),
    Fuente_Tipo: texto_(context.fuenteTipo),
    Fuente_ID: texto_(context.fuenteId),
    Operacion: operacion,
    Tipo_Item: normalizarTipoCompraItemQTAS_(context.tipoItem),
    Item: normalizarItemInventarioQTAS_(context.tipoItem, context.item),
    Cantidad: cantidad,
    Unidad: normalizarUnidadCanonicaQTAS_(context.unidad),
    Cantidad_Signada: cantidadSignada,
    Compra_ID: numero_(context.compraId),
    Venta_ID: numero_(context.ventaId),
    Produccion_ID: texto_(context.produccionId),
    Detalle_ID: texto_(context.detalleId),
    Nota: texto_(context.nota)
  };
}

function sincronizacionInventarioHabilitadaQTAS_() {
  return normalizarClaveTexto_(
    PropertiesService.getScriptProperties().getProperty('QTAS_INVENTORY_SYNC_MODE')
  ) !== 'cargahistorica';
}

function establecerSincronizacionInventarioQTAS_(habilitada) {
  const properties = PropertiesService.getScriptProperties();
  if (habilitada) {
    properties.deleteProperty('QTAS_INVENTORY_SYNC_MODE');
  } else {
    properties.setProperty('QTAS_INVENTORY_SYNC_MODE', 'CargaHistorica');
  }
  invalidarCacheDocumentoQTAS_(QTAS_INVENTARIO_DASHBOARD_CACHE_NAMESPACE);
  return estadoSincronizacionInventarioQTAS();
}

function resultadoInventarioEnPausaQTAS_() {
  return {
    ok: true,
    skipped: true,
    paused: true,
    reason: 'Inventario en pausa para carga historica.',
    movimientos: 0
  };
}

function clasificarEstadoStockInventarioQTAS_(stockActual, stockMinimo, stockObjetivo) {
  const stock = redondear_(numero_(stockActual));
  const minimo = redondear_(Math.max(0, numero_(stockMinimo)));
  const objetivo = redondear_(Math.max(0, numero_(stockObjetivo)));

  if (stock <= 0.009) return 'Sin stock';
  if (minimo > 0 && stock <= minimo + 0.009) return 'Bajo minimo';
  if (objetivo > 0 && stock < objetivo - 0.009) return 'Por reponer';
  return 'OK';
}

function prioridadEstadoStockInventarioQTAS_(estado) {
  const key = texto_(estado);
  if (key === 'Sin stock') return 0;
  if (key === 'Bajo minimo') return 1;
  if (key === 'Por reponer') return 2;
  return 3;
}

function produccionDetalleIdQTAS_(produccionId, correlativo) {
  return [
    'PRDDET',
    texto_(produccionId).replace(/[^A-Za-z0-9]+/g, ''),
    String(correlativo).padStart(3, '0')
  ].join('-').slice(0, 99);
}

function rowSortDescQTAS_(a, b) {
  return texto_(b).localeCompare(texto_(a));
}
