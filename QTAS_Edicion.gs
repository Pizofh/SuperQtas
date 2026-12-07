// Edicion controlada de operaciones recientes. Mantiene los IDs y conserva
// respaldo verificado antes de alterar datos comerciales.
function versionOperacionEdicionQTAS_(cabecera, detalle, pagos) {
  const plano = row => {
    const copy = Object.assign({}, row);
    delete copy.__rowNumber;
    return copy;
  };
  const contenido = JSON.stringify({
    cabecera: plano(cabecera),
    detalle: (detalle || []).map(plano),
    pagos: (pagos || []).map(plano)
  });
  return Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, contenido)
  );
}

function planEdicionPorIdQTAS_(sheet, existentes, nuevas, idHeader) {
  return planificarSincronizacionPorIdQTAS_(sheet, getHeaders_(sheet), existentes, nuevas, idHeader);
}

function obtenerCompraParaEdicionQTAS(payload) {
  const compraId = numero_(payload && payload.compraId);
  if (compraId <= 0) throw new Error('Falta el ID de la compra.');
  const ss = validarModeloSoloLecturaQTAS_({
    sheetNames: [QTAS.sheets.compras, QTAS.sheets.compraDetalle, QTAS.sheets.compraOrigenesFondos],
    validarConfig: false
  });
  if (!listarComprasRecientesQTAS_().some(row => row.compraId === compraId)) {
    throw new Error('Solo se permite editar compras recientes.');
  }
  const compra = leerObjetos_(ss.getSheetByName(QTAS.sheets.compras))
    .find(row => numero_(row.Compra_ID) === compraId && !esRegistroAnulado_(row.Estado_Registro));
  if (!compra) throw new Error('Compra inexistente o anulada.');
  const detalle = leerObjetosPorIdNumericoQTAS_(ss.getSheetByName(QTAS.sheets.compraDetalle), 'Compra_ID', compraId)
    .filter(row => !esRegistroAnulado_(row.Estado_Registro))
    .sort((a, b) => texto_(a.Compra_Detalle_ID).localeCompare(texto_(b.Compra_Detalle_ID)));
  const origenes = leerObjetosPorIdNumericoQTAS_(ss.getSheetByName(QTAS.sheets.compraOrigenesFondos), 'Compra_ID', compraId);
  const origen = origenes[0];
  return {
    ok: true, compraId: compraId,
    version: versionOperacionEdicionQTAS_(compra, detalle, origenes),
    fechaCompra: fechaInput_(compra.Fecha_Compra),
    proveedor: texto_(compra.Proveedor),
    medioPago: texto_(compra.Medio_Pago),
    comentarioCompra: texto_(compra.Comentario_Compra),
    origenFondos: texto_(origen && origen.Origen_Fondos),
    pendienteCuadre: esPendienteCuadreCompraQTAS_(leerCuadreCompraQTAS_(ss, compraId)),
    lineas: detalle.map(row => ({
      tipoItem: texto_(row.Tipo_Item), item: texto_(row.Item),
      cantidad: numero_(row.Cantidad), unidad: texto_(row.Unidad),
      costoTotalLinea: numero_(row.Costo_Total_Linea),
      impactaCosto: estaActivo_(row.Impacta_Costo),
      comentarioLinea: texto_(row.Comentario_Linea)
    }))
  };
}

function editarCompraQTAS(payload) {
  const performance = crearPerfilRendimientoQTAS_('editarCompraQTAS');
  try {
    if (!payload || !texto_(payload.version) || numero_(payload.compraId) <= 0) throw new Error('Abre primero la compra desde Editar.');
    validarCompraQTAS_(payload);
    const result = intentarEdicionCompraAdministrativaQTAS_(payload, performance) ||
      medirBloqueRendimientoQTAS_(performance, 'edicionEstructural', () => editarCompraCompletaQTAS_(payload));
    result.performance = finalizarPerfilRendimientoQTAS_(performance, { selective: Boolean(result.selective) });
    return result;
  } catch (error) {
    finalizarPerfilRendimientoQTAS_(performance, { error: error.message });
    throw error;
  }
}

function editarCompraCompletaQTAS_(payload) {
  const compraId = numero_(payload && payload.compraId);
  const version = texto_(payload && payload.version);
  if (!version || compraId <= 0) throw new Error('Abre primero la compra desde Editar.');
  validarCompraQTAS_(payload);
  return withScriptLock_('editar compra reciente', () => {
    const ss = validarModeloSoloLecturaQTAS_({
      sheetNames: [QTAS.sheets.compras, QTAS.sheets.compraDetalle, QTAS.sheets.compraOrigenesFondos,
        QTAS.sheets.costosReferencia, QTAS.sheets.inventarioMovimientos, QTAS.sheets.inventarioSnapshot],
      validarConfig: false
    });
    if (!listarComprasRecientesQTAS_().some(row => row.compraId === compraId)) {
      throw new Error('La compra ya no esta entre las recientes.');
    }
    if (leerColaPostCompraQTAS_().some(row =>
        texto_(row.spreadsheetId) === ss.getId() && numero_(row.compraId) === compraId)) {
      throw new Error('Espera a que termine el postproceso de esta compra antes de editar.');
    }
    const comprasSheet = ss.getSheetByName(QTAS.sheets.compras);
    const detalleSheet = ss.getSheetByName(QTAS.sheets.compraDetalle);
    const origenSheet = ss.getSheetByName(QTAS.sheets.compraOrigenesFondos);
    const original = leerObjetosConMeta_(comprasSheet)
      .find(row => numero_(row.Compra_ID) === compraId && !esRegistroAnulado_(row.Estado_Registro));
    const anteriores = leerObjetosPorIdNumericoQTAS_(detalleSheet, 'Compra_ID', compraId)
      .filter(row => !esRegistroAnulado_(row.Estado_Registro))
      .sort((a, b) => texto_(a.Compra_Detalle_ID).localeCompare(texto_(b.Compra_Detalle_ID)));
    const prevOrigen = leerObjetosPorIdNumericoQTAS_(origenSheet, 'Compra_ID', compraId);
    if (!original || versionOperacionEdicionQTAS_(original, anteriores, prevOrigen) !== version) {
      throw new Error('La compra cambio desde que abriste el editor. Recarga antes de continuar.');
    }
    const medioPago = normalizarMedioPagoQTAS_(payload.medioPago);
    if (!leerMediosPagoConfiguradosQTAS_().some(row =>
      row.activo && normalizarClaveTexto_(row.medioPago) === normalizarClaveTexto_(medioPago))) {
      throw new Error('Medio de pago inactivo.');
    }
    const ahora = new Date();
    const fechaBase = resolverFechaOperacion_(payload.fechaCompra, ahora);
    const fechaCompra = combinarFechaYHora_(fechaBase, original.Fecha_Compra || ahora);
    const productosActivos = leerProductosActivosCompraQTAS_(ss);
    const productos = construirIndiceProductosCompraQTAS_(productosActivos);
    const catalogo = construirIndiceItemsSugeridosCompraQTAS_(
      construirItemsSugeridosComprasQTAS_(productosActivos,
        listarCostosVigentesQTAS_(), { ss: ss })
    );
    const nuevas = payload.lineas.map((linea, index) => prepararLineaCompraQTAS_({
      compraId: compraId, fechaCompra: fechaCompra, proveedor: texto_(payload.proveedor),
      linea: linea, index: index, productosActivosIndex: productos, itemsCatalogoIndex: catalogo
    }));
    const totalCompra = redondear_(sumar_(nuevas.map(row => row.Costo_Total_Linea)));
    const cuadreAnterior = leerCuadreCompraQTAS_(ss, compraId);
    const fondos = preservarFondosEdicionCompraQTAS_(original, anteriores, nuevas, prevOrigen, payload, cuadreAnterior);
    const origenes = fondos.conservar ? { rows: prevOrigen } : construirFilasCompraOrigenesFondosQTAS_({
      compraId: compraId, fechaCompra: fechaBase,
      origenFondos: normalizarOrigenFondosQTAS_(payload.origenFondos),
      lineas: nuevas, comentarioCompra: texto_(payload.comentarioCompra)
    });
    const actualizada = Object.assign({}, original, {
      Fecha_Compra: fechaCompra, Proveedor: texto_(payload.proveedor),
      Items_Resumen: resumenItemsCompraQTAS_(nuevas),
      Total_Compra: totalCompra, Medio_Pago: medioPago,
      Comentario_Compra: texto_(payload.comentarioCompra)
    });
    const planes = [
      planEdicionPorIdQTAS_(comprasSheet, [original], [actualizada], 'Compra_ID'),
      planEdicionPorIdQTAS_(detalleSheet, anteriores, nuevas, 'Compra_Detalle_ID'),
      planEdicionPorIdQTAS_(origenSheet, prevOrigen, origenes.rows, 'Compra_Origen_ID')
    ];
    const stockHaCambiado = fechaInput_(original.Fecha_Compra) !== fechaInput_(fechaCompra) ||
      anteriores.length !== nuevas.length || anteriores.some((row, index) => {
        const next = nuevas[index];
        return !igualesEdicionQTAS_([texto_(row.Compra_Detalle_ID), texto_(row.Tipo_Item), texto_(row.Item), texto_(row.Unidad), numero_(row.Cantidad), texto_(row.Comentario_Linea)],
          [texto_(next.Compra_Detalle_ID), texto_(next.Tipo_Item), texto_(next.Item), texto_(next.Unidad), numero_(next.Cantidad), texto_(next.Comentario_Linea)]);
      });
    const costosAfectados = clavesCostoCompraAfectadasQTAS_(anteriores.concat(nuevas,
      leerObjetosPorIdNumericoQTAS_(ss.getSheetByName(QTAS.sheets.costosReferencia), 'Compra_ID', compraId)));
    const backup = crearBackupEdicionConLockQTAS_();
    if (!backup || !backup.ok || !backup.backupFileId) throw new Error('No se pudo verificar el respaldo de la edicion.');
    if (payload.pendienteCuadre === true || fondos.ajuste) hojaCuadreComprasQTAS_(ss, true);
    // Registrar el ajuste antes de modificar importes. Si falla la edicion,
    // queda un pendiente revisable, nunca una diferencia sin seguimiento.
    if (fondos.ajuste) guardarPendienteCuadreCompraQTAS_(ss, compraId, true, false, ahora, true);
    // Retirar solo los movimientos de ESTA compra si cambio su fuente.
    if (stockHaCambiado) eliminarMovimientosInventarioPorFuentesQTAS_({ ss: ss, compraId: compraId });
    planes.forEach(ejecutarSincronizacionPorIdQTAS_);
    reconstruirCostosReferenciaDesdeFuentesQTAS_({ ss: ss, claves: costosAfectados });
    const postProceso = encolarPostProcesoCompraQTAS_({
      spreadsheetId: ss.getId(), compraId: compraId, programar: true, forzarCostos: true
    });
    const pendienteCuadre = guardarPendienteCuadreCompraQTAS_(ss, compraId, payload.pendienteCuadre, false, ahora, fondos.ajuste);
    limpiarCachesEjecucionQTAS_();
    return {
      ok: true, compraId: compraId, totalCompra: totalCompra, pendienteCuadre: pendienteCuadre, ajustePendiente: fondos.ajuste,
      diferenciaPendiente: fondos.conservar ? redondear_(totalCompra - sumar_(prevOrigen.map(row => numero_(row.Monto_Asignado)))) : 0,
      backupId: backup.backupFileId,
      postProceso: postProceso, compraReciente: resumenCompraRecienteQTAS_(actualizada,
        leerOrigenesFondosPorCompraQTAS_(origenes.rows)[compraId])
    };
  });
}

function obtenerVentaParaEdicionQTAS(payload) {
  const ventaId = numero_(payload && payload.ventaId);
  if (ventaId <= 0) throw new Error('Falta el ID de la venta.');
  const ss = validarModeloSoloLecturaQTAS_({
    sheetNames: [QTAS.sheets.ventas, QTAS.sheets.detalle, QTAS.sheets.pagos],
    validarConfig: false
  });
  if (!listarVentasRecientesDirectasQTAS_(ss).some(row => row.ventaId === ventaId)) {
    throw new Error('Solo se permite editar ventas recientes.');
  }
  const venta = leerObjetos_(ss.getSheetByName(QTAS.sheets.ventas))
    .find(row => numero_(row.Venta_ID) === ventaId && !esRegistroAnulado_(row.Estado_Registro));
  if (!venta) throw new Error('Venta inexistente o anulada.');
  const detalle = leerObjetosPorIdNumericoQTAS_(ss.getSheetByName(QTAS.sheets.detalle), 'Venta_ID', ventaId)
    .filter(row => !esRegistroAnulado_(row.Estado_Registro))
    .sort((a, b) => texto_(a.Detalle_ID).localeCompare(texto_(b.Detalle_ID)));
  const pagos = leerObjetosPorIdNumericoQTAS_(ss.getSheetByName(QTAS.sheets.pagos), 'Venta_ID', ventaId)
    .filter(row => !esRegistroAnulado_(row.Estado_Registro))
    .sort((a, b) => texto_(a.Pago_ID).localeCompare(texto_(b.Pago_ID)));
  return {
    ok: true, ventaId: ventaId, version: versionOperacionEdicionQTAS_(venta, detalle, pagos),
    fechaVenta: fechaInput_(venta.Fecha_Venta),
    cliente: { clienteId: texto_(venta.Cliente_ID), nombre: texto_(venta.Nombre) },
    comentarioVenta: texto_(venta.Comentario_Venta),
    pendienteCuadre: normalizarEstadoCuadreVentaQTAS_((leerCuadreVentaFormularioQTAS_(ss, ventaId) || {}).Estado_Cuadre) === QTAS.status.cuadre.pendiente,
    lineas: detalle.map(row => ({
      producto: texto_(row.Producto_Estandar),
      cantidad: numero_(row.Cantidad), unidad: texto_(row.Unidad),
      precioVendidoUnitario: numero_(row.Precio_Vendido_Unitario),
      descuentoLinea: numero_(row.Descuento_Linea),
      comentarioLinea: texto_(row.Comentario_Linea)
    })),
    pagos: pagos.map(row => ({
      pagoId: texto_(row.Pago_ID),
      fechaPago: fechaInput_(row.Fecha_Pago),
      medio: texto_(row.Medio_Pago),
      monto: numero_(row.Monto_Pago),
      comentarioPago: texto_(row.Comentario_Pago)
    }))
  };
}

function editarVentaQTAS(payload) {
  const performance = crearPerfilRendimientoQTAS_('editarVentaQTAS');
  try {
    if (!payload || !texto_(payload.version) || numero_(payload.ventaId) <= 0) throw new Error('Abre primero la venta desde Editar.');
    validarVenta_(payload);
    const result = intentarEdicionVentaAdministrativaQTAS_(payload, performance) ||
      medirBloqueRendimientoQTAS_(performance, 'edicionEstructural', () => editarVentaCompletaQTAS_(payload));
    result.performance = finalizarPerfilRendimientoQTAS_(performance, { selective: Boolean(result.selective) });
    return result;
  } catch (error) {
    finalizarPerfilRendimientoQTAS_(performance, { error: error.message });
    throw error;
  }
}

function editarVentaCompletaQTAS_(payload) {
  const ventaId = numero_(payload && payload.ventaId);
  const version = texto_(payload && payload.version);
  if (!version || ventaId <= 0) throw new Error('Abre primero la venta desde Editar.');
  validarVenta_(payload);
  return withScriptLock_('editar venta reciente', () => {
    const ss = validarModeloSoloLecturaQTAS_({
      sheetNames: [QTAS.sheets.ventas, QTAS.sheets.detalle, QTAS.sheets.pagos,
        QTAS.sheets.distribucionIngresos, QTAS.sheets.inventarioMovimientos,
        QTAS.sheets.inventarioSnapshot], validarConfig: false
    });
    if (!listarVentasRecientesDirectasQTAS_(ss).some(row => row.ventaId === ventaId)) {
      throw new Error('La venta ya no esta entre las recientes.');
    }
    if (leerColaPostVentaQTAS_().some(row =>
        texto_(row.spreadsheetId) === ss.getId() && numero_(row.ventaId) === ventaId)) {
      throw new Error('Espera a que termine el postproceso de esta venta antes de editar.');
    }
    const ventasSheet = ss.getSheetByName(QTAS.sheets.ventas);
    const detalleSheet = ss.getSheetByName(QTAS.sheets.detalle);
    const pagosSheet = ss.getSheetByName(QTAS.sheets.pagos);
    const original = leerObjetosConMeta_(ventasSheet)
      .find(row => numero_(row.Venta_ID) === ventaId && !esRegistroAnulado_(row.Estado_Registro));
    const anteriores = leerObjetosPorIdNumericoQTAS_(detalleSheet, 'Venta_ID', ventaId)
      .filter(row => !esRegistroAnulado_(row.Estado_Registro))
      .sort((a, b) => texto_(a.Detalle_ID).localeCompare(texto_(b.Detalle_ID)));
    const pagosAnteriores = leerObjetosPorIdNumericoQTAS_(pagosSheet, 'Venta_ID', ventaId)
      .filter(row => !esRegistroAnulado_(row.Estado_Registro))
      .sort((a, b) => texto_(a.Pago_ID).localeCompare(texto_(b.Pago_ID)));
    if (!original || versionOperacionEdicionQTAS_(original, anteriores, pagosAnteriores) !== version) {
      throw new Error('La venta cambio desde que abriste el editor. Recarga antes de continuar.');
    }
    // Los pagos con su propia trazabilidad conservan IDs y fechas.
    if ((payload.pagos || []).length !== pagosAnteriores.length) {
      throw new Error('No agregues ni quites pagos en Editar; usa el modulo de pagos pendientes.');
    }
    const pagosPreparadosInput = ordenarPagosEdicionQTAS_(payload.pagos || [], pagosAnteriores).map((pago, index) =>
      Object.assign({}, pago, { fechaPago: pagosAnteriores[index].Fecha_Pago })
    );
    const ahora = new Date();
    const fechaBase = resolverFechaOperacion_(payload.fechaVenta, ahora);
    const fechaVenta = combinarFechaYHora_(fechaBase, original.Fecha_Venta || ahora);
    // resolverCliente puede insertar un cliente; el respaldo debe precederlo.
    const backup = crearBackupEdicionConLockQTAS_();
    if (!backup || !backup.ok || !backup.backupFileId) throw new Error('No se pudo verificar el respaldo de la edicion.');
    const cliente = resolverClienteQTAS_(
      Object.assign({}, payload.cliente || {}, {
        confirmadoCatalogo: Boolean(payload.cliente && payload.cliente.clienteId)
      }),
      ahora, { ss: ss }
    );
    const priceCache = cargarPreciosReferenciaEnMemoria_();
    const distributionCache = cargarReglasDistribucionEnMemoria_();
    const mismaFecha = fechaInput_(original.Fecha_Venta) === fechaInput_(fechaVenta);
    const regla = mismaFecha ? { reglaId: original.Regla_Distribucion_Venta_ID, steve: original.Steve_Pct_Venta,
      majo: original.Majo_Pct_Venta, mush: original.Mush_Pct_Venta }
      : obtenerSnapshotDistribucionDesdeCache_(distributionCache, fechaVenta);
    const preparadas = payload.lineas.map((linea, index) => prepararLineaVentaQTAS_({
      linea: linea, index: index, ventaId: ventaId, fechaVenta: fechaVenta,
      clienteId: cliente.clienteId, clienteNombre: cliente.nombre,
      priceCache: priceCache, creadoEn: ahora
    }));
    const nuevos = preparadas.map((item, index) => {
      const row = item.row;
      const anterior = anteriores[index];
      if (mismaFecha && anterior && texto_(anterior.Detalle_ID) === texto_(row.Detalle_ID) &&
          texto_(anterior.Producto_Estandar) === texto_(row.Producto_Estandar) && texto_(anterior.Unidad) === texto_(row.Unidad)) {
        row.Precio_Lista = anterior.Precio_Lista;
      }
      return row;
    });
    if (pagosPreparadosInput.some(pago => numero_(pago.monto) <= 0)) throw new Error('Los pagos existentes deben conservar un monto positivo.');
    const mediosActivos = leerMediosPagoConfiguradosQTAS_();
    pagosPreparadosInput.forEach((pago, index) => {
      pago.medio = medioPagoValidoEdicionQTAS_(pago.medio, pagosAnteriores[index].Medio_Pago, mediosActivos);
    });
    const pagados = prepararPagosVentaQTAS_({
      ventaId: ventaId, nombre: cliente.nombre, pagos: pagosPreparadosInput,
      fechaPagoDefault: fechaVenta, distributionCache: distributionCache, creadoEn: ahora
    });
    const pagosNuevos = pagados.rows.map((row, index) => Object.assign({}, row, {
      Pago_ID: texto_(pagosAnteriores[index].Pago_ID),
      Fecha_Pago: pagosAnteriores[index].Fecha_Pago,
      Regla_Distribucion_Pago_ID: pagosAnteriores[index].Regla_Distribucion_Pago_ID,
      Steve_Pct_Pago: pagosAnteriores[index].Steve_Pct_Pago,
      Majo_Pct_Pago: pagosAnteriores[index].Majo_Pct_Pago,
      Mush_Pct_Pago: pagosAnteriores[index].Mush_Pct_Pago
    }));
    const total = redondear_(sumar_(preparadas.map(row => row.subtotalNeto)));
    if (pagados.totalPagado > total + 0.009) throw new Error('Los pagos exceden el nuevo total.');
    const stockHaCambiado = fechaInput_(original.Fecha_Venta) !== fechaInput_(fechaVenta) ||
      anteriores.length !== nuevos.length || anteriores.some((row, index) =>
        texto_(row.Detalle_ID) !== texto_(nuevos[index].Detalle_ID) ||
        texto_(row.Producto_Estandar) !== texto_(nuevos[index].Producto_Estandar) ||
        texto_(row.Unidad) !== texto_(nuevos[index].Unidad) ||
        Math.abs(numero_(row.Cantidad) - numero_(nuevos[index].Cantidad)) > 0.0001
      );
    const tieneProduccion = stockHaCambiado && leerObjetos_(ss.getSheetByName(QTAS.sheets.producciones))
      .some(row => {
        const prefix = 'Produccion automatica por venta V';
        const origen = texto_(row.Comentario_Produccion).split(' | ')[0];
        if (origen.indexOf(prefix) !== 0 || esRegistroAnulado_(row.Estado_Registro)) return false;
        return origen.slice(prefix.length).split(',').map(texto_).includes(String(ventaId));
      });
    if (tieneProduccion) {
      throw new Error('Esta venta genero produccion automatica. No se puede cambiar productos o cantidades sin reconciliar producciones.');
    }
    const actualizada = Object.assign({}, original, {
      Fecha_Venta: fechaVenta, Cliente_ID: cliente.clienteId, Nombre: cliente.nombre,
      Comentario_Venta: texto_(payload.comentarioVenta),
      Productos_Resumen: resumenProductos_(payload.lineas),
      Total_Venta: total, Total_Pagado: pagados.totalPagado,
      Saldo: redondear_(Math.max(0, total - pagados.totalPagado)),
      Estado_Pago: obtenerEstadoPago_(total, pagados.totalPagado, QTAS.status.registro.activo),
      Regla_Distribucion_Venta_ID: regla.reglaId,
      Steve_Pct_Venta: regla.steve, Majo_Pct_Venta: regla.majo, Mush_Pct_Venta: regla.mush
    });
    if (payload.pendienteCuadre === true) obtenerHojaVentasEnvioQTAS_(ss, { create: true, validate: true });
    leerCuadreVentaFormularioQTAS_(ss, ventaId);
    const planes = [
      planEdicionPorIdQTAS_(ventasSheet, [original], [actualizada], 'Venta_ID'),
      planEdicionPorIdQTAS_(detalleSheet, anteriores, nuevos, 'Detalle_ID'),
      planEdicionPorIdQTAS_(pagosSheet, pagosAnteriores, pagosNuevos, 'Pago_ID')
    ];
    if (stockHaCambiado) eliminarMovimientosInventarioPorFuentesQTAS_({
      ss: ss, ventaId: ventaId,
      detalleIds: anteriores.map(row => texto_(row.Detalle_ID))
    });
    planes.forEach(ejecutarSincronizacionPorIdQTAS_);
    const costoRef = resolverHojaCanonicaOperativaQTAS_(ss, QTAS.sheets.ventaDetalleCostosCalculado);
    if (costoRef.ok) {
      const idsNuevos = new Set(nuevos.map(row => texto_(row.Detalle_ID)));
      const costos = leerObjetosPorIdNumericoQTAS_(costoRef.sheet, 'Venta_ID', ventaId)
        .filter(row => !idsNuevos.has(texto_(row.Detalle_ID)));
      if (costos.length) {
        ejecutarEliminacionFilasQTAS_(
          planificarEliminacionFilasQTAS_(costoRef.sheet, costoRef.headers, costos)
        );
      }
    }
    sincronizarDistribucionVentaQTAS_(ventaId);
    const postProceso = encolarPostProcesoVentaQTAS_({
      spreadsheetId: ss.getId(), ventaId: ventaId, programar: true, soloCostos: !stockHaCambiado
    });
    const pendienteCuadre = guardarPendienteCuadreVentaFormularioQTAS_(ss, ventaId, payload.pendienteCuadre);
    limpiarCachesEjecucionQTAS_();
    return {
      pendienteCuadre: pendienteCuadre, ok: true, ventaId: ventaId, clienteId: cliente.clienteId, nombre: cliente.nombre,
      totalVenta: total, totalPagado: pagados.totalPagado,
      saldo: actualizada.Saldo, backupId: backup.backupFileId,
      postProceso: postProceso
    };
  });
}


// Edicion selectiva: los campos administrativos no requieren copiar el libro
// ni regenerar datos derivados. Las ediciones estructurales conservan la ruta
// original, incluyendo su backup verificado y protecciones destructivas.
function igualesEdicionQTAS_(a, b) {
  return JSON.stringify(a) === JSON.stringify(b);
}

function proyeccionLineaVentaEdicionQTAS_(row) {
  return [texto_(row.Producto_Estandar), numero_(row.Cantidad), texto_(row.Unidad),
    numero_(row.Precio_Vendido_Unitario), numero_(row.Descuento_Linea), texto_(row.Comentario_Linea)];
}

function proyeccionInputLineaVentaEdicionQTAS_(row) {
  return [texto_(row.producto), numero_(row.cantidad), texto_(row.unidad),
    numero_(row.precioVendidoUnitario), numero_(row.descuentoLinea), texto_(row.comentarioLinea)];
}

function ventaEdicionAdministrativaQTAS_(original, detalle, pagos, payload) {
  return fechaInput_(original.Fecha_Venta) === texto_(payload.fechaVenta) &&
    texto_(original.Cliente_ID) === texto_(payload.cliente.clienteId) &&
    texto_(original.Nombre) === texto_(payload.cliente.nombre) &&
    igualesEdicionQTAS_(detalle.map(proyeccionLineaVentaEdicionQTAS_),
      payload.lineas.map(proyeccionInputLineaVentaEdicionQTAS_)) &&
    pagos.length === (payload.pagos || []).length &&
    pagos.every((row, i) => numero_(row.Monto_Pago) === numero_(payload.pagos[i].monto));
}

// Un cuadre manual es un hecho financiero, no una regla que se pueda
// reconstruir a partir de la primera fila del origen de fondos.
function preservarFondosEdicionCompraQTAS_(original, anteriores, nuevas, origenes, payload, seguimiento) {
  const filas = origenes || [];
  if (!filas.length) {
    if (esPendienteCuadreCompraQTAS_(seguimiento) && seguimiento.Estado_Cuadre === 'Pendiente ajuste') {
      throw new Error('Faltan los aportes historicos del ajuste pendiente.');
    }
    return { conservar: false, ajuste: false };
  }
  const origen = normalizarOrigenFondosQTAS_(filas[0].Origen_Fondos);
  const ajustePrevio = Boolean(seguimiento && seguimiento.Estado_Cuadre === 'Pendiente ajuste');
  const manual = ajustePrevio || filas.some(row => /cuadre/i.test(texto_(row.Fuente_Registro)) ||
    normalizarOrigenFondosQTAS_(row.Origen_Fondos) !== origen);
  const mismaFecha = fechaInput_(original.Fecha_Compra) === texto_(payload.fechaCompra);
  const mismoOrigen = origen === normalizarOrigenFondosQTAS_(payload.origenFondos);
  const index = new Map(anteriores.map(row => [texto_(row.Compra_Detalle_ID), row]));
  const mismasReferencias = index.size === anteriores.length && anteriores.length === nuevas.length &&
    nuevas.every(row => {
      const anterior = index.get(texto_(row.Compra_Detalle_ID));
      return anterior && texto_(anterior.Item) === texto_(row.Item) &&
        texto_(anterior.Tipo_Item) === texto_(row.Tipo_Item) &&
        texto_(anterior.Unidad) === texto_(row.Unidad);
    });
  const mismosImportes = mismasReferencias && nuevas.every(row =>
    Math.abs(numero_(index.get(texto_(row.Compra_Detalle_ID)).Costo_Total_Linea) -
      numero_(row.Costo_Total_Linea)) <= 0.009);
  if (manual && (!mismaFecha || !mismoOrigen || !mismasReferencias)) {
    throw new Error('Esta compra tiene aportes manuales. Conserva fecha, origen y referencias; puedes corregir cantidades e importes y cuadrar la diferencia.');
  }
  if (!manual && (!mismaFecha || !mismoOrigen || !mismosImportes)) return { conservar: false, ajuste: false };
  const filasPorDetalle = {};
  filas.forEach(row => {
    const id = texto_(row.Compra_Detalle_ID);
    if (!index.has(id)) throw new Error('Asignacion de fondos sin detalle de compra. Reconciliar antes de editar.');
    if (!filasPorDetalle[id]) filasPorDetalle[id] = [];
    filasPorDetalle[id].push(row);
  });
  const datos = { detalles: anteriores, filasCompra: filas, filasPorDetalle };
  if (ajustePrevio) validarAsignacionesHistoricasAjusteCompraQTAS_(datos);
  else validarAsignacionesActualesCompraQTAS_(datos);
  return { conservar: true, ajuste: ajustePrevio || !mismosImportes };
}

function compraEdicionSoloMedioQTAS_(original, detalle, origenes, payload) {
  const proyectar = row => [normalizarTipoCompraItemQTAS_(row.Tipo_Item), texto_(row.Item),
    numero_(row.Cantidad), texto_(row.Unidad), numero_(row.Costo_Total_Linea),
    estaActivo_(row.Impacta_Costo), texto_(row.Comentario_Linea)];
  const proyectarInput = row => [normalizarTipoCompraItemQTAS_(row.tipoItem), texto_(row.item),
    numero_(row.cantidad), texto_(row.unidad), numero_(row.costoTotalLinea),
    row.impactaCosto === true, texto_(row.comentarioLinea)];
  // No reinterpretar un cuadre manual con varios origenes como regla automatica.
  const origen = texto_(origenes[0] && origenes[0].Origen_Fondos);
  return fechaInput_(original.Fecha_Compra) === texto_(payload.fechaCompra) &&
    texto_(original.Proveedor) === texto_(payload.proveedor) &&
    normalizarOrigenFondosQTAS_(origen) === normalizarOrigenFondosQTAS_(payload.origenFondos) &&
    igualesEdicionQTAS_(detalle.map(proyectar), payload.lineas.map(proyectarInput));
}

function agregarCambioCeldaEdicionQTAS_(plan, sheet, row, field, value) {
  const before = row[field];
  if (igualesEdicionQTAS_(before, value)) return;
  if (typeof value === 'string' && value.startsWith('=')) throw new Error('No se admiten formulas como datos.');
  const col = getHeaders_(sheet).indexOf(field) + 1;
  if (!col || !Number.isInteger(row.__rowNumber) || row.__rowNumber < 2) {
    throw new Error('No se pudo localizar el campo de la edicion: ' + field);
  }
  plan.push({ range: sheet.getRange(row.__rowNumber, col), before: before, after: value });
}

function aplicarCambiosCeldasEdicionQTAS_(plan) {
  // Comprobar todos los destinos antes de escribir. No borrar filas ni rangos.
  plan.forEach(change => {
    if (!igualesEdicionQTAS_(change.range.getValue(), change.before)) {
      throw new Error('El registro cambio durante la edicion. Recarga antes de continuar.');
    }
    if (change.range.getFormula()) throw new Error('No se puede editar una celda con formula.');
  });
  const attempted = [];
  try {
    plan.forEach(change => {
      attempted.push(change);
      change.range.setValue(change.after);
    });
    if (attempted.length) SpreadsheetApp.flush();
  } catch (error) {
    // Recuperacion de mejor esfuerzo, sin sobrescribir cambios de terceros.
    let rollbackFailed = false;
    attempted.reverse().forEach(change => {
      try {
        const current = change.range.getValue();
        if (igualesEdicionQTAS_(current, change.after)) change.range.setValue(change.before);
        else if (!igualesEdicionQTAS_(current, change.before)) rollbackFailed = true;
      } catch (rollbackError) { rollbackFailed = true; }
    });
    try { SpreadsheetApp.flush(); } catch (flushError) { rollbackFailed = true; }
    if (rollbackFailed) throw new Error('No se pudo confirmar la recuperacion de la edicion. Revisa el registro antes de reintentar.');
    throw error;
  }
}

function medioPagoValidoEdicionQTAS_(medio, anterior, activos) {
  if (texto_(medio) && texto_(medio) === texto_(anterior)) return texto_(anterior);
  const value = normalizarMedioPagoQTAS_(medio);
  if (!value || (value !== texto_(anterior) && !activos.some(row =>
    row.activo && normalizarClaveTexto_(row.medioPago) === normalizarClaveTexto_(value)))) {
    throw new Error('Medio de pago inactivo o invalido.');
  }
  return value;
}

function ordenarPagosEdicionQTAS_(inputs, anteriores) {
  if (inputs.length !== anteriores.length) {
    throw new Error('No agregues ni quites pagos en Editar; usa el modulo de pagos pendientes.');
  }
  if (!inputs.length) return [];
  if (inputs.length === 1 && !texto_(inputs[0].pagoId)) return inputs;
  const byId = new Map();
  inputs.forEach(input => {
    const id = texto_(input.pagoId);
    if (!id || byId.has(id)) throw new Error('Identificadores de pago faltantes o duplicados. Reabre el editor.');
    byId.set(id, input);
  });
  return anteriores.map(row => {
    const input = byId.get(texto_(row.Pago_ID));
    if (!input) throw new Error('El pago no pertenece a la venta. Reabre el editor.');
    return input;
  });
}

function intentarEdicionVentaAdministrativaQTAS_(payload, performance) {
  return withScriptLock_('editar venta selectiva', () => {
    const ss = validarModeloSoloLecturaQTAS_({
      sheetNames: [QTAS.sheets.ventas, QTAS.sheets.detalle, QTAS.sheets.pagos], validarConfig: false
    });
    const id = numero_(payload.ventaId);
    const ventasSheet = ss.getSheetByName(QTAS.sheets.ventas);
    const pagosSheet = ss.getSheetByName(QTAS.sheets.pagos);
    const ventasRows = leerObjetosConMeta_(ventasSheet);
    if (!listarVentasRecientesDirectasQTAS_(ss, ventasRows).some(row => row.ventaId === id)) {
      throw new Error('La venta ya no esta entre las recientes.');
    }
    const original = ventasRows.find(row =>
      numero_(row.Venta_ID) === id && !esRegistroAnulado_(row.Estado_Registro));
    const detalle = leerObjetosPorIdNumericoQTAS_(ss.getSheetByName(QTAS.sheets.detalle), 'Venta_ID', id).filter(row => !esRegistroAnulado_(row.Estado_Registro))
      .sort((a,b) => texto_(a.Detalle_ID).localeCompare(texto_(b.Detalle_ID)));
    const pagos = leerObjetosPorIdNumericoQTAS_(pagosSheet, 'Venta_ID', id).filter(row => !esRegistroAnulado_(row.Estado_Registro))
      .sort((a,b) => texto_(a.Pago_ID).localeCompare(texto_(b.Pago_ID)));
    if (!original || versionOperacionEdicionQTAS_(original, detalle, pagos) !== texto_(payload.version)) {
      throw new Error('La venta cambio desde que abriste el editor. Recarga antes de continuar.');
    }
    payload = Object.assign({}, payload, { pagos: ordenarPagosEdicionQTAS_(payload.pagos || [], pagos) });
    if (!ventaEdicionAdministrativaQTAS_(original, detalle, pagos, payload)) return null;
    const plan = [];
    agregarCambioCeldaEdicionQTAS_(plan, ventasSheet, original, 'Comentario_Venta', texto_(payload.comentarioVenta));
    const mediosCambiados = pagos.some((row, i) =>
      normalizarMedioPagoQTAS_(payload.pagos[i].medio) !== texto_(row.Medio_Pago));
    const activos = mediosCambiados ? leerMediosPagoConfiguradosQTAS_() : [];
    let distribucionSheet, distribuciones;
    if (mediosCambiados) {
      validarModeloSoloLecturaQTAS_({ sheetNames: [QTAS.sheets.distribucionIngresos], validarConfig: false });
      distribucionSheet = ss.getSheetByName(QTAS.sheets.distribucionIngresos);
      distribuciones = leerObjetosPorIdNumericoQTAS_(distribucionSheet, 'Venta_ID', id);
    }
    pagos.forEach((row,i) => {
      const input = payload.pagos[i];
      const medio = medioPagoValidoEdicionQTAS_(input.medio, row.Medio_Pago, activos);
      if (medio !== texto_(row.Medio_Pago)) {
        const matches = distribuciones.filter(d => texto_(d.Distribucion_ID) === 'DP-' + texto_(row.Pago_ID)
          && texto_(d.Pago_ID) === texto_(row.Pago_ID) && texto_(d.Fuente_Tipo) === 'Pago');
        if (matches.length !== 1 || esRegistroAnulado_(matches[0].Estado_Registro)) {
          throw new Error('Distribucion del pago inconsistente. Reconciliar antes de editar.');
        }
        agregarCambioCeldaEdicionQTAS_(plan, pagosSheet, row, 'Medio_Pago', medio);
        agregarCambioCeldaEdicionQTAS_(plan, distribucionSheet, matches[0], 'Medio_Pago', medio);
      }
      agregarCambioCeldaEdicionQTAS_(plan, pagosSheet, row, 'Comentario_Pago', texto_(input.comentarioPago));
    });
    if (payload.pendienteCuadre === true) obtenerHojaVentasEnvioQTAS_(ss, { create: true, validate: true });
    const cuadreAnterior = leerCuadreVentaFormularioQTAS_(ss, id);
    medirBloqueRendimientoQTAS_(performance, 'escriturasSelectivas', () => aplicarCambiosCeldasEdicionQTAS_(plan));
    const pendienteCuadre = guardarPendienteCuadreVentaFormularioQTAS_(ss, id, payload.pendienteCuadre);
    limpiarCachesEjecucionQTAS_();
    return { pendienteCuadre: pendienteCuadre, ok: true, ventaId: id, clienteId: texto_(original.Cliente_ID), nombre: texto_(original.Nombre),
      totalVenta: numero_(original.Total_Venta), totalPagado: numero_(original.Total_Pagado),
      saldo: numero_(original.Saldo), selective: true, sinCambios: plan.length === 0 && pendienteCuadre === Boolean(cuadreAnterior && cuadreAnterior.Estado_Cuadre === QTAS.status.cuadre.pendiente),
      postProceso: { queued: false }, cambiosCeldas: plan.length, mediosCambiados: mediosCambiados };
  }, performance);
}

function intentarEdicionCompraAdministrativaQTAS_(payload, performance) {
  return withScriptLock_('editar compra selectiva', () => {
    const ss = validarModeloSoloLecturaQTAS_({
      sheetNames: [QTAS.sheets.compras, QTAS.sheets.compraDetalle, QTAS.sheets.compraOrigenesFondos],
      validarConfig: false
    });
    const id = numero_(payload.compraId);
    const comprasSheet = ss.getSheetByName(QTAS.sheets.compras);
    const comprasRows = leerObjetosConMeta_(comprasSheet);
    if (!listarComprasRecientesQTAS_(comprasRows, {}).some(row => row.compraId === id)) {
      throw new Error('La compra ya no esta entre las recientes.');
    }
    const original = comprasRows.find(row =>
      numero_(row.Compra_ID) === id && !esRegistroAnulado_(row.Estado_Registro));
    const detalle = leerObjetosPorIdNumericoQTAS_(ss.getSheetByName(QTAS.sheets.compraDetalle), 'Compra_ID', id).filter(row => !esRegistroAnulado_(row.Estado_Registro))
      .sort((a,b) => texto_(a.Compra_Detalle_ID).localeCompare(texto_(b.Compra_Detalle_ID)));
    const origenes = leerObjetosPorIdNumericoQTAS_(ss.getSheetByName(QTAS.sheets.compraOrigenesFondos), 'Compra_ID', id);
    if (!original || versionOperacionEdicionQTAS_(original, detalle, origenes) !== texto_(payload.version)) {
      throw new Error('La compra cambio desde que abriste el editor. Recarga antes de continuar.');
    }
    if (!compraEdicionSoloMedioQTAS_(original, detalle, origenes, payload)) return null;
    const plan = [];
    const medio = medioPagoValidoEdicionQTAS_(payload.medioPago, original.Medio_Pago,
      normalizarMedioPagoQTAS_(payload.medioPago) === texto_(original.Medio_Pago) ? [] : leerMediosPagoConfiguradosQTAS_());
    agregarCambioCeldaEdicionQTAS_(plan, comprasSheet, original, 'Medio_Pago', medio);
    agregarCambioCeldaEdicionQTAS_(plan, comprasSheet, original, 'Comentario_Compra', texto_(payload.comentarioCompra));
    if (payload.pendienteCuadre === true) hojaCuadreComprasQTAS_(ss, true);
    const cuadreAnterior = leerCuadreCompraQTAS_(ss, id);
    medirBloqueRendimientoQTAS_(performance, 'escriturasSelectivas', () => aplicarCambiosCeldasEdicionQTAS_(plan));
    const pendienteCuadre = guardarPendienteCuadreCompraQTAS_(ss, id, payload.pendienteCuadre, false);
    limpiarCachesEjecucionQTAS_();
    return { pendienteCuadre: pendienteCuadre, ok: true, compraId: id, totalCompra: numero_(original.Total_Compra),
      selective: true, sinCambios: plan.length === 0 && pendienteCuadre === esPendienteCuadreCompraQTAS_(cuadreAnterior), cambiosCeldas: plan.length,
      postProceso: { queued: false }, compraReciente: resumenCompraRecienteQTAS_(
        Object.assign({}, original, { Medio_Pago: medio, Comentario_Compra: texto_(payload.comentarioCompra) }), leerOrigenesFondosPorCompraQTAS_(origenes)[id]) };
  }, performance);
}
