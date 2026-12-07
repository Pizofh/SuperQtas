function registrarVentaQTAS(payload) {
  const performance = crearPerfilRendimientoQTAS_('registrarVentaQTAS');
  const debeValidarModelo = !payload || payload.validarModelo !== false;
  const usarHeadersEstaticos = !debeValidarModelo;
  const tienePagosIniciales = Boolean((payload && payload.pagos || []).some(pago => numero_(pago && pago.monto) > 0));
  const procesarPostVentaSincrono = Boolean(payload && payload.procesarPostVentaSincrono === true);

  try {
    return withScriptLock_('registrar venta', () => {
      if (debeValidarModelo) {
        const sheetNames = [
          QTAS.sheets.ventas,
          QTAS.sheets.detalle,
          QTAS.sheets.clientes,
          QTAS.sheets.distribucionIngresos
        ];
        if (tienePagosIniciales) {
          sheetNames.push(QTAS.sheets.pagos);
        }
        medirBloqueRendimientoQTAS_(performance, 'validarModelo', () => {
          validarModeloSoloLecturaQTAS_({
            sheetNames: sheetNames,
            validarConfig: false
          });
        });
      } else {
        registrarMedicionRendimientoQTAS_(performance, 'validarModelo', 0);
      }
      medirBloqueRendimientoQTAS_(performance, 'validarPayload', () => validarVenta_(payload));

      let ss;
      let ventasSheet;
      let detalleSheet;
      let pagosSheet;
      let distribucionSheet;
      let ventasNextRow;
      let detalleNextRow;
      let distribucionNextRow;
      let ventaHeaders;
      let detalleHeaders;
      let pagoHeaders;
      let distribucionHeaders;

      medirBloqueRendimientoQTAS_(performance, 'obtenerHojasHeaders', () => {
        ss = SpreadsheetApp.getActive();
        if (payload.pendienteCuadre === true) obtenerHojaVentasEnvioQTAS_(ss, { create: true, validate: true });
        const sheetNames = [
          QTAS.sheets.ventas,
          QTAS.sheets.detalle,
          QTAS.sheets.distribucionIngresos
        ];
        if (tienePagosIniciales) {
          sheetNames.push(QTAS.sheets.pagos);
        }
        const sheets = obtenerHojasPorNombreQTAS_(ss, sheetNames);
        ventasSheet = sheets[QTAS.sheets.ventas];
        detalleSheet = sheets[QTAS.sheets.detalle];
        distribucionSheet = sheets[QTAS.sheets.distribucionIngresos];
        ventasNextRow = ventasSheet.getLastRow() + 1;
        detalleNextRow = detalleSheet.getLastRow() + 1;
        distribucionNextRow = distribucionSheet.getLastRow() + 1;
        ventaHeaders = usarHeadersEstaticos ? QTAS.schemas[QTAS.sheets.ventas] : getHeaders_(ventasSheet);
        detalleHeaders = usarHeadersEstaticos ? QTAS.schemas[QTAS.sheets.detalle] : getHeaders_(detalleSheet);
        distribucionHeaders = usarHeadersEstaticos
          ? QTAS.schemas[QTAS.sheets.distribucionIngresos]
          : getHeaders_(distribucionSheet);

        if (tienePagosIniciales) {
          pagosSheet = sheets[QTAS.sheets.pagos];
            pagoHeaders = usarHeadersEstaticos ? QTAS.schemas[QTAS.sheets.pagos] : getHeaders_(pagosSheet);
        }
      });

      let ventaId;
      let ahora;
      let fechaVentaBase;
      let fechaVenta;
      let cliente;
      let comentarioVenta;

      ventaId = medirBloqueRendimientoQTAS_(performance, 'ventaId', () =>
        siguienteIdNumericoPersistenteQTAS_('venta_id', ventasSheet, 'Venta_ID')
      );
      medirBloqueRendimientoQTAS_(performance, 'resolverVentaBase', () => {
        ahora = new Date();
        fechaVentaBase = resolverFechaOperacion_(payload.fechaVenta, ahora);
        fechaVenta = combinarFechaYHora_(fechaVentaBase, ahora);
        comentarioVenta = texto_(payload.comentarioVenta);
      });
      cliente = medirBloqueRendimientoQTAS_(performance, 'resolverCliente', () =>
        resolverClienteQTAS_(payload.cliente, ahora, { ss: ss })
      );

      let priceCache;
      let distributionCache;
      let snapshotDistribucionVenta;

      priceCache = medirBloqueRendimientoQTAS_(performance, 'cargarPreciosCache', () =>
        cargarPreciosReferenciaEnMemoria_()
      );
      distributionCache = medirBloqueRendimientoQTAS_(performance, 'cargarReglasCache', () =>
        cargarReglasDistribucionEnMemoria_()
      );
      snapshotDistribucionVenta = medirBloqueRendimientoQTAS_(performance, 'resolverReglaVenta', () =>
        obtenerSnapshotDistribucionDesdeCache_(
          distributionCache,
          fechaVenta
        )
      );

      const lineasPreparadas = medirBloqueRendimientoQTAS_(performance, 'prepararLineas', () =>
        payload.lineas.map((linea, index) =>
          prepararLineaVentaQTAS_({
            linea,
            index,
            ventaId,
            fechaVenta,
            clienteId: cliente.clienteId,
            clienteNombre: cliente.nombre,
            priceCache,
            creadoEn: ahora
          })
        )
      );

      const totalVenta = redondear_(sumar_(lineasPreparadas.map(item => item.subtotalNeto)));
      const pagosPreparados = medirBloqueRendimientoQTAS_(performance, 'prepararPagos', () =>
        prepararPagosVentaQTAS_({
          ventaId,
          nombre: cliente.nombre,
          pagos: payload.pagos || [],
          fechaPagoDefault: fechaVenta,
          distributionCache: distributionCache,
          creadoEn: ahora
        })
      );

      if (pagosPreparados.totalPagado > totalVenta + 0.009) {
        throw new Error('El pago inicial no puede ser mayor al total de la venta.');
      }

      const saldo = redondear_(Math.max(totalVenta - pagosPreparados.totalPagado, 0));
      const estadoPago = obtenerEstadoPago_(totalVenta, pagosPreparados.totalPagado, QTAS.status.registro.activo);
      const productosResumen = resumenProductos_(payload.lineas);
      const ventaRow = filaDesdeHeaders_(ventaHeaders, {
        Venta_ID: ventaId,
        Fecha_Venta: fechaVenta,
        Cliente_ID: cliente.clienteId,
        Nombre: cliente.nombre,
        Productos_Resumen: productosResumen,
        Comentario_Venta: comentarioVenta,
        Total_Venta: totalVenta,
        Total_Pagado: pagosPreparados.totalPagado,
        Saldo: saldo,
        Estado_Pago: estadoPago,
        Regla_Distribucion_Venta_ID: snapshotDistribucionVenta.reglaId,
        Steve_Pct_Venta: snapshotDistribucionVenta.steve,
        Majo_Pct_Venta: snapshotDistribucionVenta.majo,
        Mush_Pct_Venta: snapshotDistribucionVenta.mush,
        Estado_Registro: QTAS.status.registro.activo
      });
      const detalleRows = lineasPreparadas.map(item => filaDesdeHeaders_(detalleHeaders, item.row));
      const pagoRows = pagosPreparados.rows.map(row => filaDesdeHeaders_(pagoHeaders, row));

      const ventaObj = {
        Venta_ID: ventaId,
        Fecha_Venta: fechaVenta,
        Cliente_ID: cliente.clienteId,
        Nombre: cliente.nombre,
        Productos_Resumen: productosResumen,
        Comentario_Venta: comentarioVenta,
        Total_Venta: totalVenta,
        Total_Pagado: pagosPreparados.totalPagado,
        Saldo: saldo,
        Estado_Pago: estadoPago,
        Regla_Distribucion_Venta_ID: snapshotDistribucionVenta.reglaId,
        Steve_Pct_Venta: snapshotDistribucionVenta.steve,
        Majo_Pct_Venta: snapshotDistribucionVenta.majo,
        Mush_Pct_Venta: snapshotDistribucionVenta.mush,
        Estado_Registro: QTAS.status.registro.activo
      };

      medirBloqueRendimientoQTAS_(performance, 'escribirVentas', () => {
        escribirFilasDesdeFilaQTAS_(ventasSheet, ventasNextRow, [ventaRow]);
      });
      medirBloqueRendimientoQTAS_(performance, 'escribirDetalle', () => {
        escribirFilasDesdeFilaQTAS_(detalleSheet, detalleNextRow, detalleRows);
      });

      if (pagosPreparados.rows.length) {
        medirBloqueRendimientoQTAS_(performance, 'escribirPagos', () => {
          escribirFilasDesdeFilaQTAS_(pagosSheet, pagosNextRow, pagoRows);
        });
      }

      medirBloqueRendimientoQTAS_(performance, 'registrarDistribucion', () => {
        registrarDistribucionVentaNuevaQTAS_(ventaObj, pagosPreparados.rows, {
          distribucionSheet: distribucionSheet,
          distribucionHeaders: distribucionHeaders,
          startRow: distribucionNextRow
        });
      });

      const detalleVenta = lineasPreparadas.map(item => item.row);
      let analiticaCostos = null;
      let inventario = null;
      let postProceso = null;

      if (procesarPostVentaSincrono) {
        const resultado = medirBloqueRendimientoQTAS_(performance, 'postVentaSincrono', () =>
          procesarPostVentaDetalleQTAS_(ss, detalleVenta, ahora)
        );
        analiticaCostos = resultado.analiticaCostos;
        inventario = resultado.inventario;
        if (!analiticaCostos.ok || !inventario.ok) {
          // La venta ya se persistio: no repetirla. Encolar solo su posproceso
          // para reparar inventario/costos pendientes de forma idempotente.
          const pendiente = encolarPostProcesoVentaQTAS_({
            spreadsheetId: ss.getId(),
            ventaId: ventaId,
            programar: !payload || payload.programarPostVenta !== false
          });
          postProceso = Object.assign({}, pendiente, {
            processed: false,
            reason: [analiticaCostos.reason, inventario.reason].filter(Boolean).join(' | ')
          });
        } else {
          postProceso = {
            queued: false,
            processed: true
          };
        }
      } else {
        postProceso = medirBloqueRendimientoQTAS_(performance, 'encolarPostVenta', () =>
          encolarPostProcesoVentaQTAS_({
            spreadsheetId: ss.getId(),
            ventaId: ventaId,
            programar: !payload || payload.programarPostVenta !== false
          })
        );
        analiticaCostos = {
          ok: true,
          queued: true,
          rows: detalleVenta.length
        };
        inventario = {
          ok: true,
          queued: true,
          movimientos: 0
        };
      }

      let estadoEnvio = '';
      if (payload && payload.pendienteEnvio === true) {
        estadoEnvio = medirBloqueRendimientoQTAS_(performance, 'registrarEnvioPendiente', () => {
          const envio = upsertEstadoEnvioVentaQTAS_({
            ss: ss,
            ventaId: ventaId,
            estadoEnvio: QTAS.status.envio.pendiente,
            tipoEntrega: normalizarTipoEntregaVentaQTAS_(payload && payload.tipoEntrega),
            comentarioEnvio: texto_(payload.comentarioEnvio),
            ahora: ahora
          });
          return texto_(envio.Estado_Envio);
        });
      }

      const pendienteCuadre = payload.pendienteCuadre === true
        ? guardarPendienteCuadreVentaFormularioQTAS_(ss, ventaId, true, ahora) : false;
      let dashboard = null;
      if (payload.devolverDashboard !== false) {
        dashboard = medirBloqueRendimientoQTAS_(performance, 'dashboard', () =>
          dashboardVentasConsistenteQTAS_()
        );
      }

      return {
        ok: true,
        ventaId,
        clienteId: cliente.clienteId,
        nombre: cliente.nombre,
        fechaVenta: fechaInput_(fechaVenta),
        totalVenta,
        totalPagado: pagosPreparados.totalPagado,
        saldo,
        estadoPago,
        pendienteCuadre,
        estadoEnvio,
        tipoEntrega: payload && payload.pendienteEnvio === true
          ? normalizarTipoEntregaVentaQTAS_(payload && payload.tipoEntrega)
          : '',
        productosResumen,
        analiticaCostos,
        inventario,
        postProceso,
        dashboard,
        performance: finalizarPerfilRendimientoQTAS_(performance, { ventaId: ventaId })
      };
    }, performance);
  } catch (error) {
    finalizarPerfilRendimientoQTAS_(performance, { error: error.message });
    throw error;
  }
}

function registrarPagoPendienteQTAS(payload) {
  const performance = crearPerfilRendimientoQTAS_('registrarPagoPendienteQTAS');
  const debeValidarModelo = !payload || payload.validarModelo !== false;
  const usarHeadersEstaticos = !debeValidarModelo;

  try {
    return withScriptLock_('registrar pago pendiente', () => {
      if (debeValidarModelo) {
        medirBloqueRendimientoQTAS_(performance, 'validarModelo', () => {
          validarModeloSoloLecturaQTAS_({
            sheetNames: [
              QTAS.sheets.ventas,
              QTAS.sheets.pagos,
              QTAS.sheets.distribucionIngresos
            ],
            validarConfig: false
          });
        });
      } else {
        registrarMedicionRendimientoQTAS_(performance, 'validarModelo', 0);
      }
      medirBloqueRendimientoQTAS_(performance, 'validarPayload', () => validarPagoPendienteQTAS_(payload));

      let ss;
      let ventasSheet;
      let pagosSheet;
      let ventaHeaders;
      let pagoHeaders;

      medirBloqueRendimientoQTAS_(performance, 'obtenerHojasHeaders', () => {
        ss = SpreadsheetApp.getActive();
        const sheets = obtenerHojasPorNombreQTAS_(ss, [
          QTAS.sheets.ventas,
          QTAS.sheets.pagos
        ]);
        ventasSheet = sheets[QTAS.sheets.ventas];
        pagosSheet = sheets[QTAS.sheets.pagos];
        ventaHeaders = usarHeadersEstaticos ? QTAS.schemas[QTAS.sheets.ventas] : getHeaders_(ventasSheet);
        pagoHeaders = usarHeadersEstaticos ? QTAS.schemas[QTAS.sheets.pagos] : getHeaders_(pagosSheet);
      });

      const ventaId = numero_(payload.ventaId);
      const ventas = medirBloqueRendimientoQTAS_(performance, 'leerVentaPorId', () =>
        leerObjetosPorIdNumericoQTAS_(ventasSheet, 'Venta_ID', ventaId)
      );
      if (ventas.length > 1) throw new Error('Venta duplicada. Reconciliar antes de registrar un pago.');
      const venta = ventas[0];

      if (!venta) {
        throw new Error('No se encontro la venta pendiente.');
      }

      const pagosAnteriores = medirBloqueRendimientoQTAS_(performance, 'leerPagosPorVenta', () =>
        leerObjetosPorIdNumericoQTAS_(pagosSheet, 'Venta_ID', ventaId));
      const ventaActual = validarSaldoContraPagosQTAS_(venta, pagosAnteriores);

      if (esRegistroAnulado_(ventaActual.Estado_Registro) || numero_(ventaActual.Saldo) <= 0) {
        throw new Error('La venta seleccionada ya no tiene saldo pendiente.');
      }

      const monto = redondear_(numero_(payload.monto));
      if (monto > numero_(ventaActual.Saldo) + 0.009) {
        throw new Error('El pago no puede ser mayor al saldo pendiente.');
      }

      let ahora;
      let fechaPago;
      let distributionCache;
      let snapshotDistribucionPago;

      medirBloqueRendimientoQTAS_(performance, 'resolverFechaPago', () => {
        ahora = new Date();
        fechaPago = resolverFechaOperacion_(payload.fechaPago, ahora);
      });
      distributionCache = medirBloqueRendimientoQTAS_(performance, 'cargarReglasCache', () =>
        cargarReglasDistribucionEnMemoria_()
      );
      snapshotDistribucionPago = medirBloqueRendimientoQTAS_(performance, 'resolverReglaPago', () =>
        obtenerSnapshotDistribucionDesdeCache_(
          distributionCache,
          fechaPago
        )
      );

      const pagoId = medirBloqueRendimientoQTAS_(performance, 'calcularPagoId', () =>
        siguientePagoIdVentaQTAS_(pagosAnteriores, ventaId)
      );

      const fechaPagoMomento = combinarFechaYHora_(fechaPago, ahora);
      const pagoObj = {
        Pago_ID: pagoId,
        Venta_ID: ventaId,
        Fecha_Pago: fechaPagoMomento,
        Medio_Pago: normalizarMedioPagoQTAS_(payload.medio),
        Monto_Pago: monto,
        Comentario_Pago: texto_(payload.comentarioPago),
        Regla_Distribucion_Pago_ID: snapshotDistribucionPago.reglaId,
        Steve_Pct_Pago: snapshotDistribucionPago.steve,
        Majo_Pct_Pago: snapshotDistribucionPago.majo,
        Mush_Pct_Pago: snapshotDistribucionPago.mush,
        Estado_Registro: QTAS.status.registro.activo
      };
      const totalPagadoActualizado = redondear_(numero_(ventaActual.Total_Pagado) + monto);
      const saldoActualizado = redondear_(Math.max(numero_(ventaActual.Total_Venta) - totalPagadoActualizado, 0));
      const ventaActualizada = Object.assign({}, ventaActual, {
        Total_Pagado: totalPagadoActualizado,
        Saldo: saldoActualizado,
        Estado_Pago: obtenerEstadoPago_(
          numero_(ventaActual.Total_Venta),
          totalPagadoActualizado,
          texto_(ventaActual.Estado_Registro) || QTAS.status.registro.activo
        )
      });

      const ventaDistribucion = completarSnapshotDistribucionVentaFilaQTAS_(ventaActualizada, distributionCache);
      const pagosDistribucion = pagosAnteriores.map(row => completarSnapshotDistribucionPagoFilaQTAS_(row, distributionCache)).concat([pagoObj]);
      const distribucionSheet = ss.getSheetByName(QTAS.sheets.distribucionIngresos);
      const planVenta = planificarSincronizacionPorIdQTAS_(ventasSheet, ventaHeaders, [venta], [ventaDistribucion], 'Venta_ID');
      const planPago = planificarSincronizacionPorIdQTAS_(pagosSheet, pagoHeaders, pagosAnteriores, pagosDistribucion, 'Pago_ID');
      const distribucion = medirBloqueRendimientoQTAS_(performance, 'planDistribucion', () =>
        planDistribucionVentaQTAS_(distribucionSheet, getHeaders_(distribucionSheet), ventaDistribucion, pagosDistribucion));
      medirBloqueRendimientoQTAS_(performance, 'escribirPagoSaldoDistribucion', () =>
        ejecutarPlanesReversiblesQTAS_([planPago, planVenta, distribucion.plan]));

      let dashboard = null;
      if (payload.devolverDashboard !== false) {
        dashboard = medirBloqueRendimientoQTAS_(performance, 'dashboard', () =>
          dashboardVentasConsistenteQTAS_()
        );
      }

      return {
        ok: true,
        ventaId,
        monto,
        saldoRestante: saldoActualizado,
        dashboard,
        performance: finalizarPerfilRendimientoQTAS_(performance, { ventaId: ventaId })
      };
    }, performance);
  } catch (error) {
    finalizarPerfilRendimientoQTAS_(performance, { error: error.message });
    throw error;
  }
}

function actualizarEstadoEnvioVentaQTAS(payload) {
  const performance = crearPerfilRendimientoQTAS_('actualizarEstadoEnvioVentaQTAS');
  const debeValidarModelo = !payload || payload.validarModelo !== false;

  try {
    return withScriptLock_('actualizar estado envio', () => {
      if (debeValidarModelo) {
        medirBloqueRendimientoQTAS_(performance, 'validarModelo', () => {
          validarModeloSoloLecturaQTAS_({
            sheetNames: [QTAS.sheets.ventas, QTAS.sheets.pagos],
            validarConfig: false
          });
        });
      } else {
        registrarMedicionRendimientoQTAS_(performance, 'validarModelo', 0);
      }

      const ventaId = numero_(payload && payload.ventaId);
      const estadoEnvio = normalizarEstadoEnvioVentaQTAS_(payload && payload.estadoEnvio);
      if (ventaId <= 0) throw new Error('Falta la venta para actualizar el envio.');
      if (!estadoEnvio) throw new Error('Falta un estado de envio valido.');

      let ss;
      let ventasSheet;
      let ventaHeaders;

      medirBloqueRendimientoQTAS_(performance, 'obtenerHojasHeaders', () => {
        ss = SpreadsheetApp.getActive();
        ventasSheet = ss.getSheetByName(QTAS.sheets.ventas);
        ventaHeaders = getHeaders_(ventasSheet);
      });

      const ventas = medirBloqueRendimientoQTAS_(performance, 'leerVentas', () =>
        leerObjetosConMeta_(ventasSheet)
      );
      const venta = ventas.find(row => numero_(row.Venta_ID) === ventaId);
      if (!venta) {
        throw new Error('No se encontro la venta para actualizar el envio.');
      }

      const ventaActual = normalizarVentaResumenQTAS_(venta);
      if (texto_(ventaActual.Estado_Registro) === QTAS.status.registro.anulado) {
        throw new Error('No se puede actualizar el envio de una venta anulada.');
      }

      medirBloqueRendimientoQTAS_(performance, 'guardarEnvio', () => {
        upsertEstadoEnvioVentaQTAS_({
          ss: ss,
          ventaId: ventaId,
          estadoEnvio: estadoEnvio,
          tipoEntrega: texto_(payload && payload.tipoEntrega),
          comentarioEnvio: texto_(payload && payload.comentarioEnvio),
          ahora: new Date()
        });
      });

      let dashboard = null;
      if (!payload || payload.devolverDashboard !== false) {
        dashboard = medirBloqueRendimientoQTAS_(performance, 'dashboard', () =>
          dashboardVentasConsistenteQTAS_()
        );
      }

      return {
        ok: true,
        ventaId: ventaId,
        estadoEnvio: estadoEnvio,
        dashboard: dashboard,
        performance: finalizarPerfilRendimientoQTAS_(performance, { ventaId: ventaId })
      };
    }, performance);
  } catch (error) {
    finalizarPerfilRendimientoQTAS_(performance, { error: error.message });
    throw error;
  }
}

const QTAS_POST_VENTA_QUEUE_KEY = 'QTAS_POST_VENTA_QUEUE_V1';
const QTAS_POST_VENTA_TRIGGER = 'procesarColaPostVentaQTAS';
const QTAS_POST_VENTA_MAX_VENTAS_POR_EJECUCION = 12;

function encolarPostProcesoVentaQTAS_(payload) {
  const settings = Object.assign({
    spreadsheetId: '',
    ventaId: 0,
    programar: true
  }, payload || {});
  const spreadsheetId = texto_(settings.spreadsheetId);
  const ventaId = numero_(settings.ventaId);
  if (!spreadsheetId || ventaId <= 0) {
    throw new Error('Falta la venta o el libro para encolar el postproceso.');
  }

  const properties = PropertiesService.getScriptProperties();
  const pendientes = leerColaPostVentaQTAS_();
  const existe = pendientes.some(item =>
    texto_(item.spreadsheetId) === spreadsheetId && numero_(item.ventaId) === ventaId
  );
  if (!existe) {
    pendientes.push({
      spreadsheetId: spreadsheetId,
      ventaId: ventaId,
      soloCostos: settings.soloCostos === true,
      queuedAt: new Date().toISOString()
    });
    guardarColaPostVentaQTAS_(pendientes);
  }

  const programacion = settings.programar ? programarColaPostVentaQTAS_() : {
    scheduled: false,
    reason: 'Programacion diferida desactivada.'
  };

  return {
    ok: true,
    queued: true,
    ventaId: ventaId,
    position: pendientes.findIndex(item =>
      texto_(item.spreadsheetId) === spreadsheetId && numero_(item.ventaId) === ventaId
    ) + 1,
    pending: pendientes.length,
    scheduled: programacion.scheduled,
    scheduleReason: programacion.reason || ''
  };
}

function procesarColaPostVentaQTAS() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(250)) {
    return {
      ok: true,
      deferred: true,
      reason: 'Hay otra operacion registrando datos.'
    };
  }

  try {
    const pendientes = leerColaPostVentaQTAS_();
    if (!pendientes.length) {
      return {
        ok: true,
        processed: 0,
        pending: 0
      };
    }

    const lote = pendientes.slice(0, QTAS_POST_VENTA_MAX_VENTAS_POR_EJECUCION);
    const restantes = pendientes.slice(QTAS_POST_VENTA_MAX_VENTAS_POR_EJECUCION);
    const porLibro = lote.reduce((index, item) => {
      const spreadsheetId = texto_(item.spreadsheetId);
      if (!spreadsheetId) return index;
      if (!index[spreadsheetId]) index[spreadsheetId] = [];
      index[spreadsheetId].push(item);
      return index;
    }, {});
    const resultados = [];
    const reintentos = [];

    Object.keys(porLibro).forEach(spreadsheetId => {
      const ventas = porLibro[spreadsheetId];
      const ss = SpreadsheetApp.openById(spreadsheetId);
      const detalleSheet = ss.getSheetByName(QTAS.sheets.detalle);
      const ventaIds = ventas.reduce((index, item) => {
        index[numero_(item.ventaId)] = true;
        return index;
      }, {});
      const detalleRows = leerObjetos_(detalleSheet).filter(row => ventaIds[numero_(row.Venta_ID)] && !esRegistroAnulado_(row.Estado_Registro));
      const idsInventario = new Set(ventas.filter(item => item.soloCostos !== true).map(item => numero_(item.ventaId)));
      const resultado = procesarPostVentaDetalleQTAS_(ss, detalleRows, new Date(), { detalleInventario: detalleRows.filter(row => idsInventario.has(numero_(row.Venta_ID))) });
      const completado = resultado.analiticaCostos.ok && resultado.inventario.ok;
      if (!completado) {
        ventas.forEach(item => reintentos.push(item));
      }
      resultados.push({
        spreadsheetId: spreadsheetId,
        ventas: ventas.map(item => numero_(item.ventaId)),
        detalleRows: detalleRows.length,
        completed: completado,
        analiticaCostos: resultado.analiticaCostos,
        inventario: resultado.inventario
      });
    });

    SpreadsheetApp.flush();
    const pendientesSiguientes = reintentos.concat(restantes);
    guardarColaPostVentaQTAS_(pendientesSiguientes);
    if (pendientesSiguientes.length) programarColaPostVentaQTAS_();

    return {
      ok: true,
      processed: lote.length,
      pending: pendientesSiguientes.length,
      results: resultados
    };
  } catch (error) {
    Logger.log(`No se pudo procesar la cola postventa: ${error.message}`);
    programarColaPostVentaQTAS_();
    return {
      ok: false,
      retryScheduled: true,
      reason: error.message
    };
  } finally {
    lock.releaseLock();
  }
}

function procesarPostVentaDetalleQTAS_(ss, detalleRows, ahora, options) {
  let analiticaCostos;
  let inventario;

  try {
    analiticaCostos = sincronizarVentaDetalleCostosLoteQTAS_(detalleRows, {
      ss: ss,
      ahora: ahora
    });
  } catch (error) {
    Logger.log(`No se pudo sincronizar Venta_Detalle_Costos_Calc: ${error.message}`);
    analiticaCostos = {
      ok: false,
      skipped: true,
      reason: error.message,
      rows: 0
    };
  }

  try {
    const detalleInventario = options && options.detalleInventario || detalleRows;
    inventario = detalleInventario.length ? sincronizarInventarioDesdeVentaQTAS_({
      ss: ss,
      detalleRows: detalleInventario
    }) : { ok: true, skipped: true, movimientos: 0 };
  } catch (error) {
    Logger.log(`No se pudo sincronizar inventario desde venta: ${error.message}`);
    inventario = {
      ok: false,
      skipped: true,
      reason: error.message,
      movimientos: 0
    };
  }

  return {
    analiticaCostos: analiticaCostos,
    inventario: inventario
  };
}

function leerColaPostVentaQTAS_() {
  const raw = texto_(PropertiesService.getScriptProperties().getProperty(QTAS_POST_VENTA_QUEUE_KEY));
  if (!raw) return [];

  try {
    const value = JSON.parse(raw);
    return Array.isArray(value) ? value.filter(item =>
      texto_(item && item.spreadsheetId) && numero_(item && item.ventaId) > 0
    ) : [];
  } catch (error) {
    Logger.log(`La cola postventa tenia un formato invalido: ${error.message}`);
    return [];
  }
}

function guardarColaPostVentaQTAS_(items) {
  const properties = PropertiesService.getScriptProperties();
  if (!items || !items.length) {
    properties.deleteProperty(QTAS_POST_VENTA_QUEUE_KEY);
    return;
  }
  properties.setProperty(QTAS_POST_VENTA_QUEUE_KEY, JSON.stringify(items));
}

function programarColaPostVentaQTAS_() {
  try {
    const existing = ScriptApp.getProjectTriggers()
      .some(trigger => trigger.getHandlerFunction() === QTAS_POST_VENTA_TRIGGER);
    if (existing) {
      return {
        scheduled: true,
        reason: 'Ya existe una ejecucion programada.'
      };
    }

    ScriptApp.newTrigger(QTAS_POST_VENTA_TRIGGER)
      .timeBased()
      .after(15 * 1000)
      .create();
    return {
      scheduled: true,
      reason: ''
    };
  } catch (error) {
    Logger.log(`No se pudo programar la cola postventa: ${error.message}`);
    return {
      scheduled: false,
      reason: error.message
    };
  }
}

function eliminarVentaRecienteQTAS(payload) {
  return withScriptLock_('eliminar venta reciente', () => {
    validarModeloSoloLecturaQTAS_({
      sheetNames: [
        QTAS.sheets.ventas,
        QTAS.sheets.detalle,
        QTAS.sheets.pagos,
        QTAS.sheets.distribucionIngresos
      ],
      validarConfig: false
    });

    const ventaId = numero_(payload && payload.ventaId);
    if (ventaId <= 0) {
      throw new Error('Falta la venta a eliminar.');
    }

    const recientes = ventasRecientesDesdeEstadoQTAS_(construirEstadoVentasQTAS_());
    if (!recientes.some(row => numero_(row.ventaId) === ventaId)) {
      throw new Error('Solo se pueden eliminar ventas recientes desde el ERP.');
    }

    const ss = SpreadsheetApp.getActive();
    const ventasSheet = ss.getSheetByName(QTAS.sheets.ventas);
    const detalleSheet = ss.getSheetByName(QTAS.sheets.detalle);
    const pagosSheet = ss.getSheetByName(QTAS.sheets.pagos);
    const distribucionSheet = ss.getSheetByName(QTAS.sheets.distribucionIngresos);
    const ventasHeaders = getHeaders_(ventasSheet);
    const detalleHeaders = getHeaders_(detalleSheet);
    const pagosHeaders = getHeaders_(pagosSheet);
    const distribucionHeaders = getHeaders_(distribucionSheet);
    const ventasEnvioSheet = obtenerHojaVentasEnvioQTAS_(ss, { create: false, validate: true });
    const ventasEnvioCanonica = Boolean(ventasEnvioSheet);
    const costoDetalleRef = resolverHojaCanonicaOperativaQTAS_(ss, QTAS.sheets.ventaDetalleCostosCalculado);

    const ventasAntes = leerObjetosConMeta_(ventasSheet);
    const venta = ventasAntes.find(row => numero_(row.Venta_ID) === ventaId);
    if (!venta || esRegistroAnulado_(venta.Estado_Registro)) {
      throw new Error('La venta ya no esta disponible para eliminar.');
    }

    const detalleAntes = leerObjetosConMeta_(detalleSheet);
    const pagosAntes = leerObjetosConMeta_(pagosSheet);
    const distribucionAntes = leerObjetosConMeta_(distribucionSheet);
    const ventasEnvioAntes = ventasEnvioCanonica ? leerObjetosConMeta_(ventasEnvioSheet) : [];
    const costoDetalleAntes = costoDetalleRef.ok ? leerObjetosConMeta_(costoDetalleRef.sheet) : [];

    const ventasDespues = ventasAntes.filter(row => numero_(row.Venta_ID) !== ventaId);
    const detalleDespues = detalleAntes.filter(row => numero_(row.Venta_ID) !== ventaId);
    const pagosDespues = pagosAntes.filter(row => numero_(row.Venta_ID) !== ventaId);
    const distribucionDespues = distribucionAntes.filter(row => numero_(row.Venta_ID) !== ventaId);
    const ventasEnvioDespues = ventasEnvioAntes.filter(row => numero_(row.Venta_ID) !== ventaId);
    const costoDetalleDespues = costoDetalleAntes.filter(row => numero_(row.Venta_ID) !== ventaId);

    const filasVenta = rows => rows.filter(row => numero_(row.Venta_ID) === ventaId);
    const planes = [
      planificarEliminacionFilasQTAS_(ventasSheet, ventasHeaders, filasVenta(ventasAntes)),
      planificarEliminacionFilasQTAS_(detalleSheet, detalleHeaders, filasVenta(detalleAntes)),
      planificarEliminacionFilasQTAS_(pagosSheet, pagosHeaders, filasVenta(pagosAntes)),
      planificarEliminacionFilasQTAS_(distribucionSheet, distribucionHeaders, filasVenta(distribucionAntes))
    ];
    if (ventasEnvioCanonica) {
      planes.push(planificarEliminacionFilasQTAS_(ventasEnvioSheet,
        getHeaders_(ventasEnvioSheet), filasVenta(ventasEnvioAntes)));
    }
    if (costoDetalleRef.ok) {
      planes.push(planificarEliminacionFilasQTAS_(costoDetalleRef.sheet,
        costoDetalleRef.headers, filasVenta(costoDetalleAntes)));
    }
    planes.forEach(plan => ejecutarEliminacionFilasQTAS_(plan));

    // Una venta eliminada no debe quedar pendiente para el postproceso diferido.
    // Evitar especialmente que una entrada obsoleta se aplique cuando se reutilice su ID.
    const colaAnterior = leerColaPostVentaQTAS_();
    const colaActual = colaAnterior.filter(item =>
      texto_(item.spreadsheetId) !== ss.getId() || numero_(item.ventaId) !== ventaId
    );
    if (colaActual.length !== colaAnterior.length) guardarColaPostVentaQTAS_(colaActual);

    // La tabla de costos es derivada; en hojas filtradas el deleteRows puede dejar
    // una fila residual. Leer despues del borrado y vaciar SOLO el registro
    // identificado, sin reescribir las filas historicas supervivientes.
    if (costoDetalleRef.ok) {
      SpreadsheetApp.flush();
      const costosResiduales = leerObjetosConMeta_(costoDetalleRef.sheet)
        .filter(row => numero_(row.Venta_ID) === ventaId);
      if (costosResiduales.length) {
        const columnaVenta = costoDetalleRef.headers.indexOf('Venta_ID');
        const columnaDetalle = costoDetalleRef.headers.indexOf('Detalle_Costo_ID');
        if (columnaVenta < 0 || columnaDetalle < 0) {
          throw new Error('No se puede verificar la estructura de costos antes de limpiar los residuos.');
        }
        costosResiduales.forEach(row => {
          const range = costoDetalleRef.sheet.getRange(
            row.__rowNumber, 1, 1, costoDetalleRef.headers.length
          );
          const actual = range.getValues()[0];
          if (numero_(actual[columnaVenta]) !== ventaId ||
              texto_(actual[columnaDetalle]) !== texto_(row.Detalle_Costo_ID)) {
            throw new Error('La fila residual de costos cambio. Se cancela la limpieza de seguridad.');
          }
          range.clearContent();
        });
        SpreadsheetApp.flush();
        const pendientes = leerObjetosConMeta_(costoDetalleRef.sheet)
          .filter(row => numero_(row.Venta_ID) === ventaId);
        if (pendientes.length) {
          throw new Error('Persisten costos de la venta eliminada tras la limpieza selectiva.');
        }
        Logger.log('Se limpiaron ' + costosResiduales.length +
          ' filas de costos residuales de la venta ' + ventaId);
      }
    }

    const secuenciaVenta = resincronizarIdNumericoPersistenteQTAS_(
      'venta_id',
      ventasSheet,
      'Venta_ID'
    );
    const inventario = eliminarMovimientosInventarioPorFuentesQTAS_({
      ss: ss,
      ventaId: ventaId,
      detalleIds: detalleAntes
        .filter(row => numero_(row.Venta_ID) === ventaId)
        .map(row => texto_(row.Detalle_ID))
    });
    limpiarCachesEjecucionQTAS_();

    return {
      ok: true,
      ventaId: ventaId,
      nombre: texto_(venta.Nombre),
      secuenciaVenta: secuenciaVenta,
      removed: {
        ventas: ventasAntes.length - ventasDespues.length,
        detalle: detalleAntes.length - detalleDespues.length,
        pagos: pagosAntes.length - pagosDespues.length,
        distribucionIngresos: distribucionAntes.length - distribucionDespues.length,
        ventasEnvio: ventasEnvioAntes.length - ventasEnvioDespues.length,
        ventaDetalleCostosCalculado: costoDetalleAntes.length - costoDetalleDespues.length
      },
      inventario: inventario,
      dashboard: dashboardVentasConsistenteQTAS_()
    };
  });
}

function dashboardVentasDesdeEstadoQTAS_(estado) {
  const source = estado || construirEstadoVentasQTAS_();
  return {
    deudores: construirDeudoresQTAS_(source),
    ventasPendientes: ventasPendientesDesdeEstadoQTAS_(source),
    enviosPendientes: construirEnviosPendientesQTAS_(source),
    ventasRecientes: ventasRecientesDesdeEstadoQTAS_(source)
  };
}

function dashboardVentasConsistenteQTAS_() {
  return dashboardVentasDesdeEstadoQTAS_(construirEstadoVentasQTAS_());
}

function asegurarHojaVentasEnvioSeguimientoQTAS_(ss, options) {
  const spreadsheet = ss || SpreadsheetApp.getActive();
  const settings = Object.assign({
    create: false,
    validate: true
  }, options || {});
  let sheet = spreadsheet.getSheetByName(QTAS.sheets.ventasEnvio);

  if (!sheet) {
    if (!settings.create) return null;
    return asegurarHojaModelo_(spreadsheet, QTAS.sheets.ventasEnvio, QTAS.schemas[QTAS.sheets.ventasEnvio]);
  }

  if (settings.validate !== false) {
    asegurarColumnasSeguimientoVentasQTAS_(sheet);
  }

  return sheet;
}

function obtenerHojaVentasEnvioQTAS_(ss, options) {
  return asegurarHojaVentasEnvioSeguimientoQTAS_(ss, options);
}

function asegurarColumnasSeguimientoVentasQTAS_(sheet) {
  const expected = QTAS.schemas[QTAS.sheets.ventasEnvio];
  const headers = getHeaders_(sheet);

  if (headersIguales_(headers, expected)) return;

  const esPrefijoCompatible = headers.length < expected.length &&
    headers.every((header, index) => header === expected[index]);
  if (!esPrefijoCompatible) {
    throw new Error(
      `La hoja ${QTAS.sheets.ventasEnvio} no coincide con la estructura esperada. ` +
      'No se modifico ninguna fila; revisa los encabezados antes de continuar.'
    );
  }

  const columnasNuevas = expected.slice(headers.length);
  sheet.getRange(1, headers.length + 1, 1, columnasNuevas.length).setValues([columnasNuevas]);
  sheet.getRange(1, 1, 1, expected.length).setFontWeight('bold');
  sheet.setFrozenRows(1);
  limpiarCacheHeadersHojaQTAS_(sheet);
}

function leerEstadosEnvioVentasQTAS_(ss) {
  const sheet = obtenerHojaVentasEnvioQTAS_(ss, { create: false, validate: true });
  if (!sheet) return [];
  return leerObjetosConMeta_(sheet);
}

function normalizarEstadoEnvioVentaQTAS_(value) {
  const normalizado = normalizarClaveTexto_(value);
  if (normalizado === normalizarClaveTexto_(QTAS.status.envio.pendiente)) {
    return QTAS.status.envio.pendiente;
  }
  if (normalizado === normalizarClaveTexto_(QTAS.status.envio.enviado)) {
    return QTAS.status.envio.enviado;
  }
  return '';
}

function normalizarTipoEntregaVentaQTAS_(value) {
  const normalizado = normalizarClaveTexto_(value);
  if (normalizado === 'recoge' || normalizado === 'recogida') return 'Recoge';
  return 'Envio';
}

function normalizarEstadoCuadreVentaQTAS_(value) {
  const normalizado = normalizarClaveTexto_(value);
  if (normalizado === normalizarClaveTexto_(QTAS.status.cuadre.pendiente)) {
    return QTAS.status.cuadre.pendiente;
  }
  if (normalizado === normalizarClaveTexto_(QTAS.status.cuadre.resuelto)) {
    return QTAS.status.cuadre.resuelto;
  }
  return '';
}

function upsertEstadoEnvioVentaQTAS_(context) {
  const ss = context && context.ss ? context.ss : SpreadsheetApp.getActive();
  const sheet = context && context.sheet
    ? context.sheet
    : obtenerHojaVentasEnvioQTAS_(ss, { create: true, validate: true });
  const headers = context && context.headers
    ? context.headers
    : QTAS.schemas[QTAS.sheets.ventasEnvio];
  const rows = context && context.rows ? context.rows : leerObjetosConMeta_(sheet);
  const ventaId = numero_(context && context.ventaId);
  const ahora = context && context.ahora ? context.ahora : new Date();
  const estadoEnvio = normalizarEstadoEnvioVentaQTAS_(context && context.estadoEnvio);

  if (ventaId <= 0) {
    throw new Error('Falta la venta para actualizar el envio.');
  }
  if (!estadoEnvio) {
    throw new Error('Estado de envio invalido.');
  }

  const existente = rows.find(row => numero_(row.Venta_ID) === ventaId) || null;
  const actualizado = Object.assign({}, existente || {}, {
    Venta_ID: ventaId,
    Estado_Envio: estadoEnvio,
    Fecha_Pendiente_Envio: existente ? existente.Fecha_Pendiente_Envio : '',
    Fecha_Envio: existente ? existente.Fecha_Envio : '',
    Comentario_Envio: texto_(context && context.comentarioEnvio) || texto_(existente && existente.Comentario_Envio),
    Tipo_Entrega: texto_(context && context.tipoEntrega)
      ? normalizarTipoEntregaVentaQTAS_(context.tipoEntrega)
      : normalizarTipoEntregaVentaQTAS_(existente && existente.Tipo_Entrega),
    Estado_Cuadre: normalizarEstadoCuadreVentaQTAS_(existente && existente.Estado_Cuadre),
    Fecha_Pendiente_Cuadre: existente ? existente.Fecha_Pendiente_Cuadre : '',
    Fecha_Resuelto_Cuadre: existente ? existente.Fecha_Resuelto_Cuadre : '',
    Comentario_Cuadre: texto_(existente && existente.Comentario_Cuadre),
    Creado_En: existente && existente.Creado_En ? existente.Creado_En : ahora,
    Actualizado_En: ahora
  });

  if (estadoEnvio === QTAS.status.envio.pendiente) {
    actualizado.Fecha_Pendiente_Envio = existente && existente.Fecha_Pendiente_Envio
      ? existente.Fecha_Pendiente_Envio
      : ahora;
    actualizado.Fecha_Envio = '';
  } else if (estadoEnvio === QTAS.status.envio.enviado) {
    actualizado.Fecha_Envio = ahora;
  }

  if (existente) {
    actualizarFilaObjeto_(sheet, existente.__rowNumber, headers, actualizado);
  } else {
    escribirFilas_(sheet, [filaDesdeHeaders_(headers, actualizado)]);
  }

  return actualizado;
}

function construirEnviosPendientesQTAS_(estado, seguimientos) {
  const source = estado || construirEstadoVentasQTAS_();
  const mapaEnvios = {};

  (seguimientos || leerEstadosEnvioVentasQTAS_()).forEach(row => {
    const ventaId = numero_(row.Venta_ID);
    const estadoEnvio = normalizarEstadoEnvioVentaQTAS_(row.Estado_Envio);
    if (ventaId <= 0 || estadoEnvio !== QTAS.status.envio.pendiente) return;
    mapaEnvios[ventaId] = row;
  });

  return (source.ventasActualizadas || [])
    .filter(venta =>
      texto_(venta.Estado_Registro) !== QTAS.status.registro.anulado &&
      mapaEnvios[numero_(venta.Venta_ID)]
    )
    .map(venta => {
      const ventaId = numero_(venta.Venta_ID);
      const envio = mapaEnvios[ventaId];
      const fechaVenta = valorFechaVentaCanonicaQTAS_(venta, new Date());
      const fechaPendiente = envio && envio.Fecha_Pendiente_Envio
        ? envio.Fecha_Pendiente_Envio
        : fechaVenta;
      const saldo = redondear_(numero_(venta.Saldo));

      return {
        ventaId: ventaId,
        clienteId: texto_(venta.Cliente_ID),
        nombre: texto_(venta.Nombre),
        fechaVenta: fechaInput_(fechaVenta),
        fechaPendienteEnvio: fechaInput_(fechaPendiente),
        productos: texto_(venta.Productos_Resumen),
        estadoPago: texto_(venta.Estado_Pago),
        saldo: saldo,
        tipoEntrega: normalizarTipoEntregaVentaQTAS_(envio && envio.Tipo_Entrega),
        comentarioEnvio: texto_(envio && envio.Comentario_Envio),
        label: [
          `V${ventaId}`,
          texto_(venta.Nombre),
          texto_(venta.Estado_Pago) || QTAS.status.pago.pendiente
        ].filter(Boolean).join(' | ')
      };
    })
    .sort((a, b) => {
      const delta = fecha_(a.fechaPendienteEnvio) - fecha_(b.fechaPendienteEnvio);
      return delta !== 0 ? delta : numero_(a.ventaId) - numero_(b.ventaId);
    });
}

function marcarVentaParaCuadreQTAS(payload) {
  return withScriptLock_('marcar venta para cuadrar', () => {
    validarModeloSoloLecturaQTAS_({
      sheetNames: [QTAS.sheets.ventas, QTAS.sheets.pagos, QTAS.sheets.ventasEnvio],
      validarConfig: false
    });

    const ventaId = numero_(payload && payload.ventaId);
    const comentario = texto_(payload && payload.comentarioCuadre);
    if (ventaId <= 0) throw new Error('Falta la venta para cuadrar.');
    if (!comentario) throw new Error('Describe brevemente que se debe cuadrar.');

    const ss = SpreadsheetApp.getActive();
    const ventas = leerObjetosConMeta_(ss.getSheetByName(QTAS.sheets.ventas));
    const venta = ventas.find(row => numero_(row.Venta_ID) === ventaId);
    if (!venta || esRegistroAnulado_(venta.Estado_Registro)) {
      throw new Error('La venta no esta disponible para cuadrar.');
    }

    upsertEstadoCuadreVentaQTAS_({
      ss: ss,
      ventaId: ventaId,
      estadoCuadre: QTAS.status.cuadre.pendiente,
      comentarioCuadre: comentario,
      ahora: new Date()
    });

    return {
      ok: true,
      ventaId: ventaId,
      estadoCuadre: QTAS.status.cuadre.pendiente,
      comentarioCuadre: comentario
    };
  });
}

function resolverVentaCuadreQTAS(payload) {
  return withScriptLock_('resolver venta cuadrada', () => {
    validarModeloSoloLecturaQTAS_({
      sheetNames: [QTAS.sheets.ventas, QTAS.sheets.pagos, QTAS.sheets.ventasEnvio],
      validarConfig: false
    });

    const ventaId = numero_(payload && payload.ventaId);
    if (ventaId <= 0) throw new Error('Falta la venta a resolver.');

    const ss = SpreadsheetApp.getActive();
    const seguimiento = leerEstadosEnvioVentasQTAS_(ss)
      .find(row => numero_(row.Venta_ID) === ventaId);
    if (!seguimiento || normalizarEstadoCuadreVentaQTAS_(seguimiento.Estado_Cuadre) !== QTAS.status.cuadre.pendiente) {
      throw new Error('La venta no tiene un cuadre pendiente.');
    }

    upsertEstadoCuadreVentaQTAS_({
      ss: ss,
      ventaId: ventaId,
      estadoCuadre: QTAS.status.cuadre.resuelto,
      comentarioCuadre: texto_(payload && payload.comentarioCuadre),
      ahora: new Date()
    });

    return {
      ok: true,
      ventaId: ventaId,
      estadoCuadre: QTAS.status.cuadre.resuelto
    };
  });
}

function getResumenVentaParaCuadreQTAS(payload) {
  validarModeloSoloLecturaQTAS_({
    sheetNames: [QTAS.sheets.ventas, QTAS.sheets.pagos, QTAS.sheets.ventasEnvio],
    validarConfig: false
  });

  const ventaId = numero_(payload && payload.ventaId);
  if (ventaId <= 0) throw new Error('Falta la venta para consultar.');

  const ss = SpreadsheetApp.getActive();
  const venta = leerObjetos_(ss.getSheetByName(QTAS.sheets.ventas))
    .find(row => numero_(row.Venta_ID) === ventaId && !esRegistroAnulado_(row.Estado_Registro));
  if (!venta) throw new Error('La venta no esta disponible.');

  const pagos = leerObjetos_(ss.getSheetByName(QTAS.sheets.pagos))
    .filter(row => numero_(row.Venta_ID) === ventaId && !esRegistroAnulado_(row.Estado_Registro));
  const seguimiento = leerEstadosEnvioVentasQTAS_(ss)
    .find(row => numero_(row.Venta_ID) === ventaId) || null;
  return resumenVentaParaCuadreQTAS_(venta, pagos, seguimiento);
}

function upsertEstadoCuadreVentaQTAS_(context) {
  const ss = context && context.ss ? context.ss : SpreadsheetApp.getActive();
  const sheet = context && context.sheet
    ? context.sheet
    : obtenerHojaVentasEnvioQTAS_(ss, { create: true, validate: true });
  const headers = context && context.headers ? context.headers : getHeaders_(sheet);
  const rows = context && context.rows ? context.rows : leerObjetosConMeta_(sheet);
  const ventaId = numero_(context && context.ventaId);
  const ahora = context && context.ahora ? context.ahora : new Date();
  const estadoCuadre = normalizarEstadoCuadreVentaQTAS_(context && context.estadoCuadre);

  if (ventaId <= 0) throw new Error('Falta la venta para cuadrar.');
  if (!estadoCuadre) throw new Error('Estado de cuadre invalido.');

  const existente = rows.find(row => numero_(row.Venta_ID) === ventaId) || null;
  const actualizado = Object.assign({}, existente || {}, {
    Venta_ID: ventaId,
    Estado_Envio: normalizarEstadoEnvioVentaQTAS_(existente && existente.Estado_Envio),
    Fecha_Pendiente_Envio: existente ? existente.Fecha_Pendiente_Envio : '',
    Fecha_Envio: existente ? existente.Fecha_Envio : '',
    Comentario_Envio: texto_(existente && existente.Comentario_Envio),
    Tipo_Entrega: normalizarTipoEntregaVentaQTAS_(existente && existente.Tipo_Entrega),
    Estado_Cuadre: estadoCuadre,
    Fecha_Pendiente_Cuadre: existente ? existente.Fecha_Pendiente_Cuadre : '',
    Fecha_Resuelto_Cuadre: existente ? existente.Fecha_Resuelto_Cuadre : '',
    Comentario_Cuadre: texto_(context && context.comentarioCuadre) || texto_(existente && existente.Comentario_Cuadre),
    Creado_En: existente && existente.Creado_En ? existente.Creado_En : ahora,
    Actualizado_En: ahora
  });

  if (estadoCuadre === QTAS.status.cuadre.pendiente) {
    actualizado.Fecha_Pendiente_Cuadre = existente && existente.Fecha_Pendiente_Cuadre
      ? existente.Fecha_Pendiente_Cuadre
      : ahora;
    actualizado.Fecha_Resuelto_Cuadre = '';
  } else {
    actualizado.Fecha_Resuelto_Cuadre = ahora;
  }

  if (existente) {
    actualizarFilaObjeto_(sheet, existente.__rowNumber, headers, actualizado);
  } else {
    escribirFilas_(sheet, [filaDesdeHeaders_(headers, actualizado)]);
  }

  return actualizado;
}

function construirCuadresPendientesQTAS_(estado, ss, options) {
  const source = estado || construirEstadoVentasQTAS_();
  const settings = options || {};
  const pagos = (settings.pagos || leerObjetos_((ss || SpreadsheetApp.getActive()).getSheetByName(QTAS.sheets.pagos)))
    .filter(row => !esRegistroAnulado_(row.Estado_Registro));
  const pagosPorVenta = pagos.reduce((acc, pago) => {
    const ventaId = numero_(pago.Venta_ID);
    if (ventaId <= 0) return acc;
    if (!acc[ventaId]) acc[ventaId] = [];
    acc[ventaId].push(pago);
    return acc;
  }, {});
  const seguimientos = settings.seguimientos || leerEstadosEnvioVentasQTAS_(ss);
  const cuadrePorVenta = seguimientos.reduce((acc, row) => {
    const ventaId = numero_(row.Venta_ID);
    if (ventaId > 0 && normalizarEstadoCuadreVentaQTAS_(row.Estado_Cuadre) === QTAS.status.cuadre.pendiente) {
      acc[ventaId] = row;
    }
    return acc;
  }, {});

  return (source.ventasActualizadas || [])
    .filter(venta =>
      texto_(venta.Estado_Registro) !== QTAS.status.registro.anulado &&
      cuadrePorVenta[numero_(venta.Venta_ID)]
    )
    .map(venta => resumenVentaParaCuadreQTAS_(
      venta,
      pagosPorVenta[numero_(venta.Venta_ID)] || [],
      cuadrePorVenta[numero_(venta.Venta_ID)]
    ))
    .sort((a, b) => {
      const fechaA = fecha_(a.fechaPendienteCuadre || a.fechaVenta);
      const fechaB = fecha_(b.fechaPendienteCuadre || b.fechaVenta);
      return fechaA.getTime() - fechaB.getTime();
    });
}

function resumenVentaParaCuadreQTAS_(venta, pagos, seguimiento) {
  const fechaVenta = valorFechaVentaCanonicaQTAS_(venta, new Date());
  const fechaPendiente = seguimiento && seguimiento.Fecha_Pendiente_Cuadre
    ? seguimiento.Fecha_Pendiente_Cuadre
    : fechaVenta;
  const pagosResumen = resumenMediosPagoVentaQTAS_(pagos);

  return {
    ventaId: numero_(venta.Venta_ID),
    nombre: texto_(venta.Nombre),
    fechaVenta: fechaInput_(fechaVenta),
    fechaPendienteCuadre: fechaInput_(fechaPendiente),
    productos: texto_(venta.Productos_Resumen),
    totalVenta: redondear_(numero_(venta.Total_Venta)),
    totalPagado: redondear_(numero_(venta.Total_Pagado)),
    saldo: redondear_(numero_(venta.Saldo)),
    estadoPago: texto_(venta.Estado_Pago),
    tipoEntrega: normalizarTipoEntregaVentaQTAS_(seguimiento && seguimiento.Tipo_Entrega),
    mediosPagoTexto: pagosResumen.texto,
    mediosPago: pagosResumen.items,
    motivoCuadre: texto_(seguimiento && seguimiento.Comentario_Cuadre),
    estadoCuadre: normalizarEstadoCuadreVentaQTAS_(seguimiento && seguimiento.Estado_Cuadre)
  };
}

function resumenMediosPagoVentaQTAS_(pagos) {
  const agrupados = {};

  (pagos || []).forEach(pago => {
    const medio = texto_(pago.Medio_Pago) || 'Sin medio';
    const key = normalizarClaveTexto_(medio) || medio;
    if (!agrupados[key]) {
      agrupados[key] = { medio: medio, monto: 0 };
    }
    agrupados[key].monto = redondear_(agrupados[key].monto + numero_(pago.Monto_Pago));
  });

  const items = Object.keys(agrupados)
    .map(key => agrupados[key])
    .sort((a, b) => a.medio.localeCompare(b.medio));
  return {
    items: items,
    texto: items.length
      ? items.map(item => `${item.medio}: ${moneda_(item.monto)}`).join(' | ')
      : 'Sin pago registrado'
  };
}

function ventasPendientesDesdeEstadoQTAS_(estado) {
  const source = estado || construirEstadoVentasQTAS_();

  return (source.pendientes || [])
    .slice()
    .sort((a, b) => {
      const delta = fecha_(a.fechaVenta) - fecha_(b.fechaVenta);
      return delta !== 0 ? delta : numero_(a.ventaId) - numero_(b.ventaId);
    })
    .map(item => ({
      ventaId: numero_(item.ventaId),
      nombre: item.nombre,
      clienteId: item.clienteId,
      fechaVenta: fechaInput_(item.fechaVenta),
      saldo: item.saldo,
      productos: item.productos,
      label: `V${item.ventaId} | ${item.nombre} | ${moneda_(item.saldo)} | ${fechaInput_(item.fechaVenta)}`
    }));
}

function ventasRecientesDesdeEstadoQTAS_(estado) {
  const source = estado || construirEstadoVentasQTAS_();

  return (source.ventasActualizadas || [])
    .filter(venta =>
      texto_(venta.Venta_ID) &&
      texto_(venta.Estado_Registro) !== QTAS.status.registro.anulado
    )
    .slice()
    .sort((a, b) => {
      const fechaA = valorFechaVentaCanonicaQTAS_(a, new Date());
      const fechaB = valorFechaVentaCanonicaQTAS_(b, new Date());
      if (fechaA.getTime() !== fechaB.getTime()) return fechaB - fechaA;
      return numero_(b.Venta_ID) - numero_(a.Venta_ID);
    })
    .slice(0, 12)
    .map(venta => ({
      ventaId: numero_(venta.Venta_ID),
      clienteId: texto_(venta.Cliente_ID),
      nombre: texto_(venta.Nombre),
      fechaVenta: fechaInput_(valorFechaVentaCanonicaQTAS_(venta, new Date())),
      totalVenta: redondear_(numero_(venta.Total_Venta)),
      totalPagado: redondear_(numero_(venta.Total_Pagado)),
      saldo: redondear_(numero_(venta.Saldo)),
      estadoPago: texto_(venta.Estado_Pago),
      productos: texto_(venta.Productos_Resumen)
    }));
}

function listarVentasRecientesDirectasQTAS_(spreadsheet, ventas) {
  const ss = spreadsheet || SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(QTAS.sheets.ventas);
  if (!sheet) return [];

  return (ventas || leerObjetos_(sheet))
    .filter(row => texto_(row.Venta_ID) && !esRegistroAnulado_(row.Estado_Registro))
    .sort((a, b) => {
      const fechaA = valorFechaVentaCanonicaQTAS_(a, new Date());
      const fechaB = valorFechaVentaCanonicaQTAS_(b, new Date());
      if (fechaA.getTime() !== fechaB.getTime()) return fechaB - fechaA;
      return numero_(b.Venta_ID) - numero_(a.Venta_ID);
    })
    .slice(0, 12)
    .map(venta => ({
      ventaId: numero_(venta.Venta_ID),
      clienteId: texto_(venta.Cliente_ID),
      nombre: texto_(venta.Nombre),
      fechaVenta: fechaInput_(valorFechaVentaCanonicaQTAS_(venta, new Date())),
      totalVenta: redondear_(numero_(venta.Total_Venta)),
      totalPagado: redondear_(numero_(venta.Total_Pagado)),
      saldo: redondear_(numero_(venta.Saldo)),
      estadoPago: texto_(venta.Estado_Pago),
      productos: texto_(venta.Productos_Resumen)
    }));
}

function construirEstadoVentasQTAS_(options) {
  const settings = options || {};
  const ss = settings.ss || SpreadsheetApp.getActive();
  const ventasSheet = ss.getSheetByName(QTAS.sheets.ventas);
  const pagosSheet = ss.getSheetByName(QTAS.sheets.pagos);
  const ventas = settings.ventas || leerObjetos_(ventasSheet);
  const pagos = (settings.pagos || leerObjetos_(pagosSheet)).filter(row => !esRegistroAnulado_(row.Estado_Registro));
  const pagosPorVenta = {};

  pagos.forEach(pago => {
    const ventaId = texto_(pago.Venta_ID);
    pagosPorVenta[ventaId] = redondear_((pagosPorVenta[ventaId] || 0) + numero_(pago.Monto_Pago));
  });

  const ventasActualizadas = [];
  const pendientes = [];

  ventas.forEach(venta => {
    const ventaId = texto_(venta.Venta_ID);
    if (!ventaId) return;

    const totalVenta = redondear_(numero_(venta.Total_Venta));
    const totalPagado = redondear_(pagoPorVentaSeguraQTAS_(pagosPorVenta, ventaId));
    const estadoRegistro = esRegistroAnulado_(venta.Estado_Registro) ||
      normalizarClaveTexto_(venta.Estado_Pago) === normalizarClaveTexto_(QTAS.status.pago.anulado)
      ? QTAS.status.registro.anulado
      : QTAS.status.registro.activo;
    const saldo = estadoRegistro === QTAS.status.registro.anulado
      ? 0
      : redondear_(Math.max(totalVenta - totalPagado, 0));
    const estadoPago = obtenerEstadoPago_(totalVenta, totalPagado, estadoRegistro);
    const fechaVenta = valorFechaVentaCanonicaQTAS_(venta, new Date());

    const ventaActualizada = Object.assign({}, venta, {
      Total_Pagado: totalPagado,
      Saldo: saldo,
      Estado_Pago: estadoPago,
      Fecha_Venta: fechaVenta,
      Estado_Registro: estadoRegistro
    });

    ventasActualizadas.push(ventaActualizada);
    if (estadoRegistro !== QTAS.status.registro.anulado && saldo > 0) {
      pendientes.push({
        ventaId: numero_(ventaId),
        clienteId: texto_(venta.Cliente_ID),
        nombre: texto_(venta.Nombre),
        fechaVenta: fechaVenta,
        saldo: saldo,
        productos: texto_(venta.Productos_Resumen)
      });
    }
  });

  return {
    ventasActualizadas,
    pendientes
  };
}

function construirDeudoresQTAS_(estado) {
  const source = estado || construirEstadoVentasQTAS_();
  const deudasPorCliente = agrupar_(
    source.pendientes,
    item => texto_(item.clienteId) || normalizarClaveTexto_(item.nombre)
  );

  return Object.keys(deudasPorCliente)
    .map(key => {
      const ventasCliente = deudasPorCliente[key];
      const primera = ventasCliente[0];
      const saldoTotal = redondear_(sumar_(ventasCliente.map(item => item.saldo)));
      const ultimaFecha = ventasCliente
        .map(item => fecha_(item.fechaVenta))
        .sort((a, b) => b - a)[0];
      const detalle = ventasCliente
        .sort((a, b) => fecha_(a.fechaVenta) - fecha_(b.fechaVenta))
        .map(item => `V${item.ventaId}: ${moneda_(item.saldo)} - ${item.productos}`)
        .join(' | ');

      return {
        Cliente_ID: primera.clienteId,
        Nombre: primera.nombre,
        Saldo_Total: saldoTotal,
        Ventas_Pendientes: ventasCliente.length,
        Ultima_Fecha: ultimaFecha,
        Detalle_Ventas: detalle
      };
    })
    .sort((a, b) => numero_(b.Saldo_Total) - numero_(a.Saldo_Total));
}

function prepararLineaVentaQTAS_(context) {
  const linea = context.linea;
  const producto = texto_(linea.producto);
  const cantidad = redondear_(numero_(linea.cantidad));
  const unidad = normalizarUnidadCanonicaQTAS_(linea.unidad);
  const precioLista = redondear_(
    obtenerPrecioVigenteDesdeCache_(
      context.priceCache,
      producto,
      unidad,
      context.fechaVenta
    )
  );
  const precioVendidoUnitario = linea.precioVendidoUnitario === '' || linea.precioVendidoUnitario === undefined
    ? precioLista
    : redondear_(numero_(linea.precioVendidoUnitario));
  const descuentoLinea = redondear_(numero_(linea.descuentoLinea));
  const subtotalBruto = redondear_(cantidad * precioVendidoUnitario);

  if (cantidad <= 0) {
    throw new Error(`Cantidad invalida en la linea ${context.index + 1}.`);
  }
  if (precioVendidoUnitario <= 0) {
    throw new Error(`Precio vendido invalido en la linea ${context.index + 1}.`);
  }
  if (descuentoLinea < 0) {
    throw new Error(`Descuento invalido en la linea ${context.index + 1}.`);
  }
  if (descuentoLinea > subtotalBruto + 0.009) {
    throw new Error(`El descuento no puede ser mayor al subtotal bruto en la linea ${context.index + 1}.`);
  }

  const subtotalNeto = redondear_(subtotalBruto - descuentoLinea);

  return {
    subtotalNeto,
    row: {
      Detalle_ID: detalleId_(context.ventaId, context.index + 1),
      Venta_ID: context.ventaId,
      Fecha_Venta: context.fechaVenta,
      Cliente_ID: context.clienteId,
      Nombre: context.clienteNombre,
      Producto_Estandar: producto,
      Cantidad: cantidad,
      Unidad: unidad,
      Precio_Lista: precioLista,
      Precio_Vendido_Unitario: precioVendidoUnitario,
      Descuento_Linea: descuentoLinea,
      Subtotal_Bruto: subtotalBruto,
      Subtotal_Neto: subtotalNeto,
      Comentario_Linea: texto_(linea.comentarioLinea),
      Estado_Registro: QTAS.status.registro.activo
    }
  };
}

function prepararPagosVentaQTAS_(context) {
  const rows = [];
  let totalPagado = 0;

  context.pagos.forEach((pago, index) => {
    const monto = redondear_(numero_(pago.monto));
    if (monto <= 0) return;

    const fechaPago = resolverFechaOperacion_(pago.fechaPago || context.fechaPagoDefault, context.creadoEn);
    const snapshotDistribucionPago = obtenerSnapshotDistribucionDesdeCache_(
      context.distributionCache,
      fechaPago
    );
    totalPagado = redondear_(totalPagado + monto);

    rows.push({
      Pago_ID: siguientePagoIdVentaSimpleQTAS_(context.ventaId, index + 1),
      Venta_ID: context.ventaId,
      Fecha_Pago: combinarFechaYHora_(fechaPago, context.creadoEn),
      Medio_Pago: normalizarMedioPagoQTAS_(pago.medio),
      Monto_Pago: monto,
      Comentario_Pago: texto_(pago.comentarioPago),
      Regla_Distribucion_Pago_ID: snapshotDistribucionPago.reglaId,
      Steve_Pct_Pago: snapshotDistribucionPago.steve,
      Majo_Pct_Pago: snapshotDistribucionPago.majo,
      Mush_Pct_Pago: snapshotDistribucionPago.mush,
      Estado_Registro: QTAS.status.registro.activo
    });
  });

  return {
    rows,
    totalPagado
  };
}

function resolverClienteQTAS_(input, ahora, options) {
  const settings = options || {};
  if (!input || !texto_(input.nombre)) {
    throw new Error('Falta el nombre del cliente.');
  }

  const nombre = texto_(input.nombre);
  const clienteIdBuscado = texto_(input.clienteId);
  if (input.confirmadoCatalogo === true && clienteIdBuscado) {
    return {
      clienteId: clienteIdBuscado,
      nombre: nombre
    };
  }

  const ss = settings.ss || SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(QTAS.sheets.clientes);
  const headers = QTAS.schemas[QTAS.sheets.clientes];
  const colClienteId = headers.indexOf('Cliente_ID') + 1;
  const colNombre = headers.indexOf('Nombre') + 1;

  if (!colClienteId || !colNombre) {
    throw new Error('La hoja Clientes no tiene la estructura esperada.');
  }

  let existente = null;

  // Con nombres historicos poco estandarizados, solo reutilizamos clientes
  // cuando llega un Cliente_ID concreto desde el catalogo.
  if (clienteIdBuscado) {
    const lastRow = sheet ? sheet.getLastRow() : 0;
    if (lastRow >= 2) {
      const ids = sheet.getRange(2, colClienteId, lastRow - 1, 1).getValues().flat().map(texto_);
      const indexById = ids.findIndex(value => value === clienteIdBuscado);
      if (indexById >= 0) {
        const values = sheet.getRange(indexById + 2, 1, 1, headers.length).getValues()[0];
        existente = { __rowNumber: indexById + 2 };
        headers.forEach((header, headerIndex) => {
          existente[header] = values[headerIndex];
        });
      }
    }
  }

  if (existente) {
    const nombreResuelto = texto_(existente.Nombre) || nombre;
    const actualizado = Object.assign({}, existente, {
      Nombre: nombreResuelto,
      Activo: true
    });

    const nombreActual = texto_(existente.Nombre);
    const necesitaActualizar = !estaActivo_(existente.Activo) ||
      nombreActual !== nombreResuelto;

    if (necesitaActualizar) {
      actualizado.Actualizado_En = ahora;
      actualizarFilaObjeto_(sheet, existente.__rowNumber, headers, actualizado);
    }

    return {
      clienteId: texto_(actualizado.Cliente_ID),
      nombre: texto_(actualizado.Nombre) || nombre
    };
  }

  const clienteId = siguienteIdConPrefijoPersistenteQTAS_('cliente_id', sheet, 'Cliente_ID', 'CLI-');
  const nuevoCliente = {
    Cliente_ID: clienteId,
    Nombre: nombre,
    Activo: true,
    Creado_En: ahora,
    Actualizado_En: ahora
  };

  escribirFilas_(sheet, [filaDesdeHeaders_(headers, nuevoCliente)]);

  return {
    clienteId: clienteId,
    nombre: nombre
  };
}

function validarPagoPendienteQTAS_(payload) {
  if (!payload) throw new Error('Pago vacio.');
  if (numero_(payload.ventaId) <= 0) throw new Error('Falta la venta pendiente.');
  if (!texto_(payload.medio)) throw new Error('Falta el medio de pago.');
  if (numero_(payload.monto) <= 0) throw new Error('El monto debe ser mayor a cero.');
}

function pagoPorVentaSeguraQTAS_(pagosPorVenta, ventaId) {
  return pagosPorVenta[texto_(ventaId)] || 0;
}

function pagoSheetRowsQTAS_(sheet) {
  return leerObjetos_(sheet);
}

function siguientePagoIdVentaQTAS_(pagos, ventaId) {
  const prefix = `P-${String(ventaId).padStart(6, '0')}-`;
  const existentes = pagos.filter(row => numero_(row.Venta_ID) === numero_(ventaId));
  const max = existentes.reduce((value, row) => {
    const id = texto_(row.Pago_ID);
    const suffix = id.startsWith(prefix) ? id.slice(prefix.length) : '';
    return /^\d+$/.test(suffix) ? Math.max(value, Number(suffix)) : value;
  }, existentes.length);
  return siguientePagoIdVentaSimpleQTAS_(ventaId, max + 1);
}

function siguientePagoIdVentaSimpleQTAS_(ventaId, correlativo) {
  return `P-${String(ventaId).padStart(6, '0')}-${String(correlativo).padStart(2, '0')}`;
}

// Si una escritura previa quedo incompleta, bloquear nuevos cobros en vez
// de confiar en una cabecera desactualizada o sumar el pago dos veces.
function validarSaldoContraPagosQTAS_(venta, pagos) {
  const ids = new Set();
  let total = 0;
  (pagos || []).forEach(row => {
    const id = texto_(row.Pago_ID);
    if (!id || ids.has(id)) throw new Error('Pagos con identificadores faltantes o duplicados. Reconciliar la venta.');
    ids.add(id);
    if (!esRegistroAnulado_(row.Estado_Registro)) total += numero_(row.Monto_Pago);
  });
  const resumen = normalizarVentaResumenQTAS_(venta);
  if (Math.abs(redondear_(total) - resumen.Total_Pagado) > 0.009 ||
      Math.abs(numero_(venta.Saldo) - resumen.Saldo) > 0.009) {
    throw new Error('El saldo no coincide con los pagos registrados. Reconciliar la venta antes de registrar otro pago.');
  }
  return resumen;
}

function normalizarVentaResumenQTAS_(venta) {
  const totalVenta = redondear_(numero_(venta.Total_Venta));
  const totalPagado = redondear_(numero_(venta.Total_Pagado));
  const estadoRegistro = esRegistroAnulado_(venta.Estado_Registro) ||
    normalizarClaveTexto_(venta.Estado_Pago) === normalizarClaveTexto_(QTAS.status.pago.anulado)
    ? QTAS.status.registro.anulado
    : QTAS.status.registro.activo;
  const saldo = estadoRegistro === QTAS.status.registro.anulado
    ? 0
    : redondear_(Math.max(totalVenta - totalPagado, 0));

  return Object.assign({}, venta, {
    Fecha_Venta: valorFechaVentaCanonicaQTAS_(venta, new Date()),
    Total_Venta: totalVenta,
    Total_Pagado: totalPagado,
    Saldo: saldo,
    Estado_Pago: obtenerEstadoPago_(totalVenta, totalPagado, estadoRegistro),
    Estado_Registro: estadoRegistro
  });
}

function leerCuadreVentaFormularioQTAS_(ss, id) {
  const sheet = obtenerHojaVentasEnvioQTAS_(ss, { create: false, validate: true });
  if (!sheet) return null;
  const rows = leerObjetosPorIdNumericoQTAS_(sheet, 'Venta_ID', id);
  if (rows.length > 1) throw new Error('Seguimiento de venta duplicado.');
  return rows[0] || null;
}

function guardarPendienteCuadreVentaFormularioQTAS_(ss, id, solicitado, ahora) {
  const existente = leerCuadreVentaFormularioQTAS_(ss, id);
  if (existente && normalizarEstadoCuadreVentaQTAS_(existente.Estado_Cuadre) === QTAS.status.cuadre.pendiente) return true;
  // Solo Resolver certifica el cuadre. Desmarcar en el formulario no lo cierra.
  if (solicitado !== true) return false;
  const sheet = obtenerHojaVentasEnvioQTAS_(ss, { create: true, validate: true });
  upsertEstadoCuadreVentaQTAS_({ ss: ss, sheet: sheet, rows: existente ? [existente] : [], ventaId: id,
    estadoCuadre: QTAS.status.cuadre.pendiente, comentarioCuadre: 'Marcado desde el formulario', ahora: ahora || new Date() });
  return true;
}
