import { isDeepStrictEqual } from 'node:util';

function ventaPayloadBase(overrides = {}) {
  return {
    fechaVenta: '2026-06-20',
    cliente: {
      nombre: 'Cliente Test'
    },
    comentarioVenta: 'Escenario automatizado',
    lineas: [],
    pagos: [],
    devolverDashboard: false,
    validarModelo: false,
    procesarPostVentaSincrono: true,
    ...overrides
  };
}

function ventaLinea(producto, cantidad, unidad, precioVendidoUnitario, descuentoLinea = 0, comentarioLinea = '') {
  return {
    producto,
    cantidad,
    unidad,
    precioVendidoUnitario,
    descuentoLinea,
    comentarioLinea
  };
}

function pagoLinea(medio, monto, comentarioPago = '') {
  return {
    medio,
    monto,
    comentarioPago
  };
}

function compraPayloadBase(overrides = {}) {
  return {
    fechaCompra: '2026-06-20',
    proveedor: 'Proveedor Test',
    medioPago: 'Efectivo',
    comentarioCompra: 'Escenario automatizado',
    lineas: [],
    procesarPostCompraSincrono: true,
    ...overrides
  };
}

function compraLinea(tipoItem, item, cantidad, unidad, costoTotalLinea, impactaCosto, comentarioLinea = '') {
  return {
    tipoItem,
    item,
    cantidad,
    unidad,
    costoTotalLinea,
    impactaCosto,
    comentarioLinea
  };
}

function snapshotLigero(ctx, overrides = {}) {
  return ctx.snapshot({
    sheetNames: [],
    includeDashboard: false,
    includeCompras: false,
    includeConfig: false,
    ...overrides
  });
}

function batchStep(functionName, ...parameters) {
  return {
    functionName,
    parameters
  };
}

// Apps Script API can reorder object keys on each response. Compare values
// recursively, preserving row order, types, missing fields and array contents.
export function assertSameSnapshotRows(ctx, actual, expected, message) {
  ctx.assert(isDeepStrictEqual(actual, expected), message);
}

export const SCENARIOS = [
  {
    id: 'producto_y_precio_nuevo',
    title: 'Producto nuevo y cambio de precio desde configuracion',
    tags: ['admin', 'catalogo', 'precios'],
    run: async ctx => {
      await ctx.reset();

      const producto = 'ProdTestAuto';
      const unidad = 'und';
      const results = await ctx.batch([
        batchStep('guardarProductoConfiguracionQTAS', {
          producto,
          unidad,
          nota: 'Creado por test',
          activo: true
        }),
        batchStep('guardarCambioPrecioFrontendQTAS', {
          producto,
          unidad,
          precio: 12345,
          fechaDesde: '2026-06-20',
          nota: 'Precio de prueba'
        }),
        batchStep('getCatalogoQTAS', '2026-06-21')
      ]);
      const catalogo = results[2];
      const encontrado = (catalogo.productos || []).find(item => item.producto === producto);
      ctx.assert(encontrado, 'El producto nuevo debe aparecer en el catalogo de ventas.');
      ctx.equal(ctx.num(encontrado.precio), 12345, 'El precio configurado debe verse en el catalogo.');

      const state = await snapshotLigero(ctx, {
        sheetNames: ['Productos', 'Precios_Referencia']
      });
      const productos = ctx.sheetRows(state, 'Productos');
      const precios = ctx.sheetRows(state, 'Precios_Referencia');
      ctx.assert(productos.some(row => row.Producto_Estandar === producto), 'La hoja Productos debe contener el producto nuevo.');
      ctx.assert(
        precios.some(row => row.Producto_Estandar === producto && ctx.num(row.Precio) === 12345),
        'La hoja de precios debe contener el nuevo precio.'
      );
    }
  },
  {
    id: 'venta_con_deuda',
    title: 'Venta sin pago inicial',
    tags: ['ventas', 'deuda', 'smoke'],
    run: async ctx => {
      await ctx.reset();

      const resp = await ctx.call('registrarVentaQTAS', ventaPayloadBase({
        cliente: { nombre: 'Cliente Deuda Test' },
        lineas: [
          ventaLinea('AcSup', 1, 'g', 20000)
        ]
      }));

      ctx.equal(ctx.num(resp.totalVenta), 20000, 'El total de la venta debe ser 20000.');
      ctx.equal(ctx.num(resp.saldo), 20000, 'El saldo debe quedar pendiente.');

      const state = await snapshotLigero(ctx, {
        sheetNames: ['Ventas', 'Venta_Detalle', 'Pagos', 'Distribucion_Ingresos'],
        includeDashboard: true
      });
      const venta = ctx.findRow(state, 'Ventas', row => ctx.num(row.Venta_ID) === ctx.num(resp.ventaId), 'No se encontro la venta guardada.');
      ctx.equal(ctx.num(venta.Total_Pagado), 0, 'La venta pendiente no debe registrar pago inicial.');
      ctx.equal(String(venta.Estado_Pago), 'Pendiente', 'La venta debe quedar pendiente.');
      ctx.equal(ctx.sheetRows(state, 'Venta_Detalle').length, 1, 'Debe existir una sola linea de detalle.');
      ctx.equal(ctx.sheetRows(state, 'Pagos').length, 0, 'No debe existir fila en Pagos.');
      ctx.equal(ctx.sheetRows(state, 'Distribucion_Ingresos').length, 1, 'Solo debe existir la distribucion de la venta.');
      ctx.equal((state.dashboard.ventasPendientes || []).length, 1, 'La venta debe aparecer como pendiente en dashboard.');
      ctx.equal((state.dashboard.deudores || []).length, 1, 'Debe existir un deudor.');

      const recientes = await ctx.call('getVentasRecientesQTAS');
      ctx.assert(
        recientes.some(row => ctx.num(row.ventaId) === ctx.num(resp.ventaId)),
        'Las ventas recientes deben poder cargarse sin depender del dashboard completo.'
      );
      const pendientes = await ctx.call('getVentasPendientesQTAS');
      const deudores = await ctx.call('getDeudoresQTAS');
      const resumenFinanciero = await ctx.call('getResumenFinancieroVentasQTAS');
      ctx.assert(
        pendientes.some(row => ctx.num(row.ventaId) === ctx.num(resp.ventaId)),
        'Las ventas pendientes deben cargarse de forma independiente.'
      );
      ctx.assert(
        deudores.some(row => row.Nombre === 'Cliente Deuda Test'),
        'Los deudores deben cargarse de forma independiente.'
      );
      ctx.assert(
        (resumenFinanciero.ventasPendientes || []).some(row => ctx.num(row.ventaId) === ctx.num(resp.ventaId)) &&
          (resumenFinanciero.deudores || []).some(row => row.Nombre === 'Cliente Deuda Test'),
        'El resumen financiero debe incluir pendientes y deudores en una sola lectura.'
      );
    }
  },
  {
    id: 'venta_sin_deuda',
    title: 'Venta completamente pagada desde el inicio',
    tags: ['ventas', 'sin-deuda', 'pagos'],
    run: async ctx => {
      await ctx.reset();

      const resp = await ctx.call('registrarVentaQTAS', ventaPayloadBase({
        cliente: { nombre: 'Cliente Pagado Test' },
        lineas: [
          ventaLinea('AcSup', 1, 'g', 20000)
        ],
        pagos: [
          pagoLinea('efectivo', 20000, 'Pago total')
        ]
      }));

      ctx.equal(ctx.num(resp.saldo), 0, 'La venta pagada no debe dejar saldo.');

      const state = await snapshotLigero(ctx, {
        sheetNames: ['Ventas', 'Pagos', 'Distribucion_Ingresos'],
        includeDashboard: true
      });
      const venta = ctx.findRow(state, 'Ventas', row => ctx.num(row.Venta_ID) === ctx.num(resp.ventaId), 'No se encontro la venta pagada.');
      ctx.equal(String(venta.Estado_Pago), 'Pagado', 'La venta debe quedar pagada.');
      ctx.equal(ctx.sheetRows(state, 'Pagos').length, 1, 'Debe existir un pago inicial.');
      ctx.equal(ctx.sheetRows(state, 'Distribucion_Ingresos').length, 2, 'Deben existir filas de distribucion para venta y pago.');
      ctx.equal((state.dashboard.ventasPendientes || []).length, 0, 'No debe quedar pendiente en dashboard.');
    }
  },
  {
    id: 'venta_pagada_con_envio_pendiente',
    title: 'Venta pagada con recogida y seguimiento de cuadre',
    tags: ['ventas', 'envios', 'cuadres', 'sin-deuda', 'smoke'],
    run: async ctx => {
      await ctx.reset();

      const venta = await ctx.call('registrarVentaQTAS', ventaPayloadBase({
        cliente: { nombre: 'Cliente Envio Test' },
        pendienteEnvio: true,
        tipoEntrega: 'Recoge',
        lineas: [
          ventaLinea('AcSup', 1, 'g', 20000)
        ],
        pagos: [
          pagoLinea('efectivo', 20000, 'Pago total')
        ]
      }));

      ctx.equal(String(venta.estadoEnvio), 'Pendiente', 'La venta debe quedar marcada como pendiente de envio.');
      ctx.equal(String(venta.tipoEntrega), 'Recoge', 'La venta debe conservar el tipo de entrega Recoge.');

      let state = await snapshotLigero(ctx, {
        sheetNames: ['Pagos'],
        includeDashboard: true
      });
      ctx.equal((state.dashboard.ventasPendientes || []).length, 0, 'La venta pagada no debe quedar como deuda.');
      ctx.equal((state.dashboard.enviosPendientes || []).length, 1, 'La venta debe aparecer en el panel de envios pendientes.');
      const enviosPendientes = await ctx.call('getEnviosPendientesQTAS');
      ctx.assert(
        enviosPendientes.some(row => ctx.num(row.ventaId) === ctx.num(venta.ventaId)),
        'Los envios pendientes deben cargarse de forma independiente.'
      );
      ctx.equal(
        String(enviosPendientes.find(row => ctx.num(row.ventaId) === ctx.num(venta.ventaId)).tipoEntrega),
        'Recoge',
        'El panel debe diferenciar una recogida de un envio.'
      );
      ctx.equal(
        String(ctx.sheetRows(state, 'Pagos')[0].Medio_Pago),
        'Efectivo',
        'El pago nuevo debe guardar Efectivo de forma canonica.'
      );

      const resumenCuadre = await ctx.call('getResumenVentaParaCuadreQTAS', {
        ventaId: venta.ventaId
      });
      ctx.equal(String(resumenCuadre.nombre), 'Cliente Envio Test', 'El resumen de cuadre debe identificar al cliente.');
      ctx.assert(
        String(resumenCuadre.mediosPagoTexto).includes('Efectivo'),
        'El resumen de cuadre debe mostrar el medio de pago.'
      );

      let cuadre = await ctx.call('marcarVentaParaCuadreQTAS', {
        ventaId: venta.ventaId,
        comentarioCuadre: 'Confirmar valor recibido'
      });
      ctx.equal(String(cuadre.estadoCuadre), 'Pendiente', 'La venta debe quedar marcada como cuadre pendiente.');
      let cuadresPendientes = await ctx.call('getCuadresPendientesQTAS');
      ctx.equal(ctx.num(cuadresPendientes.length), 1, 'La venta debe aparecer como cuadre pendiente.');
      ctx.equal(String(cuadresPendientes[0].motivoCuadre), 'Confirmar valor recibido', 'Debe conservarse el motivo del cuadre.');
      ctx.equal(String(cuadresPendientes[0].tipoEntrega || ''), 'Recoge', 'Recoge y cuadre pendiente deben coexistir en la misma venta.');

      cuadre = await ctx.call('resolverVentaCuadreQTAS', {
        ventaId: venta.ventaId
      });
      ctx.equal(String(cuadre.estadoCuadre), 'Resuelto', 'La venta debe marcarse como cuadre resuelto.');
      cuadresPendientes = await ctx.call('getCuadresPendientesQTAS');
      ctx.equal(ctx.num(cuadresPendientes.length), 0, 'Un cuadre resuelto no debe seguir visible.');

      await ctx.call('actualizarEstadoEnvioVentaQTAS', {
        ventaId: venta.ventaId,
        estadoEnvio: 'Enviado',
        devolverDashboard: false,
        validarModelo: false
      });

      state = await snapshotLigero(ctx, {
        sheetNames: ['Ventas_Envio'],
        includeDashboard: true
      });
      const envio = ctx.findRow(state, 'Ventas_Envio', row => ctx.num(row.Venta_ID) === ctx.num(venta.ventaId), 'No se encontro el registro de envio.');
      ctx.equal(String(envio.Estado_Envio), 'Enviado', 'El envio debe quedar marcado como enviado.');
      ctx.equal(String(envio.Tipo_Entrega), 'Recoge', 'Debe conservarse Recoge despues de completar la entrega.');
      ctx.equal(String(envio.Estado_Cuadre), 'Resuelto', 'El cuadre debe conservar su estado resuelto.');
      ctx.equal((state.dashboard.enviosPendientes || []).length, 0, 'La venta ya no debe quedar pendiente de envio.');
    }
  },
  {
    id: 'venta_varios_productos_varios_medios',
    title: 'Venta parcial con varios productos y varios medios de pago',
    tags: ['ventas', 'pagos', 'multi-linea'],
    run: async ctx => {
      await ctx.reset();

      const resp = await ctx.call('registrarVentaQTAS', ventaPayloadBase({
        cliente: { nombre: 'Cliente Multi Test' },
        lineas: [
          ventaLinea('AcSup', 1, 'g', 20000),
          ventaLinea('100mg', 2, 'und', 2000),
          ventaLinea('AcMed', 1, 'g', 14000, 3000)
        ],
        pagos: [
          pagoLinea('Efectivo', 10000, 'Abono 1'),
          pagoLinea('NequiSteve', 5000, 'Abono 2')
        ]
      }));

      ctx.equal(ctx.num(resp.totalVenta), 35000, 'El total esperado de la venta multi-linea debe ser 35000.');
      ctx.equal(ctx.num(resp.totalPagado), 15000, 'El total pagado inicial debe ser 15000.');
      ctx.equal(ctx.num(resp.saldo), 20000, 'El saldo pendiente debe ser 20000.');

      const state = await snapshotLigero(ctx, {
        sheetNames: ['Ventas', 'Venta_Detalle', 'Pagos', 'Distribucion_Ingresos']
      });
      const venta = ctx.findRow(state, 'Ventas', row => ctx.num(row.Venta_ID) === ctx.num(resp.ventaId), 'No se encontro la venta multi-linea.');
      const pagos = ctx.sheetRows(state, 'Pagos');
      ctx.equal(String(venta.Estado_Pago), 'Parcial', 'La venta debe quedar parcial.');
      ctx.equal(ctx.sheetRows(state, 'Venta_Detalle').length, 3, 'La venta debe escribir tres lineas de detalle.');
      ctx.equal(pagos.length, 2, 'Deben existir dos pagos.');
      ctx.equal(ctx.sheetRows(state, 'Distribucion_Ingresos').length, 3, 'Deben existir tres filas de distribucion.');
      ctx.assert(pagos.some(row => row.Medio_Pago === 'Efectivo'), 'Debe persistir el pago en efectivo.');
      ctx.assert(pagos.some(row => row.Medio_Pago === 'NequiSteve'), 'Debe persistir el pago en NequiSteve.');
    }
  },
  {
    id: 'venta_actualiza_analitica_incremental',
    title: 'Venta actualiza Venta_Detalle_Costos_Calc sin reconstruccion manual',
    tags: ['ventas', 'costos', 'analitica-incremental', 'smoke'],
    run: async ctx => {
      await ctx.reset();

      const producto = 'ProdTestAuto';
      const results = await ctx.batch([
        batchStep('guardarProductoConfiguracionQTAS', {
          producto,
          unidad: 'und',
          nota: 'Creado por test',
          activo: true
        }),
        batchStep('registrarCompraQTAS', compraPayloadBase({
          proveedor: 'Proveedor Costo Test',
          lineas: [
            compraLinea('Producto', producto, 10, 'und', 100000, true, 'Costo incremental base')
          ]
        })),
        batchStep('registrarVentaQTAS', ventaPayloadBase({
          cliente: { nombre: 'Cliente Test' },
          lineas: [
            ventaLinea(producto, 1, 'und', 15000)
          ]
        }))
      ]);
      const venta = results[2];

      ctx.assert(venta.analiticaCostos && venta.analiticaCostos.ok === true, 'La venta debe devolver estado ok de analitica incremental.');
      ctx.equal(ctx.num(venta.analiticaCostos.rows), 1, 'La analitica incremental debe procesar una sola linea.');
      ctx.equal(ctx.num(venta.analiticaCostos.inserted), 1, 'La analitica incremental debe insertar una fila nueva.');

      const state = await snapshotLigero(ctx, {
        sheetNames: ['Venta_Detalle_Costos_Calc']
      });
      const costo = ctx.findRow(
        state,
        'Venta_Detalle_Costos_Calc',
        row => ctx.num(row.Venta_ID) === ctx.num(venta.ventaId) && row.Producto_Estandar === producto,
        'No se encontro la fila incremental de costo para la venta.'
      );

      ctx.equal(ctx.num(costo.Costo_Unitario_Usado), 10000, 'La venta debe usar el costo directo vigente del producto.');
      ctx.equal(ctx.num(costo.Costo_Total_Estimado), 10000, 'El costo total estimado debe quedar sincronizado.');
      ctx.equal(String(costo.Metodo_Costo), 'Costo directo', 'La fila incremental debe marcar costo directo.');
      ctx.equal(String(costo.Estado_Costo), 'Directo', 'La fila incremental debe quedar en estado Directo.');
    }
  },
  {
    id: 'venta_postproceso_en_cola',
    title: 'Venta confirma primero y procesa costos e inventario en segundo plano',
    tags: ['ventas', 'costos', 'inventario', 'postventa', 'queue'],
    run: async ctx => {
      await ctx.reset();

      const producto = 'ProdTestAuto';
      await ctx.batch([
        batchStep('guardarProductoConfiguracionQTAS', {
          producto,
          unidad: 'und',
          nota: 'Creado por test',
          activo: true
        }),
        batchStep('registrarCompraQTAS', compraPayloadBase({
          proveedor: 'Proveedor Costo Test',
          lineas: [
            compraLinea('Producto', producto, 10, 'und', 100000, true, 'Base para cola postventa')
          ]
        }))
      ]);

      const venta = await ctx.call('registrarVentaQTAS', ventaPayloadBase({
        cliente: { nombre: 'Cliente Cola Postventa' },
        procesarPostVentaSincrono: false,
        programarPostVenta: false,
        lineas: [
          ventaLinea(producto, 1, 'und', 15000)
        ]
      }));

      ctx.assert(venta.postProceso && venta.postProceso.queued, 'La venta debe dejar el postproceso en cola.');
      ctx.assert(venta.analiticaCostos && venta.analiticaCostos.queued, 'La respuesta debe indicar analitica en cola.');

      const worker = await ctx.call('procesarColaPostVentaQTAS');
      ctx.assert(worker.ok, 'El worker postventa debe completar sin errores.');
      ctx.equal(ctx.num(worker.processed), 1, 'El worker debe procesar una venta pendiente.');

      const state = await snapshotLigero(ctx, {
        sheetNames: ['Venta_Detalle_Costos_Calc', 'Inventario_Snapshot']
      });
      const costo = ctx.findRow(
        state,
        'Venta_Detalle_Costos_Calc',
        row => ctx.num(row.Venta_ID) === ctx.num(venta.ventaId) && row.Producto_Estandar === producto,
        'La cola debe crear el costo analitico de la venta.'
      );
      const stock = ctx.findRow(
        state,
        'Inventario_Snapshot',
        row => row.Tipo_Item === 'Producto' && row.Item === producto && row.Unidad === 'und',
        'La cola debe actualizar el snapshot de inventario.'
      );

      ctx.equal(ctx.num(costo.Costo_Unitario_Usado), 10000, 'La cola debe usar el costo directo vigente.');
      ctx.equal(ctx.num(stock.Stock_Actual), 9, 'La venta en cola debe descontar una unidad del stock.');
    }
  },
  {
    id: 'registros_consecutivos_en_cola',
    title: 'Compras y ventas consecutivas confirman registros antes de procesar lotes',
    tags: ['compras', 'ventas', 'queue'],
    run: async ctx => {
      await ctx.reset();
      const producto = 'ProdColaQA';
      await ctx.call('guardarProductoConfiguracionQTAS', { producto, unidad: 'und', activo: true });
      const compras = [];
      for (let i = 0; i < 2; i++) {
        const resp = await ctx.call('registrarCompraQTAS', compraPayloadBase({
          proveedor: 'Proveedor Cola ' + i,
          procesarPostCompraSincrono: false, programarPostCompra: false,
          lineas: [compraLinea('Producto', producto, 5, 'und', 50000, true)]
        }));
        ctx.assert(resp.ok && resp.postProceso.queued, 'Compra confirmada con postproceso pendiente.');
        compras.push(resp);
      }
      const ventas = [];
      for (let i = 0; i < 2; i++) {
        const resp = await ctx.call('registrarVentaQTAS', ventaPayloadBase({
          cliente: { nombre: 'Cliente Cola ' + i },
          procesarPostVentaSincrono: false, programarPostVenta: false,
          lineas: [ventaLinea(producto, 1, 'und', 15000)],
          pagos: [pagoLinea('Efectivo', 15000)]
        }));
        ctx.assert(resp.ok && resp.postProceso.queued, 'Venta confirmada con postproceso pendiente.');
        ventas.push(resp);
      }
      ctx.assert(compras[0].compraId !== compras[1].compraId, 'IDs de compra distintos.');
      ctx.assert(ventas[0].ventaId !== ventas[1].ventaId, 'IDs de venta distintos.');
      const previo = await snapshotLigero(ctx, { sheetNames: ['Compras','Compra_Detalle','Ventas','Venta_Detalle','Pagos','Distribucion_Ingresos','Inventario_Movimientos'] });
      for (const sheet of ['Compras','Compra_Detalle','Ventas','Venta_Detalle','Pagos']) ctx.equal(ctx.sheetRows(previo,sheet).length,2,'Registros confirmados: '+sheet);
      ctx.equal(ctx.sheetRows(previo,'Distribucion_Ingresos').length,4,'Distribucion confirmada antes del worker.');
      ctx.equal(ctx.sheetRows(previo,'Inventario_Movimientos').length,0,'El registro no debe procesar inventario sincronicamente.');
      const compraWorker = await ctx.call('procesarColaPostCompraQTAS');
      ctx.assert(compraWorker.ok && compraWorker.pending === 0,'Drenar compras en lote.');
      ctx.equal(ctx.num(compraWorker.processed),2,'Dos compras procesadas.');
      const ventaWorker = await ctx.call('procesarColaPostVentaQTAS');
      ctx.assert(ventaWorker.ok && ventaWorker.pending === 0,'Drenar ventas en lote.');
      ctx.equal(ctx.num(ventaWorker.processed),2,'Dos ventas procesadas.');
      const final = await snapshotLigero(ctx, { sheetNames: ['Compras','Compra_Detalle','Ventas','Venta_Detalle','Pagos','Distribucion_Ingresos','Inventario_Snapshot','Venta_Detalle_Costos_Calc'] });
      for (const sheet of ['Compras','Compra_Detalle','Ventas','Venta_Detalle','Pagos','Distribucion_Ingresos']) assertSameSnapshotRows(ctx,ctx.sheetRows(final,sheet),ctx.sheetRows(previo,sheet),'El postproceso no debe modificar '+sheet);
      const stock = ctx.findRow(final,'Inventario_Snapshot',row => row.Tipo_Item === 'Producto' && row.Item === producto && row.Unidad === 'und','Stock del lote.');
      ctx.equal(ctx.num(stock.Stock_Actual),8,'Diez unidades compradas menos dos vendidas.');
      ctx.equal(ctx.sheetRows(final,'Venta_Detalle_Costos_Calc').length,2,'Analitica de ambas ventas.');
    }
  },
  {
    id: 'pago_pendiente_completa_deuda',
    title: 'Pago pendiente que completa una venta parcial',
    tags: ['ventas', 'pagos', 'deuda'],
    run: async ctx => {
      await ctx.reset();

      const venta = await ctx.call('registrarVentaQTAS', ventaPayloadBase({
        cliente: { nombre: 'Cliente Pago Pendiente' },
        lineas: [
          ventaLinea('AcSup', 1, 'g', 20000)
        ],
        pagos: [
          pagoLinea('Efectivo', 5000, 'Abono inicial')
        ]
      }));

      const pago = await ctx.call('registrarPagoPendienteQTAS', {
        ventaId: venta.ventaId,
        fechaPago: '2026-06-21',
        medio: 'Bancolombia',
        monto: 15000,
        comentarioPago: 'Pago final',
        devolverDashboard: false,
        validarModelo: false
      });

      ctx.equal(ctx.num(pago.saldoRestante), 0, 'El pago pendiente debe completar la deuda.');

      const state = await snapshotLigero(ctx, {
        sheetNames: ['Ventas', 'Pagos', 'Distribucion_Ingresos'],
        includeDashboard: true
      });
      const ventaActualizada = ctx.findRow(state, 'Ventas', row => ctx.num(row.Venta_ID) === ctx.num(venta.ventaId), 'No se encontro la venta actualizada.');
      ctx.equal(String(ventaActualizada.Estado_Pago), 'Pagado', 'La venta debe terminar pagada.');
      ctx.equal(ctx.num(ventaActualizada.Saldo), 0, 'El saldo final debe ser cero.');
      ctx.equal(ctx.sheetRows(state, 'Pagos').length, 2, 'Deben existir dos pagos acumulados.');
      ctx.equal(ctx.sheetRows(state, 'Distribucion_Ingresos').length, 3, 'Deben existir tres filas de distribucion tras sincronizar.');
      ctx.equal((state.dashboard.ventasPendientes || []).length, 0, 'La venta ya no debe aparecer como pendiente.');
    }
  },
  {
    id: 'compra_producto_impacta_costo',
    title: 'Compra de producto que actualiza costos',
    tags: ['compras', 'costos'],
    run: async ctx => {
      await ctx.reset();

      const resp = await ctx.call('registrarCompraQTAS', compraPayloadBase({
        proveedor: 'Proveedor Costo Test',
        lineas: [
          compraLinea('Producto', 'AcSup', 10, 'g', 100000, true, 'Costo de prueba')
        ]
      }));

      ctx.equal(ctx.num(resp.totalCompra), 100000, 'El total de la compra debe coincidir.');
      ctx.equal(ctx.num(resp.costosActualizados), 1, 'La compra debe actualizar un costo.');

      const state = await snapshotLigero(ctx, {
        sheetNames: ['Costos_Referencia'],
        includeCompras: true
      });
      const costos = ctx.sheetRows(state, 'Costos_Referencia');
      ctx.equal(costos.length, 1, 'Debe existir una fila de costo historico.');
      ctx.equal(ctx.num(costos[0].Costo_Unitario), 10000, 'El costo unitario debe ser 10000.');
      ctx.equal(String(costos[0].Tipo_Item), 'Producto', 'El costo debe quedar como producto.');
      ctx.assert(
        (state.costosVigentes || []).some(row => row.item === 'AcSup' && ctx.num(row.costoUnitario) === 10000),
        'El costo vigente debe reflejar la compra.'
      );
    }
  },
  {
    id: 'compra_refresca_costo_producto_calc_incremental',
    title: 'Compra refresca Costo_Producto_Calc sin reconstruccion manual',
    tags: ['compras', 'costos', 'analitica-incremental', 'smoke'],
    run: async ctx => {
      await ctx.reset();

      const resp = await ctx.call('registrarCompraQTAS', compraPayloadBase({
        proveedor: 'Proveedor Costo Test',
        lineas: [
          compraLinea('Producto', 'AcSup', 10, 'g', 100000, true, 'Refresh incremental de costo producto')
        ]
      }));

      ctx.assert(
        resp.costoProductoCalculado && resp.costoProductoCalculado.ok === true,
        'La compra debe devolver estado ok del refresh incremental de Costo_Producto_Calc.'
      );
      ctx.assert(
        ctx.num(resp.costoProductoCalculado.rows) > 0,
        'El refresh incremental debe recalcular al menos una fila de costo producto.'
      );
      const state = await snapshotLigero(ctx, {
        sheetNames: ['Costo_Producto_Calc', 'Costos_Referencia']
      });
      const costo = ctx.findRow(
        state,
        'Costo_Producto_Calc',
        row => row.Producto_Estandar === 'AcSup' && row.Unidad_Venta === 'g',
        'No se encontro la fila incremental en Costo_Producto_Calc.'
      );

      ctx.equal(ctx.num(costo.Costo_Unitario_Total), 10000, 'El snapshot incremental de costo producto debe reflejar el costo directo vigente.');
      ctx.equal(String(costo.Metodo_Costo), 'Costo directo', 'El producto debe quedar costeado por costo directo.');
      ctx.equal(String(costo.Estado_Costo), 'Directo', 'El estado del costo producto debe quedar Directo.');
      ctx.equal(
        ctx.sheetRows(state, 'Costos_Referencia').length,
        1,
        'La compra debe persistir una unica referencia de costo vigente.'
      );
    }
  },
  {
    id: 'compra_producto_no_canonico_rechazada',
    title: 'Compra de producto con item no canonico rechazada al impactar costo',
    tags: ['compras', 'costos', 'validacion'],
    run: async ctx => {
      await ctx.reset();

      await ctx.expectError(
        'registrarCompraQTAS',
        [compraPayloadBase({
          proveedor: 'Proveedor Producto Invalido Test',
          lineas: [
            compraLinea('Producto', 'Ac Sup typo', 2, 'g', 18000, true, 'Debe fallar por producto no canonico')
          ]
        })],
        'producto canonico'
      );
    }
  },
  {
    id: 'compra_gasto_no_impacta_costo',
    title: 'Compra de gasto que no afecta costos de referencia',
    tags: ['compras', 'gastos'],
    run: async ctx => {
      await ctx.reset();

      const resp = await ctx.call('registrarCompraQTAS', compraPayloadBase({
        proveedor: 'Proveedor Gasto Test',
        medioPago: 'Daviplata',
        lineas: [
          compraLinea('Gasto', 'Arriendo', 1, 'und', 50000, false, 'No impacta costo')
        ]
      }));

      ctx.equal(ctx.num(resp.costosActualizados), 0, 'Un gasto puro no debe actualizar costos.');
      ctx.assert(resp.costoProductoCalculado && resp.costoProductoCalculado.ok === true &&
        resp.costoProductoCalculado.skipped === true,
        'Un gasto puro debe omitir el recalculo global de Costo_Producto_Calc.');

      const state = await snapshotLigero(ctx, {
        sheetNames: ['Compra_Detalle', 'Costos_Referencia']
      });
      ctx.equal(ctx.sheetRows(state, 'Costos_Referencia').length, 0, 'No deben crearse costos historicos.');
      const detalle = ctx.findRow(state, 'Compra_Detalle', row => row.Item === 'Arriendo', 'No se encontro el detalle del gasto.');
      ctx.assert(
        detalle.Impacta_Costo === false || String(detalle.Impacta_Costo).toLowerCase() === 'false',
        'La linea de gasto no debe impactar costo.'
      );
    }
  },
  {
    id: 'compra_mixta_varias_lineas',
    title: 'Compra mixta con producto, insumo y gasto',
    tags: ['compras', 'gastos', 'multi-linea'],
    run: async ctx => {
      await ctx.reset();

      const resp = await ctx.call('registrarCompraQTAS', compraPayloadBase({
        proveedor: 'Proveedor Mixto Test',
        medioPago: 'NequiMajo',
        lineas: [
          compraLinea('Producto', 'AcSup', 4, 'g', 24000, true, 'Lote pequeno'),
          compraLinea('Insumo', 'Caja', 10, 'und', 5000, true, 'Empaque'),
          compraLinea('Gasto', 'Domicilio', 1, 'und', 7000, false, 'Envio')
        ]
      }));

      ctx.equal(ctx.num(resp.totalCompra), 36000, 'La compra mixta debe sumar 36000.');
      ctx.equal(ctx.num(resp.costosActualizados), 2, 'Solo dos lineas deben actualizar costos.');

      const state = await snapshotLigero(ctx, {
        sheetNames: ['Compra_Detalle', 'Costos_Referencia'],
        includeCompras: true
      });
      ctx.equal(ctx.sheetRows(state, 'Compra_Detalle').length, 3, 'Deben escribirse tres lineas de detalle.');
      ctx.equal(ctx.sheetRows(state, 'Costos_Referencia').length, 2, 'Deben existir dos costos historicos.');
      ctx.assert(
        (state.comprasRecientes || []).some(row => ctx.num(row.compraId) === ctx.num(resp.compraId) && row.medioPago === 'NequiMajo'),
        'La compra reciente debe conservar el medio de pago.'
      );
    }
  },
  {
    id: 'compra_origen_fondos_por_fecha',
    title: 'Compra asigna aportantes segun origen de fondos y fecha',
    tags: ['compras', 'fondos', 'smoke'],
    run: async ctx => {
      await ctx.reset();

      const legadoCaja = await ctx.call('testAgruparReglasOrigenesFondosLegacyQTAS');
      ctx.assert(legadoCaja.ok, 'La agrupacion de reglas historicas de Caja debe ser valida.');
      ctx.equal(legadoCaja.regla.reglaId, 'CAJA-OLD', 'La regla historica debe conservar un ID logico.');
      ctx.equal(ctx.num(legadoCaja.regla.steve), 40, 'Caja historica debe mantener 40% para Steve.');
      ctx.equal(ctx.num(legadoCaja.regla.majo), 40, 'Caja historica debe mantener 40% para Majo.');
      ctx.equal(ctx.num(legadoCaja.regla.mush), 20, 'Caja historica debe mantener 20% para Mush.');

      const results = await ctx.batch([
        batchStep('guardarReglaOrigenFondosFrontendQTAS', {
          origenFondos: 'MS',
          fechaDesde: '2026-06-01',
          steve: 50,
          majo: 50,
          mush: 0,
          nota: 'Base SM'
        }),
        batchStep('guardarReglaOrigenFondosFrontendQTAS', {
          origenFondos: 'sm',
          fechaDesde: '2026-07-01',
          steve: 40,
          majo: 60,
          mush: 0,
          nota: 'Ajuste SM'
        }),
        batchStep('registrarCompraQTAS', compraPayloadBase({
          fechaCompra: '2026-07-02',
          proveedor: 'Proveedor Fondo Test',
          origenFondos: 'sm',
          lineas: [
            compraLinea('Insumo', 'Caja', 2, 'und', 10000, true, 'Compra con reparto')
          ]
        })),
        batchStep('guardarReglaOrigenFondosFrontendQTAS', {
          origenFondos: 'Caja',
          fechaDesde: '2026-06-01',
          steve: 40,
          majo: 40,
          mush: 20,
          nota: 'Caja distribuida entre titulares'
        }),
        batchStep('registrarCompraQTAS', compraPayloadBase({
          fechaCompra: '2026-07-02',
          proveedor: 'Proveedor Caja Test',
          origenFondos: 'Caja',
          lineas: [
            compraLinea('Insumo', 'EmpaqueCajaTest', 1, 'und', 30000, true, 'Compra con Caja')
          ]
        }))
      ]);
      const resp = results[2];
      const compraCaja = results[4];

      ctx.equal(String(resp.origenFondos), 'SM', 'La compra debe conservar el origen de fondos usado.');
      ctx.equal(ctx.num(resp.origenesFondosAsignados), 2, 'La compra debe generar dos asignaciones de fondos.');

      const state = await snapshotLigero(ctx, {
        sheetNames: ['Origenes_Fondos_Reglas', 'Compra_Origenes_Fondos'],
        includeCompras: true
      });
      const reglas = ctx.sheetRows(state, 'Origenes_Fondos_Reglas');
      const asignaciones = ctx.sheetRows(state, 'Compra_Origenes_Fondos')
        .filter(row => ctx.num(row.Compra_ID) === ctx.num(resp.compraId));

      ctx.equal(
        reglas.filter(row => row.Origen_Fondos === 'SM').length,
        4,
        'Deben existir cuatro filas historicas para las dos versiones de la regla SM.'
      );
      ctx.equal(asignaciones.length, 2, 'La compra debe repartir una linea entre dos aportantes.');

      const filaSteve = asignaciones.find(row => row.Aportante === 'Steve');
      const filaMajo = asignaciones.find(row => row.Aportante === 'Majo');

      ctx.assert(filaSteve, 'Debe existir la asignacion para Steve.');
      ctx.assert(filaMajo, 'Debe existir la asignacion para Majo.');
      ctx.equal(ctx.num(filaSteve.Porcentaje), 40, 'Steve debe tomar 40% en la fecha nueva.');
      ctx.equal(ctx.num(filaMajo.Porcentaje), 60, 'Majo debe tomar 60% en la fecha nueva.');
      ctx.equal(ctx.num(filaSteve.Monto_Asignado), 4000, 'A Steve deben asignarse 4000.');
      ctx.equal(ctx.num(filaMajo.Monto_Asignado), 6000, 'A Majo deben asignarse 6000.');
      ctx.assert(
        asignaciones.every(row => row.Origen_Fondos === 'SM'),
        'Las asignaciones nuevas deben guardar SM de forma canonica.'
      );
      ctx.assert(
        (state.comprasRecientes || []).some(row => ctx.num(row.compraId) === ctx.num(resp.compraId) && row.origenFondos === 'SM'),
        'Las compras recientes deben exponer el origen de fondos.'
      );

      const asignacionesCaja = ctx.sheetRows(state, 'Compra_Origenes_Fondos')
        .filter(row => ctx.num(row.Compra_ID) === ctx.num(compraCaja.compraId));
      const esperadoCaja = {
        Steve: { porcentaje: 40, monto: 12000 },
        Majo: { porcentaje: 40, monto: 12000 },
        Mush: { porcentaje: 20, monto: 6000 }
      };

      ctx.equal(ctx.num(compraCaja.origenesFondosAsignados), 3, 'Caja debe generar tres asignaciones.');
      ctx.equal(asignacionesCaja.length, 3, 'Caja debe repartir una linea entre tres titulares.');
      ctx.assert(
        asignacionesCaja.every(row => row.Origen_Fondos === 'Caja' && row.Aportante !== 'Caja'),
        'Caja debe quedar solo como origen y nunca como aportante.'
      );
      Object.entries(esperadoCaja).forEach(([aportante, esperado]) => {
        const fila = asignacionesCaja.find(row => row.Aportante === aportante);
        ctx.assert(fila, `Debe existir la asignacion de Caja para ${aportante}.`);
        ctx.equal(ctx.num(fila.Porcentaje), esperado.porcentaje, `${aportante} debe recibir el porcentaje esperado.`);
        ctx.equal(ctx.num(fila.Monto_Asignado), esperado.monto, `${aportante} debe recibir el monto esperado.`);
      });

      const resumenAntesCuadre = await ctx.call('getResumenCompraParaCuadreFondosQTAS', {
        compraId: compraCaja.compraId
      });
      ctx.equal(ctx.num(resumenAntesCuadre.aportes.Caja), 30000, 'El resumen debe exponer el aporte actual de Caja.');

      const cuadre = await ctx.call('cuadrarFondosCompraQTAS', {
        compraId: compraCaja.compraId,
        aportes: {
          Caja: 10000,
          Steve: 0,
          Majo: 0,
          Mush: 20000
        },
        comentarioCuadre: 'Mush cubre una parte de la compra.'
      });
      ctx.assert(cuadre.ok, 'El cuadre mixto de fondos debe guardarse.');
      ctx.equal(ctx.num(cuadre.totalGeneralAntes), ctx.num(cuadre.totalGeneralDespues), 'El cuadre no debe alterar el total global de fondos.');

      const stateCuadrado = await snapshotLigero(ctx, {
        sheetNames: ['Compra_Origenes_Fondos'],
        includeCompras: false
      });
      const filasCuadradas = ctx.sheetRows(stateCuadrado, 'Compra_Origenes_Fondos')
        .filter(row => ctx.num(row.Compra_ID) === ctx.num(compraCaja.compraId));
      ctx.equal(filasCuadradas.length, 4, 'Caja parcial mas Mush directo debe generar cuatro asignaciones.');
      ctx.equal(
        ctx.num(filasCuadradas.reduce((sum, row) => sum + ctx.num(row.Monto_Asignado), 0)),
        30000,
        'El cuadre debe conservar el total de la compra.'
      );
      const mushDirecto = filasCuadradas.find(row => row.Origen_Fondos === 'Mush' && row.Aportante === 'Mush');
      ctx.assert(mushDirecto, 'Debe existir el aporte directo de Mush.');
      ctx.equal(ctx.num(mushDirecto.Monto_Asignado), 20000, 'Mush debe asumir el monto directo indicado.');
      const cajaCuadrada = filasCuadradas.filter(row => row.Origen_Fondos === 'Caja');
      ctx.equal(cajaCuadrada.length, 3, 'La parte de Caja debe conservar sus tres aportantes.');
      ctx.assert(
        cajaCuadrada.every(row => row.Aportante !== 'Caja'),
        'Caja debe continuar siendo origen y no un cuarto aportante.'
      );
      ctx.equal(
        ctx.num(cajaCuadrada.reduce((sum, row) => sum + ctx.num(row.Monto_Asignado), 0)),
        10000,
        'La parte de Caja debe conservar el monto indicado.'
      );
    }
  },
  {
    id: 'compra_estandariza_item_catalogo',
    title: 'Compra reutiliza items conocidos y los deja sugeridos en catalogo',
    tags: ['compras', 'catalogo'],
    run: async ctx => {
      await ctx.reset();

      const results = await ctx.batch([
        batchStep('registrarCompraQTAS', compraPayloadBase({
          proveedor: 'Proveedor Catalogo Test',
          lineas: [
            compraLinea('Insumo', 'BolsaCatalogo', 10, 'und', 5000, true, 'Alta catalogo')
          ]
        })),
        batchStep('getCatalogoComprasQTAS')
      ]);
      const catalogo = results[1];
      const sugerencia = (catalogo.itemsSugeridos || []).find(row =>
        row.tipoItem === 'Insumo' && row.item === 'BolsaCatalogo'
      );

      ctx.assert(sugerencia, 'El item comprado debe quedar sugerido en el catalogo de compras.');
      ctx.equal(ctx.num(sugerencia.costoUnitario), 500, 'El catalogo debe recordar el ultimo costo unitario conocido.');
      ctx.equal(String(sugerencia.unidad), 'und', 'El catalogo debe conservar la unidad del item.');

      await ctx.call('registrarCompraQTAS', compraPayloadBase({
        proveedor: 'Proveedor Catalogo Test 2',
        lineas: [
          compraLinea('Insumo', 'bolsacatalogo', 6, 'und', 3600, true, 'Reuso catalogo')
        ]
      }));

      const state = await snapshotLigero(ctx, {
        sheetNames: ['Compra_Detalle']
      });
      const detallesCanonicos = ctx.sheetRows(state, 'Compra_Detalle')
        .filter(row => row.Item === 'BolsaCatalogo');

      ctx.equal(detallesCanonicos.length, 2, 'Las compras repetidas deben quedar canonizadas con el mismo nombre de item.');
    }
  },
  {
    id: 'costo_producto_por_componentes',
    title: 'Costo de producto compuesto y margen por venta',
    tags: ['costos', 'receta', 'ventas'],
    run: async ctx => {
      await ctx.reset();

      const producto = 'ProdCostoCompuestoReceta';
      await ctx.batch([
        batchStep('guardarProductoConfiguracionQTAS', {
          producto,
          unidad: 'und',
          nota: 'Creado por test',
          activo: true
        }),
        batchStep('guardarCambioPrecioFrontendQTAS', {
          producto,
          unidad: 'und',
          precio: 2000,
          fechaDesde: '2026-06-20',
          nota: 'Precio producto compuesto'
        }),
        batchStep('registrarCompraQTAS', compraPayloadBase({
          proveedor: 'Proveedor Receta Test',
          lineas: [
            compraLinea('Insumo', 'CajaTest', 10, 'und', 5000, true, 'Caja para test')
          ]
        })),
        batchStep('registrarCompraQTAS', compraPayloadBase({
          proveedor: 'Proveedor Receta Test',
          lineas: [
            compraLinea('Insumo', 'EtiquetaTest', 20, 'und', 2000, true, 'Etiqueta para test')
          ]
        })),
        batchStep('guardarComponenteProductoQTAS', {
          producto,
          unidadVenta: 'und',
          orden: 1,
          tipoComponente: 'Insumo',
          itemComponente: 'CajaTest',
          cantidadComponente: 1,
          unidadComponente: 'und',
          mermaPct: 0,
          nota: 'Componente de prueba',
          activo: true
        }),
        batchStep('guardarComponenteProductoQTAS', {
          producto,
          unidadVenta: 'und',
          orden: 2,
          tipoComponente: 'Insumo',
          itemComponente: 'EtiquetaTest',
          cantidadComponente: 2,
          unidadComponente: 'und',
          mermaPct: 0,
          nota: 'Componente de prueba',
          activo: true
        }),
        batchStep('registrarVentaQTAS', ventaPayloadBase({
          cliente: { nombre: 'Cliente Test' },
          lineas: [
            ventaLinea(producto, 1, 'und', 2000)
          ]
        }))
      ]);

      const state = await snapshotLigero(ctx, {
        sheetNames: ['Costo_Producto_Calc', 'Venta_Detalle_Costos_Calc']
      });
      const costosProducto = ctx.findRow(
        state,
        'Costo_Producto_Calc',
        row => row.Producto_Estandar === producto,
        'No se encontro el costo calculado del producto compuesto.'
      );
      const ventaCosto = ctx.findRow(
        state,
        'Venta_Detalle_Costos_Calc',
        row => row.Producto_Estandar === producto,
        'No se encontro la analitica de costo por detalle de venta.'
      );

      ctx.equal(ctx.num(costosProducto.Costo_Unitario_Total), 700, 'El costo total del producto compuesto debe ser 700.');
      ctx.equal(String(costosProducto.Metodo_Costo), 'Receta', 'El producto debe calcularse por receta.');
      ctx.equal(String(costosProducto.Estado_Costo), 'Completo', 'La receta debe quedar completa.');
      ctx.equal(ctx.num(ventaCosto.Costo_Total_Estimado), 700, 'La venta debe estimar costo total 700.');
      ctx.equal(ctx.num(ventaCosto.Margen_Bruto_Estimado), 1300, 'El margen bruto estimado debe ser 1300.');
    }
  },
  {
    id: 'regla_distribucion_nueva_aplicada',
    title: 'Nueva regla de distribucion aplicada en ventas posteriores',
    tags: ['admin', 'distribucion', 'ventas', 'smoke'],
    run: async ctx => {
      await ctx.reset();

      // Evitar acumular operaciones costosas en una sola ejecucion de Apps Script.
      // Mantener el mismo escenario y las mismas aserciones sobre ambas operaciones.
      const configuracion = await ctx.call('guardarReglaDistribucionFrontendQTAS', {
        fechaDesde: '2026-07-01',
        steve: 50,
        majo: 30,
        mush: 20,
        nota: 'Regla automatizada'
      });
      const venta = await ctx.call('registrarVentaQTAS', ventaPayloadBase({
        fechaVenta: '2026-07-02',
        cliente: { nombre: 'Cliente Regla Test' },
        lineas: [
          ventaLinea('AcSup', 1, 'g', 20000)
        ]
      }));

      ctx.assert(
        (configuracion.reglasDistribucion || []).some(row => row.fechaDesde === '2026-07-01' && ctx.num(row.steve) === 50),
        'La nueva regla debe quedar registrada.'
      );

      const state = await snapshotLigero(ctx, {
        sheetNames: ['Distribucion_Reglas', 'Ventas', 'Distribucion_Ingresos']
      });
      const reglas = ctx.sheetRows(state, 'Distribucion_Reglas');
      const ventaRow = ctx.findRow(state, 'Ventas', row => ctx.num(row.Venta_ID) === ctx.num(venta.ventaId), 'No se encontro la venta bajo nueva regla.');
      const dist = ctx.findRow(state, 'Distribucion_Ingresos', row => String(row.Fuente_Tipo) === 'Venta', 'No se encontro la distribucion de la venta.');

      ctx.equal(reglas.length, 3, 'Deben existir tres reglas historicas tras agregar una nueva.');
      ctx.equal(String(ventaRow.Regla_Distribucion_Venta_ID), 'DIST-0003', 'La venta debe usar la nueva regla.');
      ctx.equal(ctx.num(ventaRow.Steve_Pct_Venta), 50, 'Steve debe quedar con 50%.');
      ctx.equal(ctx.num(ventaRow.Majo_Pct_Venta), 30, 'Majo debe quedar con 30%.');
      ctx.equal(ctx.num(ventaRow.Mush_Pct_Venta), 20, 'Mush debe quedar con 20%.');
      ctx.equal(ctx.num(dist.Steve_Valor), 10000, 'La distribucion debe repartir 10000 a Steve.');
      ctx.equal(ctx.num(dist.Majo_Valor), 6000, 'La distribucion debe repartir 6000 a Majo.');
      ctx.equal(ctx.num(dist.Mush_Valor), 4000, 'La distribucion debe repartir 4000 a Mush.');
    }
  },
  {
    id: 'medio_pago_nuevo_y_rechazo_al_desactivar',
    title: 'Medio de pago nuevo que luego se desactiva y rechaza compras',
    tags: ['admin', 'medios-pago', 'compras'],
    run: async ctx => {
      await ctx.reset();

      const medio = 'TransferTest';
      // Cada operacion merece su propio limite de tiempo y un error identificable.
      // Mantener el escenario integrado: alta -> compra -> desactivacion -> rechazo.
      await ctx.call('guardarMedioPagoQTAS', {
        medioPago: medio,
        nota: 'Creado por test',
        activo: true
      });
      const compra = await ctx.call('registrarCompraQTAS', compraPayloadBase({
        proveedor: 'Proveedor Medio Test',
        medioPago: medio,
        lineas: [
          compraLinea('Producto', 'AcSup', 2, 'g', 18000, true, 'Compra con medio nuevo')
        ]
      }));
      ctx.assert(compra.ok && ctx.num(compra.compraId) > 0,
        'Debe registrarse la compra con el medio habilitado.');
      await ctx.call('cambiarEstadoMedioPagoQTAS', {
        medioPago: medio,
        activo: false
      });

      await ctx.expectError(
        'registrarCompraQTAS',
        [compraPayloadBase({
          proveedor: 'Proveedor Medio Test 2',
          medioPago: medio,
          lineas: [
            compraLinea('Gasto', 'Taxi', 1, 'und', 15000, false, 'Debe fallar')
          ]
        })],
        'no esta disponible'
      );

      const state = await snapshotLigero(ctx, {
        includeConfig: true
      });
      const medioRow = (state.configuracionAvanzada.mediosPago || []).find(row => row.medioPago === medio);
      ctx.assert(medioRow, 'El medio creado debe seguir existiendo en configuracion.');
      ctx.assert(
        medioRow.activo === false || String(medioRow.activo).toLowerCase() === 'false',
        'El medio debe quedar desactivado.'
      );
    }
  },
  {
    id: 'compra_eliminacion_reciente_reconstruye_costos',
    title: 'Eliminar compra reciente limpia cascada y recompone costos',
    tags: ['compras', 'costos', 'correccion'],
    run: async ctx => {
      await ctx.reset();

      const results = await ctx.batch([
        batchStep('registrarCompraQTAS', compraPayloadBase({
          fechaCompra: '2026-06-20',
          proveedor: 'Proveedor Delete Test 1',
          lineas: [
            compraLinea('Insumo', 'CajaDeleteTest', 10, 'und', 5000, true, 'Costo base')
          ]
        })),
        batchStep('registrarCompraQTAS', compraPayloadBase({
          fechaCompra: '2026-06-21',
          proveedor: 'Proveedor Delete Test 2',
          lineas: [
            compraLinea('Insumo', 'CajaDeleteTest', 10, 'und', 7000, true, 'Costo a corregir')
          ]
        }))
      ]);
      const compra2 = results[1];

      const eliminacion = await ctx.call('eliminarCompraRecienteQTAS', {
        compraId: compra2.compraId
      });

      ctx.equal(ctx.num(eliminacion.removed.compras), 1, 'Debe eliminarse una compra.');
      ctx.equal(ctx.num(eliminacion.removed.compraDetalle), 1, 'Debe eliminarse un detalle de compra.');

      let state = await snapshotLigero(ctx, {
        sheetNames: ['Compras', 'Compra_Detalle', 'Costos_Referencia'],
        includeCompras: true
      });
      let costos = ctx.sheetRows(state, 'Costos_Referencia')
        .filter(row => row.Item === 'CajaDeleteTest');

      ctx.equal(ctx.sheetRows(state, 'Compras').length, 1, 'Solo debe quedar una compra.');
      ctx.equal(costos.length, 1, 'El historico de costos debe volver a una sola fila vigente.');
      ctx.equal(ctx.num(costos[0].Costo_Unitario), 500, 'Debe conservarse el costo de la compra restante.');

      const compra3 = await ctx.call('registrarCompraQTAS', compraPayloadBase({
        fechaCompra: '2026-06-22',
        proveedor: 'Proveedor Delete Test 3',
        lineas: [
          compraLinea('Insumo', 'CajaDeleteTest', 4, 'und', 3600, true, 'Reingreso corregido')
        ]
      }));

      ctx.equal(ctx.num(compra3.compraId), ctx.num(compra2.compraId), 'La nueva compra debe reutilizar el ultimo ID disponible.');

      state = await snapshotLigero(ctx, {
        sheetNames: ['Compras', 'Costos_Referencia'],
        includeCompras: true
      });
      costos = ctx.sheetRows(state, 'Costos_Referencia')
        .filter(row => row.Item === 'CajaDeleteTest');

      ctx.assert(
        (state.costosVigentes || []).some(row => row.item === 'CajaDeleteTest' && ctx.num(row.costoUnitario) === 900),
        'El costo vigente debe reflejar la compra corregida.'
      );
      ctx.equal(costos.length, 2, 'El historico debe conservar la fila previa y la corregida.');
    }
  },
  {
    id: 'venta_eliminacion_reciente_reusa_id',
    title: 'Eliminar venta reciente limpia cascada y libera el ultimo ID',
    tags: ['ventas', 'correccion'],
    run: async ctx => {
      await ctx.reset();

      const results = await ctx.batch([
        batchStep('registrarVentaQTAS', ventaPayloadBase({
          cliente: { nombre: 'Cliente Delete Base' },
          pendienteEnvio: true,
          lineas: [
            ventaLinea('AcSup', 1, 'g', 20000)
          ],
          pagos: [
            pagoLinea('Efectivo', 20000, 'Pago base')
          ]
        })),
        batchStep('registrarVentaQTAS', ventaPayloadBase({
          cliente: { nombre: 'Cliente Delete Target' },
          pendienteEnvio: true,
          lineas: [
            ventaLinea('AcSup', 1, 'g', 22000)
          ]
        }))
      ]);
      const venta2 = results[1];

      const eliminacion = await ctx.call('eliminarVentaRecienteQTAS', {
        ventaId: venta2.ventaId
      });

      ctx.equal(ctx.num(eliminacion.removed.ventas), 1, 'Debe eliminarse una venta.');
      ctx.equal(ctx.num(eliminacion.removed.detalle), 1, 'Debe eliminarse el detalle asociado.');
      ctx.equal(ctx.num(eliminacion.removed.distribucionIngresos), 1, 'Debe eliminarse la distribucion de la venta borrada.');
      ctx.equal(ctx.num(eliminacion.removed.ventasEnvio), 1, 'Debe eliminarse el seguimiento de envio.');

      let state = await snapshotLigero(ctx, {
        sheetNames: ['Ventas', 'Venta_Detalle', 'Pagos', 'Distribucion_Ingresos', 'Ventas_Envio', 'Venta_Detalle_Costos_Calc'],
        includeDashboard: true
      });
      ctx.equal(ctx.sheetRows(state, 'Ventas').length, 1, 'Solo debe quedar la venta base.');
      ctx.equal(
        ctx.sheetRows(state, 'Venta_Detalle').filter(row => ctx.num(row.Venta_ID) === ctx.num(venta2.ventaId)).length,
        0,
        'No deben quedar detalles de la venta eliminada.'
      );
      const costosHuerfanos = ctx.sheetRows(state, 'Venta_Detalle_Costos_Calc')
        .filter(row => ctx.num(row.Venta_ID) === ctx.num(venta2.ventaId));
      ctx.equal(
        costosHuerfanos.length,
        0,
        'No debe quedar analitica de costos para la venta eliminada. ' +
        'Filas eliminadas segun ERP: ' + ctx.num(eliminacion.removed.ventaDetalleCostosCalculado) +
        '. IDs residuales: ' + costosHuerfanos.map(row => String(row.Detalle_Costo_ID || row.Detalle_ID)).join(', ')
      );

      const venta3 = await ctx.call('registrarVentaQTAS', ventaPayloadBase({
        cliente: { nombre: 'Cliente Delete Reuse' },
        lineas: [
          ventaLinea('AcSup', 1, 'g', 21000)
        ]
      }));

      ctx.equal(ctx.num(venta3.ventaId), ctx.num(venta2.ventaId), 'La siguiente venta debe reutilizar el ultimo ID disponible.');

      state = await snapshotLigero(ctx, {
        sheetNames: ['Ventas'],
        includeDashboard: true
      });
      ctx.equal(ctx.sheetRows(state, 'Ventas').length, 2, 'Deben quedar dos ventas activas tras reingresar la corregida.');
    }
  },
  {
    id: 'inventario_compra_directa_actualiza_snapshot',
    title: 'Compra directa alimenta inventario y snapshot',
    tags: ['inventario', 'compras', 'smoke'],
    run: async ctx => {
      await ctx.reset();

      const compra = await ctx.call('registrarCompraQTAS', compraPayloadBase({
        proveedor: 'Proveedor Inventario Test',
        lineas: [
          compraLinea('Insumo', 'Alcohol', 100, 'g', 2000, true, 'Stock alcohol'),
          compraLinea('Insumo', 'Bolsa_Zip_Negra', 20, 'und', 6000, true, 'Stock bolsas micros')
        ]
      }));

      ctx.assert(compra.inventario && compra.inventario.ok, 'La compra debe sincronizar inventario.');

      const state = await snapshotLigero(ctx, {
        sheetNames: ['Inventario_Movimientos', 'Inventario_Snapshot']
      });
      const movimientos = ctx.sheetRows(state, 'Inventario_Movimientos');
      const snapshot = ctx.sheetRows(state, 'Inventario_Snapshot');
      const alcohol = snapshot.find(row => row.Item === 'Alcohol' && row.Unidad === 'g');
      const bolsas = snapshot.find(row => row.Item === 'Bolsa_Zip_Negra' && row.Unidad === 'und');

      ctx.equal(movimientos.length, 2, 'La compra debe crear dos movimientos de inventario.');
      ctx.assert(alcohol, 'Alcohol debe existir en snapshot.');
      ctx.assert(bolsas, 'Bolsa_Zip_Negra debe existir en snapshot.');
      ctx.equal(ctx.num(alcohol.Stock_Actual), 100, 'Alcohol debe quedar con stock 100.');
      ctx.equal(ctx.num(bolsas.Stock_Actual), 20, 'Bolsa_Zip_Negra debe quedar con stock 20.');

      const dashboard = await ctx.call('getDashboardInventarioQTAS');
      const alcoholDashboard = (dashboard.stock || []).find(row =>
        row.item === 'Alcohol' && row.unidad === 'g'
      );
      ctx.assert(alcoholDashboard, 'El dashboard debe reflejar el snapshot actualizado.');
      ctx.equal(ctx.num(alcoholDashboard.stockActual), 100, 'El dashboard debe mostrar el stock actualizado.');

      const dashboardCacheado = await ctx.call('getDashboardInventarioQTAS');
      ctx.equal(
        (dashboardCacheado.stock || []).length,
        (dashboard.stock || []).length,
        'La segunda lectura del dashboard debe conservar el inventario disponible.'
      );
    }
  },
  {
    id: 'inventario_carga_historica_no_mueve_stock',
    title: 'Carga historica registra compra sin alterar inventario',
    tags: ['inventario', 'carga-historica', 'smoke'],
    run: async ctx => {
      await ctx.reset();

      const pausa = await ctx.call('pausarInventarioParaCargaHistoricaQTAS');
      ctx.assert(pausa.habilitada === false, 'La pausa de inventario debe quedar activa.');

      const historica = await ctx.call('registrarCompraQTAS', compraPayloadBase({
        fechaCompra: '2026-05-20',
        proveedor: 'Proveedor Historico Test',
        lineas: [
          compraLinea('Insumo', 'Alcohol', 100, 'g', 2000, true, 'Carga historica sin stock')
        ]
      }));
      ctx.assert(
        historica.inventario && historica.inventario.paused === true,
        'La compra historica debe confirmar que inventario fue omitido.'
      );

      let state = await snapshotLigero(ctx, {
        sheetNames: ['Inventario_Movimientos', 'Inventario_Snapshot']
      });
      ctx.equal(
        ctx.sheetRows(state, 'Inventario_Movimientos').length,
        0,
        'La carga historica no debe crear movimientos de inventario.'
      );

      const reanudacion = await ctx.call('reanudarInventarioOperativoQTAS');
      ctx.assert(reanudacion.habilitada === true, 'La sincronizacion de inventario debe reanudarse.');

      const actual = await ctx.call('registrarCompraQTAS', compraPayloadBase({
        proveedor: 'Proveedor Actual Test',
        lineas: [
          compraLinea('Insumo', 'Alcohol', 25, 'g', 600, true, 'Compra operativa con stock')
        ]
      }));
      ctx.equal(ctx.num(actual.inventario.movimientos), 1, 'La compra posterior debe crear un movimiento.');

      state = await snapshotLigero(ctx, {
        sheetNames: ['Inventario_Movimientos', 'Inventario_Snapshot']
      });
      const alcohol = ctx.findRow(
        state,
        'Inventario_Snapshot',
        row => row.Item === 'Alcohol' && row.Unidad === 'g',
        'Alcohol debe existir en el snapshot tras reanudar inventario.'
      );
      ctx.equal(
        ctx.num(alcohol.Stock_Actual),
        25,
        'El snapshot solo debe incluir la compra operativa, no la historica.'
      );
    }
  },
  {
    id: 'inventario_produccion_y_venta_fabricada',
    title: 'Produccion consume materia prima y venta baja terminado',
    tags: ['inventario', 'produccion', 'smoke'],
    run: async ctx => {
      await ctx.reset();
      const prep = await ctx.batch([
        batchStep('guardarComponenteProductoQTAS', {
          producto: '100mg',
          unidadVenta: 'und',
          orden: 10,
          tipoComponente: 'Producto',
          itemComponente: 'AcMed',
          cantidadComponente: 0.1,
          unidadComponente: 'g',
          mermaPct: 0,
          nota: 'Receta test inventario',
          activo: true
        }),
        batchStep('guardarComponenteProductoQTAS', {
          producto: '100mg',
          unidadVenta: 'und',
          orden: 20,
          tipoComponente: 'Insumo',
          itemComponente: 'Capsulas',
          cantidadComponente: 1,
          unidadComponente: 'und',
          mermaPct: 0,
          nota: 'Receta test inventario',
          activo: true
        }),
        batchStep('guardarReglaCostoProductoQTAS', {
          producto: '100mg',
          unidadVenta: 'und',
          cantidadMin: 1,
          cantidadMax: 24,
          orden: 10,
          tipoComponente: 'Insumo',
          itemComponente: 'Bolsa_Zip_Negra',
          cantidadComponente: 1,
          unidadComponente: 'und',
          aplicacion: 'PorLinea',
          mermaPct: 0,
          nota: 'Micros <25: zip negra.',
          activo: true
        }),
        batchStep('guardarReglaCostoProductoQTAS', {
          producto: '100mg',
          unidadVenta: 'und',
          cantidadMin: 1,
          cantidadMax: 24,
          orden: 20,
          tipoComponente: 'Insumo',
          itemComponente: 'Bolsa_Papel_0_5lb',
          cantidadComponente: 1,
          unidadComponente: 'und',
          aplicacion: 'PorLinea',
          mermaPct: 0,
          nota: 'Micros <25: bolsa papel 0.5 lb.',
          activo: true
        }),
        batchStep('guardarReglaCostoProductoQTAS', {
          producto: '100mg',
          unidadVenta: 'und',
          cantidadMin: 1,
          cantidadMax: 24,
          orden: 30,
          tipoComponente: 'Insumo',
          itemComponente: 'Calca_Micros_Logo',
          cantidadComponente: 1,
          unidadComponente: 'und',
          aplicacion: 'PorLinea',
          mermaPct: 0,
          nota: 'Micros <25: calca logo.',
          activo: true
        })
      ]);
      // El límite Apps Script (~6 min) es por invocación. Registrar insumos
      // en lotes comerciales pequeños conserva la cobertura de todos los
      // movimientos sin concentrar cinco actualizaciones costosas en una llamada.
      // Un batch de Apps Script NO sirve aqui: vuelve a acumular el mismo tiempo.
      const gruposCompra = [
        [
          compraLinea('Producto', 'AcMed', 10, 'g', 140000, true, 'Base activa'),
          compraLinea('Insumo', 'Capsulas', 100, 'und', 1500, true, 'Capsulas vacias')
        ],
        [
          compraLinea('Insumo', 'Bolsa_Zip_Negra', 10, 'und', 3000, true, 'Zip negra micros'),
          compraLinea('Insumo', 'Bolsa_Papel_0_5lb', 10, 'und', 3000, true, 'Bolsa papel micros')
        ],
        [
          compraLinea('Insumo', 'Calca_Micros_Logo', 1, 'und', 5000, true, 'Calca logo micros')
        ]
      ];
      for (const [indice, lineas] of gruposCompra.entries()) {
        const compra = await ctx.call('registrarCompraQTAS', compraPayloadBase({
          proveedor: 'Proveedor Produccion Test',
          comentarioCompra: 'Lote de insumos QA ' + (indice + 1),
          lineas
        }));
        ctx.assert(compra.ok && ctx.num(compra.compraId) > 0,
          'Cada lote de insumos debe registrarse correctamente.');
        ctx.assert(compra.inventario && compra.inventario.ok,
          'Cada lote debe sincronizar inventario correctamente.');
      }
      const produccion = await ctx.call('registrarProduccionQTAS', {
        fechaProduccion: '2026-06-20',
        producto: '100mg',
        unidad: 'und',
        cantidad: 10,
        comentarioProduccion: 'Lote automatizado'
      });
      const venta = await ctx.call('registrarVentaQTAS', ventaPayloadBase({
        cliente: { nombre: 'Cliente Inventario Fabricado' },
        lineas: [
          ventaLinea('100mg', 2, 'und', 2000)
        ]
      }));

      ctx.assert(Array.isArray(prep) && prep.length === 5, 'La preparacion de receta y packaging debe ejecutarse completa.');
      ctx.assert(produccion.ok, 'La produccion debe registrarse correctamente.');

      const state = await snapshotLigero(ctx, {
        sheetNames: ['Inventario_Movimientos', 'Inventario_Snapshot', 'Producciones', 'Produccion_Detalle']
      });
      const snapshot = ctx.sheetRows(state, 'Inventario_Snapshot');
      const movimientosVenta = ctx.sheetRows(state, 'Inventario_Movimientos')
        .filter(row => ctx.num(row.Venta_ID) === ctx.num(venta.ventaId));
      const stock100 = snapshot.find(row => row.Item === '100mg' && row.Unidad === 'und');
      const stockAcMed = snapshot.find(row => row.Item === 'AcMed' && row.Unidad === 'g');
      const stockCapsulas = snapshot.find(row => row.Item === 'Cápsulas' && row.Unidad === 'und');
      const stockZipNegra = snapshot.find(row => row.Item === 'Bolsa_Zip_Negra' && row.Unidad === 'und');
      const stockBolsaPapel = snapshot.find(row => row.Item === 'Bolsa_Papel_0_5lb' && row.Unidad === 'und');
      const stockCalcaMicros = snapshot.find(row => row.Item === 'Calca_Micros_Logo' && row.Unidad === 'und');

      ctx.equal(ctx.sheetRows(state, 'Producciones').length, 1, 'Debe existir un encabezado de produccion.');
      ctx.assert(ctx.sheetRows(state, 'Produccion_Detalle').length >= 3, 'La produccion debe materializar entradas y salidas.');
      ctx.equal(ctx.num(stock100.Stock_Actual), 8, 'El terminado 100mg debe quedar en 8.');
      ctx.equal(ctx.num(stockAcMed.Stock_Actual), 9, 'AcMed debe bajar por la produccion del lote.');
      ctx.equal(ctx.num(stockCapsulas.Stock_Actual), 90, 'Capsulas debe bajar por la produccion.');
      ctx.equal(ctx.num(stockZipNegra.Stock_Actual), 9, 'La venta debe consumir una zip negra por el pedido.');
      ctx.equal(ctx.num(stockBolsaPapel.Stock_Actual), 9, 'La venta debe consumir una bolsa papel 0.5 lb por el pedido.');
      ctx.equal(ctx.num(stockCalcaMicros.Stock_Actual), 0, 'La unica calca disponible debe consumirse por el pedido.');
      ctx.assert(
        movimientosVenta.some(row => row.Item === 'Bolsa_Zip_Negra' && row.Operacion === 'Salida'),
        'La venta debe consumir Bolsa_Zip_Negra.'
      );
      ctx.assert(
        movimientosVenta.some(row => row.Item === 'Bolsa_Papel_0_5lb' && row.Operacion === 'Salida'),
        'La venta debe consumir Bolsa_Papel_0_5lb.'
      );
      ctx.assert(
        movimientosVenta.some(row => row.Item === 'Calca_Micros_Logo' && row.Operacion === 'Salida'),
        'La venta debe consumir Calca_Micros_Logo.'
      );
      ctx.assert(
        !movimientosVenta.some(row => row.Item === 'Bolsa_Barata' || row.Item === 'Calcas'),
        'La venta ya no debe consumir empaques o calcas genericas legacy.'
      );
      ctx.assert(
        !movimientosVenta.some(row => row.Item === 'Frasco_Capsulas' || row.Item === 'Calca_Micros_Instrucciones'),
        'Las ventas menores a 25 unidades no deben consumir frasco ni calca de instrucciones.'
      );

      const ventaBajoPedido = await ctx.call('registrarVentaQTAS', ventaPayloadBase({
        cliente: { nombre: 'Cliente Micro Bajo Pedido Test' },
        programarPostVenta: false,
        lineas: [
          ventaLinea('100mg', 9, 'und', 2000)
        ]
      }));
      ctx.assert(ventaBajoPedido.ok && ctx.num(ventaBajoPedido.ventaId) > 0,
        'La venta bajo pedido debe quedar identificada.');
      if (!ventaBajoPedido.inventario || ventaBajoPedido.inventario.ok !== true) {
        ctx.assert(ventaBajoPedido.postProceso && ventaBajoPedido.postProceso.queued === true,
          'Una venta con inventario pendiente debe quedar encolada, no confirmada como procesada.');
        // Reprocesar la MISMA venta desde la cola, sin repetir el registro comercial.
        // El proceso debe recuperar la produccion parcial sin duplicar IDs.
        const cola = await ctx.call('procesarColaPostVentaQTAS');
        ctx.assert(cola.ok && Array.isArray(cola.results) &&
          cola.results.some(item => item.completed === true &&
            item.ventas.includes(ctx.num(ventaBajoPedido.ventaId))),
          'La recuperacion del postproceso debe finalizar para la venta original.');
      }
      const estadoBajoPedido = await snapshotLigero(ctx, {
        sheetNames: ['Inventario_Snapshot', 'Producciones', 'Produccion_Detalle']
      });
      const snapshotBajoPedido = ctx.sheetRows(estadoBajoPedido, 'Inventario_Snapshot');
      const produccionesBajoPedido = ctx.sheetRows(estadoBajoPedido, 'Producciones');
      const stock100BajoPedido = snapshotBajoPedido.find(row => row.Item === '100mg' && row.Unidad === 'und');
      const stockAcMedBajoPedido = snapshotBajoPedido.find(row => row.Item === 'AcMed' && row.Unidad === 'g');
      const stockCapsulasBajoPedido = snapshotBajoPedido.find(row => row.Item === 'Cápsulas' && row.Unidad === 'und');
      const stockCalcaBajoPedido = snapshotBajoPedido.find(row => row.Item === 'Calca_Micros_Logo' && row.Unidad === 'und');

      ctx.equal(produccionesBajoPedido.length, 2, 'La venta bajo pedido debe crear una produccion adicional.');
      ctx.assert(
        produccionesBajoPedido.some(row => String(row.Comentario_Produccion || '').includes('Produccion automatica por venta')),
        'La produccion bajo pedido debe quedar trazable en Producciones.'
      );
      ctx.equal(ctx.num(stock100BajoPedido.Stock_Actual), 0, 'La micro bajo pedido no debe dejar terminado negativo.');
      ctx.equal(ctx.num(stockAcMedBajoPedido.Stock_Actual), 8.9, 'La produccion bajo pedido debe descontar AcMed.');
      ctx.equal(ctx.num(stockCapsulasBajoPedido.Stock_Actual), 89, 'La produccion bajo pedido debe descontar capsulas.');
      ctx.equal(ctx.num(stockCalcaBajoPedido.Stock_Actual), 0, 'Sin calcas disponibles, el pedido debe continuar sin dejar stock negativo.');
    }
  },
  {
    id: 'inventario_extracto_usa_receta_alineada',
    title: 'Produccion de extracto consume insumos especificos de la receta alineada',
    tags: ['inventario', 'produccion', 'extractos', 'smoke'],
    run: async ctx => {
      await ctx.reset();
      const preparacion = await ctx.batch([
        batchStep('guardarComponenteProductoQTAS', {
          producto: 'CordyExt',
          unidadVenta: 'und',
          orden: 10,
          tipoComponente: 'Producto',
          itemComponente: 'Cordy',
          cantidadComponente: 7.5,
          unidadComponente: 'g',
          mermaPct: 0,
          nota: 'Receta operativa de extracto',
          activo: true
        }),
        batchStep('guardarComponenteProductoQTAS', {
          producto: 'CordyExt',
          unidadVenta: 'und',
          orden: 20,
          tipoComponente: 'Insumo',
          itemComponente: 'Goteros',
          cantidadComponente: 1,
          unidadComponente: 'und',
          mermaPct: 0,
          nota: 'Receta operativa de extracto',
          activo: true
        }),
        batchStep('guardarComponenteProductoQTAS', {
          producto: 'CordyExt',
          unidadVenta: 'und',
          orden: 30,
          tipoComponente: 'Insumo',
          itemComponente: 'Alcohol',
          cantidadComponente: 20,
          unidadComponente: 'g',
          mermaPct: 0,
          nota: 'Receta operativa de extracto',
          activo: true
        }),
        batchStep('guardarComponenteProductoQTAS', {
          producto: 'CordyExt',
          unidadVenta: 'und',
          orden: 50,
          tipoComponente: 'Insumo',
          itemComponente: 'Bolsa_Papel_1lb',
          cantidadComponente: 1,
          unidadComponente: 'und',
          mermaPct: 0,
          nota: 'Receta operativa de extracto',
          activo: true
        }),
        batchStep('guardarComponenteProductoQTAS', {
          producto: 'CordyExt',
          unidadVenta: 'und',
          orden: 60,
          tipoComponente: 'Insumo',
          itemComponente: 'Calca_Cordy_Ext',
          cantidadComponente: 1,
          unidadComponente: 'und',
          mermaPct: 0,
          nota: 'Receta operativa de extracto',
          activo: true
        })
      ]);
      await ctx.call('registrarCompraQTAS', compraPayloadBase({
        proveedor: 'Proveedor Extracto Test',
        lineas: [
          compraLinea('Producto', 'Cordy', 100, 'g', 31000, true, 'Hongo base extracto'),
          compraLinea('Insumo', 'Alcohol', 200, 'g', 2526, true, 'Alcohol extracto'),
          compraLinea('Insumo', 'Goteros', 10, 'und', 10000, true, 'Goteros extracto'),
          compraLinea('Insumo', 'Bolsa_Papel_1lb', 10, 'und', 5000, true, 'Bolsa papel extracto'),
          compraLinea('Insumo', 'Calca_Cordy_Ext', 2, 'und', 5000, true, 'Calca extracto')
        ]
      }));
      const produccion = await ctx.call('registrarProduccionQTAS', {
        fechaProduccion: '2026-06-20',
        producto: 'CordyExt',
        unidad: 'und',
        cantidad: 2,
        comentarioProduccion: 'Lote extracto receta alineada'
      });
      ctx.assert(Array.isArray(preparacion) && preparacion.length === 5, 'La receta operativa del extracto debe prepararse completa.');
      ctx.assert(produccion.ok, 'La produccion del extracto debe registrarse correctamente.');

      const state = await snapshotLigero(ctx, {
        sheetNames: ['Inventario_Movimientos', 'Inventario_Snapshot', 'Producciones', 'Produccion_Detalle']
      });
      const snapshot = ctx.sheetRows(state, 'Inventario_Snapshot');
      const movimientos = ctx.sheetRows(state, 'Inventario_Movimientos')
        .filter(row => String(row.Produccion_ID || '') === String(produccion.produccionId || ''));
      const detalle = ctx.sheetRows(state, 'Produccion_Detalle')
        .filter(row => String(row.Produccion_ID || '') === String(produccion.produccionId || ''));

      const stockCordyExt = snapshot.find(row => row.Item === 'CordyExt' && row.Unidad === 'und');
      const stockCordy = snapshot.find(row => row.Item === 'Cordy' && row.Unidad === 'g');
      const stockAlcohol = snapshot.find(row => row.Item === 'Alcohol' && row.Unidad === 'g');
      const stockGoteros = snapshot.find(row => row.Item === 'Goteros' && row.Unidad === 'und');
      const stockBolsaPapel = snapshot.find(row => row.Item === 'Bolsa_Papel_1lb' && row.Unidad === 'und');
      const stockCalcaCordyExt = snapshot.find(row => row.Item === 'Calca_Cordy_Ext' && row.Unidad === 'und');

      ctx.equal(detalle.length, 6, 'La produccion debe materializar 1 entrada y 5 salidas inventariables.');
      ctx.assert(stockCordyExt, 'CordyExt debe existir en snapshot.');
      ctx.assert(stockCordy, 'Cordy debe existir en snapshot.');
      ctx.assert(stockAlcohol, 'Alcohol debe existir en snapshot.');
      ctx.assert(stockGoteros, 'Goteros debe existir en snapshot.');
      ctx.assert(stockBolsaPapel, 'Bolsa_Papel_1lb debe existir en snapshot.');
      ctx.assert(stockCalcaCordyExt, 'Calca_Cordy_Ext debe existir en snapshot.');

      ctx.equal(ctx.num(stockCordyExt.Stock_Actual), 2, 'CordyExt fabricado debe quedar en 2.');
      ctx.equal(ctx.num(stockCordy.Stock_Actual), 85, 'Cordy debe bajar 15 g por 2 extractos.');
      ctx.equal(ctx.num(stockAlcohol.Stock_Actual), 160, 'Alcohol debe bajar 40 g por 2 extractos.');
      ctx.equal(ctx.num(stockGoteros.Stock_Actual), 8, 'Goteros debe bajar 2 unidades.');
      ctx.equal(ctx.num(stockBolsaPapel.Stock_Actual), 8, 'Bolsa_Papel_1lb debe bajar 2 unidades.');
      ctx.equal(ctx.num(stockCalcaCordyExt.Stock_Actual), 0, 'Calca_Cordy_Ext debe agotarse con el primer lote.');

      ctx.assert(
        movimientos.some(row => row.Item === 'Cordy' && row.Operacion === 'Salida'),
        'La produccion debe consumir Cordy como base.'
      );
      ctx.assert(
        movimientos.some(row => row.Item === 'Alcohol' && row.Operacion === 'Salida'),
        'La produccion debe consumir Alcohol.'
      );
      ctx.assert(
        movimientos.some(row => row.Item === 'Goteros' && row.Operacion === 'Salida'),
        'La produccion debe consumir Goteros.'
      );
      ctx.assert(
        movimientos.some(row => row.Item === 'Bolsa_Papel_1lb' && row.Operacion === 'Salida'),
        'La produccion debe consumir Bolsa_Papel_1lb.'
      );
      ctx.assert(
        movimientos.some(row => row.Item === 'Calca_Cordy_Ext' && row.Operacion === 'Salida'),
        'La produccion debe consumir Calca_Cordy_Ext.'
      );
      ctx.assert(
        !movimientos.some(row => row.Item === 'Bolsa_Barata' || row.Item === 'Calcas'),
        'La produccion del extracto no debe usar empaques o calcas genericas.'
      );
      ctx.assert(
        !movimientos.some(row => row.Item === 'Agua'),
        'Agua no debe generar movimiento porque quedo NoControlado.'
      );

      await ctx.call('registrarCompraQTAS', compraPayloadBase({
        proveedor: 'Proveedor Master Extracto Test',
        lineas: [
          compraLinea('Insumo', 'CordyExt_Master', 100, 'g', 50000, true, 'Extracto en frasco master')
        ]
      }));
      await ctx.call('registrarVentaQTAS', ventaPayloadBase({
        cliente: { nombre: 'Cliente Extracto Bajo Pedido Test' },
        lineas: [
          ventaLinea('CordyExt', 3, 'und', 50000)
        ]
      }));
      const estadoMaster = await snapshotLigero(ctx, {
        sheetNames: ['Inventario_Movimientos', 'Inventario_Snapshot', 'Producciones', 'Produccion_Detalle']
      });
      const snapshotMaster = ctx.sheetRows(estadoMaster, 'Inventario_Snapshot');
      const produccionesMaster = ctx.sheetRows(estadoMaster, 'Producciones');
      const movimientoMaster = ctx.sheetRows(estadoMaster, 'Inventario_Movimientos')
        .find(row => row.Item === 'CordyExt_Master' && row.Operacion === 'Salida');
      const stockCordyExtMaster = snapshotMaster.find(row => row.Item === 'CordyExt' && row.Unidad === 'und');
      const stockMaster = snapshotMaster.find(row => row.Item === 'CordyExt_Master' && row.Unidad === 'g');
      const stockGoterosMaster = snapshotMaster.find(row => row.Item === 'Goteros' && row.Unidad === 'und');
      const stockBolsaMaster = snapshotMaster.find(row => row.Item === 'Bolsa_Papel_1lb' && row.Unidad === 'und');
      const stockCalcaMaster = snapshotMaster.find(row => row.Item === 'Calca_Cordy_Ext' && row.Unidad === 'und');

      ctx.equal(produccionesMaster.length, 2, 'El faltante de extracto debe crear una produccion adicional.');
      ctx.assert(movimientoMaster, 'La produccion automatica debe consumir extracto master.');
      ctx.equal(ctx.num(movimientoMaster.Cantidad), 50, 'Cada extracto terminado debe consumir 50 g del master.');
      ctx.equal(ctx.num(stockCordyExtMaster.Stock_Actual), 0, 'La venta no debe dejar extracto terminado negativo.');
      ctx.equal(ctx.num(stockMaster.Stock_Actual), 50, 'El master debe bajar 50 g por el extracto servido.');
      ctx.equal(ctx.num(stockGoterosMaster.Stock_Actual), 7, 'El extracto servido debe consumir un gotero adicional.');
      ctx.equal(ctx.num(stockBolsaMaster.Stock_Actual), 7, 'El extracto servido debe consumir una bolsa adicional.');
      ctx.equal(ctx.num(stockCalcaMaster.Stock_Actual), 0, 'Sin calcas disponibles, el extracto servido debe continuar sin dejar stock negativo.');
    }
  },
  {
    id: 'edicion_compras_ventas_conserva_ids',
    title: 'Editar compra y venta recientes conserva IDs, saldos, costos e inventario',
    tags: ['edicion', 'compras', 'ventas', 'smoke'],
    run: async ctx => {
      await ctx.reset();
      const compra = await ctx.call('registrarCompraQTAS', compraPayloadBase({
        proveedor: 'Proveedor Edicion Original',
        lineas: [compraLinea('Insumo', 'Caja', 3, 'und', 3000, true, 'Inicial')]
      }));
      const actualCompra = await ctx.call('obtenerCompraParaEdicionQTAS', { compraId: compra.compraId });
      ctx.assert(actualCompra.ok && actualCompra.version, 'Debe abrir la compra reciente para editar.');
      const edicionCompra = await ctx.call('editarCompraQTAS', {
        compraId: compra.compraId, version: actualCompra.version,
        fechaCompra: actualCompra.fechaCompra,
        proveedor: 'Proveedor Edicion Corregido',
        medioPago: actualCompra.medioPago,
        origenFondos: actualCompra.origenFondos,
        comentarioCompra: 'Compra editada por prueba QA',
        lineas: [compraLinea('Insumo', 'Caja', 5, 'und', 5000, true, 'Cantidad corregida')]
      });
      ctx.assert(edicionCompra.ok && ctx.num(edicionCompra.compraId) === ctx.num(compra.compraId),
        'La edicion de compra debe conservar el ID.');
      ctx.assert(!edicionCompra.backupId, 'La edicion estructural no debe generar un backup del libro.');
      const postCompra = await ctx.call('procesarColaPostCompraQTAS');
      ctx.assert(postCompra.ok && (postCompra.results || []).some(row => row.completed),
        'La compra editada debe completar el postproceso.');
      const compraEstado = await snapshotLigero(ctx, {
        sheetNames: ['Compras', 'Compra_Detalle', 'Inventario_Snapshot']
      });
      ctx.equal(ctx.sheetRows(compraEstado, 'Compras').length, 1, 'No debe duplicarse la compra.');
      ctx.equal(ctx.num(ctx.sheetRows(compraEstado, 'Compras')[0].Total_Compra), 5000,
        'El total de la compra editada debe ser 5000.');
      ctx.equal(ctx.num(ctx.sheetRows(compraEstado, 'Compra_Detalle')[0].Cantidad), 5,
        'El detalle de compra debe registrar la cantidad corregida.');

      await ctx.reset();
      const venta = await ctx.call('registrarVentaQTAS', ventaPayloadBase({
        cliente: { nombre: 'Cliente Edicion Original' },
        lineas: [ventaLinea('AcSup', 1, 'g', 10000)]
      }));
      const actualVenta = await ctx.call('obtenerVentaParaEdicionQTAS', { ventaId: venta.ventaId });
      ctx.assert(actualVenta.ok && actualVenta.version, 'Debe abrir la venta reciente para editar.');
      const edicionVenta = await ctx.call('editarVentaQTAS', {
        ventaId: venta.ventaId, version: actualVenta.version,
        fechaVenta: actualVenta.fechaVenta,
        cliente: actualVenta.cliente,
        comentarioVenta: 'Venta editada por prueba QA',
        lineas: [ventaLinea('AcSup', 2, 'g', 12000)],
        pagos: []
      });
      ctx.assert(edicionVenta.ok && ctx.num(edicionVenta.ventaId) === ctx.num(venta.ventaId),
        'La edicion de venta debe conservar el ID.');
      ctx.assert(!edicionVenta.backupId, 'La edicion estructural no debe generar un backup del libro.');
      const postVenta = await ctx.call('procesarColaPostVentaQTAS');
      ctx.assert(postVenta.ok && (postVenta.results || []).some(row => row.completed),
        'La venta editada debe completar el postproceso.');
      const ventaEstado = await snapshotLigero(ctx, {
        sheetNames: ['Ventas', 'Venta_Detalle', 'Inventario_Movimientos']
      });
      ctx.equal(ctx.sheetRows(ventaEstado, 'Ventas').length, 1, 'No debe duplicarse la venta.');
      ctx.equal(ctx.num(ctx.sheetRows(ventaEstado, 'Ventas')[0].Total_Venta), 24000,
        'El total de la venta editada debe ser 24000.');
      ctx.equal(ctx.num(ctx.sheetRows(ventaEstado, 'Venta_Detalle')[0].Cantidad), 2,
        'El detalle de venta debe quedar con 2 unidades.');
      const salidas = ctx.sheetRows(ventaEstado, 'Inventario_Movimientos')
        .filter(row => row.Fuente_Tipo === 'Venta' && ctx.num(row.Venta_ID) === ctx.num(venta.ventaId));
      ctx.equal(salidas.length, 1, 'La venta editada debe registrar una sola salida de inventario.');
      ctx.equal(ctx.num(salidas[0].Cantidad), 2, 'La salida de inventario debe corresponder a la nueva cantidad.');
    }
  },
  {
    id: 'edicion_selectiva_sin_recalculo',
    title: 'Cambiar medio de pago conserva inventario, costos y asignaciones',
    tags: ['edicion', 'ventas', 'compras', 'smoke'],
    run: async ctx => {
      await ctx.reset();
      const catalogo = await ctx.call('getCatalogoQTAS', '2026-06-20');
      const medios = catalogo.mediosPago || [];
      const inicial = medios.find(m => m === 'Efectivo');
      const nuevo = medios.find(m => m !== inicial);
      ctx.assert(inicial && nuevo, 'QA requiere dos medios de pago activos.');
      const venta = await ctx.call('registrarVentaQTAS', ventaPayloadBase({
        cliente: { nombre: 'Cliente Edicion Selectiva' },
        lineas: [ventaLinea('AcSup', 1, 'g', 10000)],
        pagos: [pagoLinea(inicial, 10000)]
      }));
      const ventaOriginal = await ctx.call('obtenerVentaParaEdicionQTAS', { ventaId: venta.ventaId });
      const hojasVenta = ['Ventas', 'Venta_Detalle', 'Pagos', 'Distribucion_Ingresos',
        'Inventario_Movimientos', 'Inventario_Snapshot', 'Venta_Detalle_Costos_Calc',
        'Producciones', 'Produccion_Detalle'];
      const antes = await snapshotLigero(ctx, { sheetNames: hojasVenta });
      const payload = {
        ...ventaOriginal,
        pagos: ventaOriginal.pagos.map(p => ({ ...p, medio: nuevo }))
      };
      const resultado = await ctx.call('editarVentaQTAS', payload);
      ctx.assert(resultado.ok && resultado.selective && !resultado.backupId &&
        !resultado.postProceso.queued, 'La edicion administrativa no debe copiar ni encolar.');
      ctx.equal(resultado.cambiosCeldas, 2, 'Solo medio de pago y su distribucion deben cambiar.');
      const despues = await snapshotLigero(ctx, { sheetNames: hojasVenta });
      for (const hoja of hojasVenta) {
        const esperado = ctx.sheetRows(antes, hoja).map(row =>
          hoja === 'Pagos' || (hoja === 'Distribucion_Ingresos' && row.Fuente_Tipo === 'Pago')
            ? { ...row, Medio_Pago: nuevo } : row);
        assertSameSnapshotRows(ctx, ctx.sheetRows(despues, hoja), esperado,
          'Cambio inesperado en ' + hoja);
      }
      const recargada = await ctx.call('obtenerVentaParaEdicionQTAS', { ventaId: venta.ventaId });
      const sinCambios = await ctx.call('editarVentaQTAS', recargada);
      ctx.assert(sinCambios.ok && sinCambios.sinCambios && sinCambios.cambiosCeldas === 0,
        'Guardar sin cambios debe ser una operacion vacia.');
      await ctx.expectError('editarVentaQTAS', [payload], 'La venta cambio desde que abriste el editor');
      const trasRechazo = await snapshotLigero(ctx, { sheetNames: hojasVenta });
      for (const hoja of hojasVenta) {
        assertSameSnapshotRows(ctx, ctx.sheetRows(trasRechazo, hoja),
          ctx.sheetRows(despues, hoja), 'El rechazo no debe escribir en ' + hoja);
      }

      await ctx.reset();
      const compra = await ctx.call('registrarCompraQTAS', compraPayloadBase({
        medioPago: inicial,
        lineas: [compraLinea('Insumo', 'Caja', 3, 'und', 3000, true, 'Inicial')]
      }));
      const compraOriginal = await ctx.call('obtenerCompraParaEdicionQTAS', { compraId: compra.compraId });
      const hojasCompra = ['Compras', 'Compra_Detalle', 'Compra_Origenes_Fondos',
        'Costos_Referencia', 'Costo_Producto_Calc', 'Inventario_Movimientos', 'Inventario_Snapshot'];
      const antesCompra = await snapshotLigero(ctx, { sheetNames: hojasCompra });
      const resultadoCompra = await ctx.call('editarCompraQTAS', { ...compraOriginal, medioPago: nuevo });
      ctx.assert(resultadoCompra.ok && resultadoCompra.selective && !resultadoCompra.backupId &&
        !resultadoCompra.postProceso.queued, 'Editar medio de compra no debe copiar ni encolar.');
      ctx.equal(resultadoCompra.cambiosCeldas, 1, 'Solo el medio de compra debe cambiar.');
      const despuesCompra = await snapshotLigero(ctx, { sheetNames: hojasCompra });
      for (const hoja of hojasCompra) {
        const esperado = ctx.sheetRows(antesCompra, hoja).map(row =>
          hoja === 'Compras' ? { ...row, Medio_Pago: nuevo } : row);
        assertSameSnapshotRows(ctx, ctx.sheetRows(despuesCompra, hoja), esperado,
          'Cambio inesperado en ' + hoja);
      }
    }
  },
  {
    id: 'cuadres_desde_formulario_sin_efectos_colaterales',
    title: 'Marcar compras y ventas para cuadrar desde registro y edicion',
    tags: ['compras', 'ventas', 'cuadres', 'edicion'],
    run: async ctx => {
      await ctx.reset();
      const venta = await ctx.call('registrarVentaQTAS', ventaPayloadBase({
        cliente: { nombre: 'Cliente Cuadre Formulario' },
        lineas: [ventaLinea('AcSup', 1, 'g', 10000)],
        pagos: [pagoLinea('Efectivo', 10000)],
        pendienteCuadre: true,
        pendienteEnvio: true,
        tipoEntrega: 'Recoge'
      }));
      ctx.assert(venta.ok && venta.pendienteCuadre, 'La venta debe registrarse pendiente de cuadre.');
      let pendientes = await ctx.call('getCuadresPendientesQTAS');
      ctx.assert(pendientes.some(row => ctx.num(row.ventaId) === ctx.num(venta.ventaId)), 'La venta debe aparecer en cuadres.');
      const hojasVenta = ['Ventas','Venta_Detalle','Pagos','Distribucion_Ingresos','Inventario_Movimientos','Inventario_Snapshot','Venta_Detalle_Costos_Calc'];
      const antesVenta = await snapshotLigero(ctx, { sheetNames: hojasVenta });
      await ctx.call('resolverVentaCuadreQTAS', { ventaId: venta.ventaId });
      const editorVenta = await ctx.call('obtenerVentaParaEdicionQTAS', { ventaId: venta.ventaId });
      ctx.equal(editorVenta.pendienteCuadre, false, 'El editor debe leer el estado resuelto.');
      const editada = await ctx.call('editarVentaQTAS', { ...editorVenta, pendienteCuadre: true });
      ctx.assert(editada.ok && editada.selective && editada.pendienteCuadre && !editada.backupId, 'Marcar cuadre no requiere backup.');
      pendientes = await ctx.call('getCuadresPendientesQTAS');
      ctx.equal(pendientes.length, 1, 'El cuadre no debe duplicarse.');
      ctx.equal(String(pendientes[0].tipoEntrega), 'Recoge', 'Debe conservarse el seguimiento de entrega.');
      const despuesVenta = await snapshotLigero(ctx, { sheetNames: hojasVenta });
      for (const hoja of hojasVenta) {
        assertSameSnapshotRows(ctx, ctx.sheetRows(despuesVenta, hoja), ctx.sheetRows(antesVenta, hoja), 'El cuadre no debe modificar ' + hoja);
      }

      await ctx.reset();
      // El reset elimina las reglas de fondos; el escenario debe sembrar la suya.
      await ctx.call('guardarReglaOrigenFondosFrontendQTAS', {
        origenFondos: 'Caja', fechaDesde: '2026-06-01',
        steve: 40, majo: 40, mush: 20, nota: 'Regla de Caja para cuadre QA'
      });
      const compra = await ctx.call('registrarCompraQTAS', compraPayloadBase({
        proveedor: 'Proveedor Cuadre Formulario',
        origenFondos: 'Caja',
        lineas: [compraLinea('Insumo', 'Caja', 3, 'und', 3000, true)],
        pendienteCuadre: true
      }));
      ctx.assert(compra.ok && compra.pendienteCuadre, 'La compra debe quedar pendiente de cuadre.');
      const vecina = await ctx.call('registrarCompraQTAS', compraPayloadBase({
        proveedor: 'Proveedor Vecino',
        origenFondos: 'Caja',
        lineas: [compraLinea('Insumo', 'CajaVecinaQA', 2, 'und', 2000, true)]
      }));
      let comprasPendientes = await ctx.call('getCuadresComprasPendientesQTAS');
      ctx.equal(comprasPendientes.length, 1, 'Solo la compra marcada debe estar pendiente.');
      ctx.equal(ctx.num(comprasPendientes[0].compraId), ctx.num(compra.compraId), 'ID de compra pendiente.');
      const hojasCompra = ['Compras','Compra_Detalle','Costos_Referencia','Costo_Producto_Calc','Inventario_Movimientos','Inventario_Snapshot','Compra_Origenes_Fondos'];
      const antesCompra = await snapshotLigero(ctx, { sheetNames: hojasCompra });
      const cuadre = await ctx.call('cuadrarFondosCompraQTAS', {
        compraId: compra.compraId,
        aportes: { Caja: 1000, Steve: 0, Majo: 0, Mush: 2000 },
        comentarioCuadre: 'Cuadre QA'
      });
      ctx.assert(cuadre.ok, 'Debe guardarse el cuadre.');
      ctx.equal(cuadre.totalGeneralAntes, cuadre.totalGeneralDespues, 'Conservacion del total de fondos.');
      comprasPendientes = await ctx.call('getCuadresComprasPendientesQTAS');
      ctx.equal(comprasPendientes.length, 0, 'La compra cuadrada debe desaparecer de pendientes.');
      const despuesCompra = await snapshotLigero(ctx, { sheetNames: hojasCompra });
      for (const hoja of hojasCompra.filter(name => name !== 'Compra_Origenes_Fondos')) {
        assertSameSnapshotRows(ctx, ctx.sheetRows(despuesCompra, hoja), ctx.sheetRows(antesCompra, hoja), 'El cuadre no debe modificar ' + hoja);
      }
      const ajenas = state => ctx.sheetRows(state, 'Compra_Origenes_Fondos').filter(row => ctx.num(row.Compra_ID) === ctx.num(vecina.compraId));
      assertSameSnapshotRows(ctx, ajenas(despuesCompra), ajenas(antesCompra), 'El cuadre conserva las asignaciones de compras ajenas.');
      const editorCompra = await ctx.call('obtenerCompraParaEdicionQTAS', { compraId: compra.compraId });
      ctx.equal(editorCompra.pendienteCuadre, false, 'El editor debe leer el cuadre resuelto.');
      const marcada = await ctx.call('editarCompraQTAS', { ...editorCompra, pendienteCuadre: true });
      ctx.assert(marcada.ok && marcada.selective && marcada.pendienteCuadre && !marcada.backupId, 'La marca de cuadre debe usar edicion selectiva.');
      comprasPendientes = await ctx.call('getCuadresComprasPendientesQTAS');
      ctx.equal(comprasPendientes.length, 1, 'Debe reabrirse un solo pendiente.');
      const final = await snapshotLigero(ctx, { sheetNames: hojasCompra });
      for (const hoja of hojasCompra) {
        assertSameSnapshotRows(ctx, ctx.sheetRows(final, hoja), ctx.sheetRows(despuesCompra, hoja), 'Marcar cuadre no debe modificar ' + hoja);
      }
      const historial = await ctx.call('getPanelesHistorialQTAS');
      ctx.assert(historial.cuadresComprasPendientes.some(row => ctx.num(row.compraId) === ctx.num(compra.compraId)), 'El historial consolidado debe incluir la compra.');
      // Reusar las mismas compras y su cuadre manual: no se requiere otro reset.
      const editorAjuste = await ctx.call('obtenerCompraParaEdicionQTAS', { compraId: compra.compraId });
      const ajuste = await ctx.call('editarCompraQTAS', {
        ...editorAjuste, pendienteCuadre: false,
        lineas: editorAjuste.lineas.map(row => ({ ...row, costoTotalLinea: 4000 }))
      });
      ctx.assert(ajuste.ok && ajuste.ajustePendiente && ajuste.pendienteCuadre,
        'Una correccion de importe debe reabrir el cuadre aunque el checkbox este desmarcado.');
      ctx.equal(ctx.num(ajuste.diferenciaPendiente), 1000, 'Debe quedar una diferencia de 1000.');
      const [resumenAjuste, pendientesAjuste, fondosAjuste] = await ctx.batch([
        batchStep('getResumenCompraParaCuadreFondosQTAS', { compraId: compra.compraId }),
        batchStep('getCuadresComprasPendientesQTAS'),
        batchStep('testSnapshotQTAS', { sheetNames: ['Compra_Origenes_Fondos','Compras_Cuadre','Compras','Compra_Detalle'],
          includeDashboard: false, includeCompras: false, includeConfig: false })
      ]);
      ctx.equal(ctx.num(resumenAjuste.aportes.Caja), 1000, 'Conservar aporte de Caja.');
      ctx.equal(ctx.num(resumenAjuste.aportes.Mush), 2000, 'Conservar aporte de Mush.');
      ctx.equal(ctx.num(resumenAjuste.diferenciaPendiente), 1000, 'Mostrar diferencia en el resumen.');
      ctx.assert(pendientesAjuste.some(row => ctx.num(row.compraId) === ctx.num(compra.compraId) && row.ajustePendiente),
        'El listado debe distinguir los ajustes.');
      assertSameSnapshotRows(ctx, ctx.sheetRows(fondosAjuste,'Compra_Origenes_Fondos'),
        ctx.sheetRows(final,'Compra_Origenes_Fondos'), 'La correccion no debe redistribuir ningun aporte.');
      const compraCorregida = ctx.findRow(fondosAjuste,'Compras',row => ctx.num(row.Compra_ID) === ctx.num(compra.compraId));
      ctx.equal(ctx.num(compraCorregida.Total_Compra),4000,'Importe corregido.');
      await ctx.expectError('cuadrarFondosCompraQTAS', [{ compraId: compra.compraId,
        aportes: { Caja: 1000, Steve: 0, Majo: 0, Mush: 2000 } }], 'Los aportes deben sumar');
      const regularizada = await ctx.call('cuadrarFondosCompraQTAS', {
        compraId: compra.compraId, aportes: { Caja: 1000, Steve: 1000, Majo: 0, Mush: 2000 },
        comentarioCuadre: 'Ajuste de importe QA'
      });
      ctx.equal(ctx.num(regularizada.diferenciaRegularizada), 1000, 'Regularizar exclusivamente la diferencia autorizada.');
      ctx.equal(ctx.num(regularizada.totalGeneralDespues)-ctx.num(regularizada.totalGeneralAntes),1000,'No alterar fondos ajenos.');
      const [pendientesFinales, fondosFinales] = await ctx.batch([
        batchStep('getCuadresComprasPendientesQTAS'),
        batchStep('testSnapshotQTAS', { sheetNames: ['Compra_Origenes_Fondos','Compras_Cuadre'],
          includeDashboard: false, includeCompras: false, includeConfig: false })
      ]);
      ctx.equal(pendientesFinales.length,0,'El ajuste resuelto desaparece de pendientes.');
      assertSameSnapshotRows(ctx, ajenas(fondosFinales),ajenas(final),'Conservar asignaciones de la compra vecina.');
      const aportesFinales = ctx.sheetRows(fondosFinales,'Compra_Origenes_Fondos')
        .filter(row => ctx.num(row.Compra_ID) === ctx.num(compra.compraId));
      ctx.equal(aportesFinales.reduce((sum,row)=>sum+ctx.num(row.Monto_Asignado),0),4000,'Fondos finales coinciden con importe corregido.');
      // Drenar el trabajo de la compra antes de que el siguiente escenario haga reset.
      if (ajuste.postProceso?.queued) {
        const worker = await ctx.call('procesarColaPostCompraQTAS');
        ctx.assert(worker.ok, 'El worker de compra debe responder correctamente.');
      }
    }
  }
];