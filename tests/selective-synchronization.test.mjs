import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
import test from 'node:test';

const ctx = vm.createContext({ Date, SpreadsheetApp: { flush() {} }, Session: { getScriptTimeZone: () => 'UTC' },
  Utilities: { formatDate: value => value.toISOString().slice(0,10) } });
vm.runInContext(fs.readFileSync(new URL('../QTAS_Utils.gs', import.meta.url), 'utf8'), ctx);
vm.runInContext(fs.readFileSync(new URL('../QTAS_CostosProducto.gs', import.meta.url), 'utf8'), ctx);

function mockSheet(rows, formulas = []) {
  const data = rows.map(row => row.slice());
  const writes = [];
  const deletions = [];
  const reads = [];
  return {
    data, writes, deletions, reads,
    getName: () => 'Test',
    getParent: () => ({ getId: () => 'spreadsheet-qa' }),
    getSheetId: () => 1,
    getLastColumn: () => data[0].length,
    getLastRow: () => data.length,
    getRange(row, col, nr = 1, nc = 1) {
      return {
        getValues() {
          reads.push({ row, col, nr, nc });
          return Array.from({length:nr}, (_,i) => Array.from({length:nc}, (_,j) => data[row+i-1]?.[col+j-1] ?? ''));
        },
        getFormulas() {
          return Array.from({length:nr}, (_,i) => Array.from({length:nc}, (_,j) => formulas[row+i-1]?.[col+j-1] ?? ''));
        },
        setValues(values) {
          assert.equal(values.length,nr);
          writes.push({row,col,nr,nc});
          values.forEach((valuesRow,i) => {
            assert.equal(valuesRow.length,nc);
            while(data.length < row+i) data.push(Array(data[0].length).fill(''));
            valuesRow.forEach((value,j) => { data[row+i-1][col+j-1]=value; });
          });
        }
      };
    },
    deleteRows(start,count) {
      deletions.push({start,count});
      data.splice(start-1,count);
      formulas.splice(start-1,count);
    }
  };
}
function plan(sheet, old, next, key = 'ID') {
  return ctx.planificarSincronizacionPorIdQTAS_(sheet, sheet.data[0], old, next, key);
}
function rows(sheet) {
  ctx.limpiarCachesEjecucionQTAS_();
  return ctx.leerObjetosConMeta_(sheet);
}

test('edicion selectiva: cambia una celda y conserva el resto de la hoja', () => {
  const sheet = mockSheet([['ID','Medio','Total'], [1,'Efectivo',100], [2,'Efectivo',200]]);
  const before = rows(sheet);
  ctx.ejecutarSincronizacionPorIdQTAS_(plan(sheet,[before[0]],[{ID:1,Medio:'Transferencia'}]));
  assert.deepEqual(sheet.data,[['ID','Medio','Total'],[1,'Transferencia',100],[2,'Efectivo',200]]);
  assert.deepEqual(sheet.writes,[{row:2,col:2,nr:1,nc:1}]);
  assert.equal(sheet.deletions.length,0);
});

test('sin cambios no escribe ni elimina', () => {
  const sheet = mockSheet([['ID','Monto'],[1,200]]);
  const before = rows(sheet);
  ctx.ejecutarSincronizacionPorIdQTAS_(plan(sheet,before,before));
  assert.equal(sheet.writes.length,0);
  assert.equal(sheet.deletions.length,0);
});

test('inserta y retira exclusivamente los IDs del subconjunto', () => {
  const sheet = mockSheet([['ID','Monto'],[1,10],[2,20],[3,30],[4,40]]);
  const before = rows(sheet);
  ctx.ejecutarSincronizacionPorIdQTAS_(plan(sheet,[before[0],before[2]],[{ID:3,Monto:35},{ID:5,Monto:50}]));
  assert.deepEqual(sheet.data,[['ID','Monto'],[2,20],[3,35],[4,40],[5,50]]);
  assert.deepEqual(sheet.deletions,[{start:2,count:1}]);
});

test('rechaza IDs duplicados fuera del subconjunto y nuevas formulas', () => {
  const sheet = mockSheet([['ID','Monto'],[1,10],[2,20]]);
  const before = rows(sheet);
  assert.throws(() => plan(sheet,[before[0]],[{ID:2,Monto:10}]),/identificador nuevo ya existe/);
  assert.throws(() => plan(sheet,[before[0]],[{ID:1,Monto:'=1+1'}]),/formulas/);
  assert.equal(sheet.writes.length,0);
});

test('rechaza editar o retirar una fila con formula sin tocar otras celdas', () => {
  const sheet = mockSheet([['ID','Monto'],[1,10],[2,20]],[['',''],['','=5+5'],['','']]);
  const before = rows(sheet);
  assert.throws(() => plan(sheet,[before[0]],[{ID:1,Monto:11}]),/formula/);
  assert.throws(() => plan(sheet,[before[0]],[]),/formula/);
  assert.equal(sheet.writes.length,0);
  assert.equal(sheet.deletions.length,0);
});

test('revalida el plan si una fila cambia antes de ejecutar', () => {
  const sheet = mockSheet([['ID','Monto'],[1,10],[2,20]]);
  const before = rows(sheet);
  const pending = plan(sheet,before,[{ID:1,Monto:11},{ID:2,Monto:21}]);
  sheet.data[2][1] = 99;
  assert.throws(() => ctx.ejecutarSincronizacionPorIdQTAS_(pending),/cambio antes/);
  assert.equal(sheet.writes.length,0);
});

test('clave compuesta: conserva posiciones y distingue tipo de item', () => {
  const sheet = mockSheet([['Tipo','Item','Unidad','Stock'],['Producto','X','g',5],['Insumo','X','g',9]]);
  const before = rows(sheet);
  ctx.ejecutarSincronizacionPorIdQTAS_(plan(sheet,before,[{Tipo:'Insumo',Item:'X',Unidad:'g',Stock:10},{Tipo:'Producto',Item:'X',Unidad:'g',Stock:5}],['Tipo','Item','Unidad']));
  assert.deepEqual(sheet.data,[['Tipo','Item','Unidad','Stock'],['Producto','X','g',5],['Insumo','X','g',10]]);
  assert.deepEqual(sheet.writes,[{row:3,col:4,nr:1,nc:1}]);
});

test('busqueda numerica descarga solo la columna ID y filas coincidentes', () => {
  const sheet = mockSheet([['ID','Nombre','Monto'],[1,'a',10],[2,'b',20],[2,'c',30],[3,'d',40]]);
  ctx.limpiarCachesEjecucionQTAS_();
  const result = ctx.leerObjetosPorIdNumericoQTAS_(sheet,'ID',2);
  assert.deepEqual(Array.from(result,r=>r.Nombre),['b','c']);
  assert.deepEqual(sheet.reads,[{row:1,col:1,nr:1,nc:3},{row:2,col:1,nr:4,nc:1},{row:3,col:1,nr:2,nc:3}]);
});

test('recalculo de costos identicos conserva el timestamp y no escribe', () => {
  const old = new Date('2026-06-20T12:00:00Z');
  const sheet = mockSheet([['ID','Costo','Fecha_Calculo'],['A',100,old],['B',200,old]]);
  ctx.limpiarCachesEjecucionQTAS_();
  const result = ctx.upsertObjetosPorIdQTAS_(sheet,sheet.data[0],[{ID:'A',Costo:100,Fecha_Calculo:new Date()},{ID:'B',Costo:200,Fecha_Calculo:new Date()}],'ID');
  assert.equal(result.updated,0);
  assert.equal(sheet.writes.length,0);
  assert.equal(sheet.data[1][2],old);
});


test('IDs numericos no se duplican cuando se reordena el historial', () => {
  const sheet = mockSheet([['ID','Monto'],[12,10],[3,20],[8,30]]);
  ctx.limpiarCachesEjecucionQTAS_();
  assert.equal(ctx.siguienteIdNumerico_(sheet,'ID'),13);
});

test('IDs con prefijo usan el maximo del prefijo solicitado, no la ultima fila', () => {
  const sheet = mockSheet([['ID','Monto'],['INV-000019',10],['OTHER-999999',20],['INV-000003',30]]);
  ctx.limpiarCachesEjecucionQTAS_();
  assert.equal(ctx.siguienteIdConPrefijo_(sheet,'ID','INV-',6),'INV-000020');
});

test('generacion de IDs rechaza encabezados ausentes', () => {
  const sheet = mockSheet([['Monto'],[100]]);
  ctx.limpiarCachesEjecucionQTAS_();
  assert.throws(()=>ctx.siguienteIdNumerico_(sheet,'ID'),/Falta columna/);
  assert.throws(()=>ctx.siguienteIdConPrefijo_(sheet,'ID','INV-',6),/Falta columna/);
});

test('fallo al actualizar saldo revierte el pago insertado', () => {
  const pagos = mockSheet([['ID','Monto'],['P-1',20]]);
  const ventas = mockSheet([['ID','Saldo'],[1,80],[2,50]]);
  const pago = plan(pagos, [], [{ID:'P-2',Monto:30}]);
  const saldo = plan(ventas, [rows(ventas)[0]], [{ID:1,Saldo:50}]);
  const range = ventas.getRange;
  ventas.getRange = (...args) => {
    const r = range(...args);
    if (args[0] === 2 && args[1] === 2) r.setValues = () => { throw Error('fallo simulado'); };
    return r;
  };
  assert.throws(()=>ctx.ejecutarPlanesReversiblesQTAS_([pago,saldo]),/fallo simulado/);
  assert.deepEqual(pagos.data,[['ID','Monto'],['P-1',20],['','']]);
  assert.deepEqual(ventas.data,[['ID','Saldo'],[1,80],[2,50]]);
  assert.equal(pagos.deletions.length,0);
});

test('fallo ambiguo despues de escribir restaura saldo y pago', () => {
  const pagos = mockSheet([['ID','Monto'],['P-1',20]]);
  const ventas = mockSheet([['ID','Saldo'],[1,80],[2,50]]);
  const pago = plan(pagos, [], [{ID:'P-2',Monto:30}]);
  const saldo = plan(ventas, [rows(ventas)[0]], [{ID:1,Saldo:50}]);
  const range = ventas.getRange;
  let fail = true;
  ventas.getRange = (...args) => {
    const r = range(...args);
    if (args[0] === 2 && args[1] === 2) {
      const set = r.setValues;
      r.setValues = values => { set(values); if (fail) { fail=false; throw Error('respuesta perdida'); } };
    }
    return r;
  };
  assert.throws(()=>ctx.ejecutarPlanesReversiblesQTAS_([pago,saldo]),/respuesta perdida/);
  assert.deepEqual(pagos.data,[['ID','Monto'],['P-1',20],['','']]);
  assert.deepEqual(ventas.data,[['ID','Saldo'],[1,80],[2,50]]);
});

test('recuperacion no sobrescribe un valor ajeno y avisa de inconsistencia', () => {
  const sheet = mockSheet([['ID','Saldo'],[1,80],[2,50]]);
  const pending = plan(sheet, rows(sheet), [{ID:1,Saldo:60},{ID:2,Saldo:40}]);
  const range = sheet.getRange;
  sheet.getRange = (...args) => {
    const r = range(...args);
    if (args[0] === 3 && args[1] === 2) r.setValues = () => { sheet.data[1][1]=99; throw Error('fallo'); };
    return r;
  };
  assert.throws(()=>ctx.ejecutarPlanesReversiblesQTAS_([pending]),/No se pudo confirmar/);
  assert.deepEqual(sheet.data,[['ID','Saldo'],[1,99],[2,50]]);
});

test('planes reversibles rechazan borrados fisicos antes de escribir', () => {
  const sheet = mockSheet([['ID','Saldo'],[1,80]]);
  assert.throws(()=>ctx.ejecutarPlanesReversiblesQTAS_([plan(sheet,rows(sheet),[])]),/Plan no reversible/);
  assert.equal(sheet.deletions.length,0);
});


test('reversible: una sola lectura de la fila existente, sin releer tras guardar', () => {
  const sheet = mockSheet([['ID','Medio','Total'],[1,'Efectivo',100],[2,'Efectivo',200]]);
  const before = rows(sheet);
  sheet.reads.length = 0;
  const pending = ctx.planificarSincronizacionReversibleQTAS_(sheet,sheet.data[0],[before[0]],[{ID:1,Medio:'Transferencia'}],'ID');
  ctx.ejecutarPlanesReversiblesQTAS_([pending]);
  assert.deepEqual(sheet.reads,[{row:2,col:1,nr:1,nc:3}]);
  assert.deepEqual(sheet.writes,[{row:2,col:2,nr:1,nc:1}]);
  assert.deepEqual(sheet.data,[['ID','Medio','Total'],[1,'Transferencia',100],[2,'Efectivo',200]]);
});

test('reversible: append en lote consulta IDs una sola vez, sin releer datos', () => {
  const sheet = mockSheet([['ID','Monto'],[1,10],[2,20]]);
  const pending = ctx.planificarSincronizacionReversibleQTAS_(sheet,sheet.data[0],[],[{ID:3,Monto:30},{ID:4,Monto:40}],'ID');
  ctx.ejecutarPlanesReversiblesQTAS_([pending]);
  assert.deepEqual(sheet.reads,[{row:2,col:1,nr:2,nc:1}]);
  assert.deepEqual(sheet.writes,[{row:4,col:1,nr:2,nc:2}]);
});

test('reversible: conserva preflight de formulas, versiones y colisiones', () => {
  const sheet = mockSheet([['ID','Monto'],[1,10],[2,20]],[['',''],['','=5+5'],['','']]);
  const before = rows(sheet);
  const formula = ctx.planificarSincronizacionReversibleQTAS_(sheet,sheet.data[0],[before[0]],[{ID:1,Monto:15}],'ID');
  assert.throws(()=>ctx.ejecutarPlanesReversiblesQTAS_([formula]),/cambio antes/);
  const stale = ctx.planificarSincronizacionReversibleQTAS_(sheet,sheet.data[0],[before[1]],[{ID:2,Monto:25}],'ID');
  sheet.data[2][1]=99;
  assert.throws(()=>ctx.ejecutarPlanesReversiblesQTAS_([stale]),/cambio antes/);
  assert.throws(()=>ctx.planificarSincronizacionReversibleQTAS_(sheet,sheet.data[0],[],[{ID:2,Monto:50}],'ID'),/identificador nuevo ya existe/);
  assert.equal(sheet.writes.length,0);
});
