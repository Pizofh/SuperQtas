import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

const html = readFileSync(new URL('../App.html', import.meta.url), 'utf8');
const script = html.match(/<script>([\s\S]*?)<\/script>/)[1];
const core = script.slice(script.indexOf('    function crearColaAltasQTAS_('),
  script.indexOf('    // Fin del nucleo de cola de altas.'));
const sandbox = { console };
vm.runInNewContext(core, sandbox);
function setup() {
  const calls = [], confirmed = [], snapshots = [];
  const queue = sandbox.crearColaAltasQTAS_(
    (item, ok, error) => calls.push({ item, ok, error }),
    items => snapshots.push(JSON.stringify(items)),
    (item, resp) => confirmed.push([item.id, resp])
  );
  return { queue, calls, confirmed, snapshots };
}
test('frontend script parses', () => { new vm.Script(script); });
test('mixed registrations serialize RPC and freeze submitted payloads', () => {
  const { queue, calls, confirmed } = setup();
  const payload = { proveedor: 'Original', lineas: [{ cantidad: 1 }] };
  assert.equal(queue.agregar('compra', payload), true);
  payload.lineas[0].cantidad = 99;
  queue.agregar('venta', { cliente: { nombre: 'Segundo' } });
  assert.equal(calls.length, 1);
  assert.equal(calls[0].item.payload.lineas[0].cantidad, 1);
  assert.equal(queue.items[1].estado, 'pendiente');
  calls[0].ok({ ok: true, compraId: 1 });
  assert.equal(calls.length, 2);
  calls[1].ok({ ok: true, ventaId: 1 });
  assert.equal(queue.items.length, 0);
  assert.equal(confirmed.length, 2);
});
test('ambiguous errors retain payload and never automatically retry', () => {
  const { queue, calls, confirmed } = setup();
  queue.agregar('venta', { cliente: { nombre: 'Primero' } });
  queue.agregar('compra', { proveedor: 'Segundo' });
  calls[0].error(new Error('timeout'));
  assert.equal(queue.items[0].estado, 'revisar');
  assert.equal(queue.items[0].payload.cliente.nombre, 'Primero');
  assert.equal(calls.length, 2);
  calls[1].ok({ ok: true, compraId: 1 });
  assert.equal(confirmed.length, 1);
  assert.equal(queue.items.length, 1);
  assert.equal(queue.retirar(queue.items[0].id), true);
  assert.equal(queue.items.length, 0);
});
test('reload restores uncertain and unsent registrations without sending', () => {
  const { queue, calls } = setup();
  queue.restaurar([{ tipo: 'venta', estado: 'guardando', payload: { cliente: { nombre: 'A' } } },
    { tipo: 'compra', estado: 'pendiente', payload: { proveedor: 'B' } }]);
  assert.equal(calls.length, 0);
  assert.equal(queue.items.length, 2);
  assert.ok(queue.items.every(item => item.estado === 'revisar'));
});
test('queue capacity and removal protect in-flight data', () => {
  const { queue } = setup();
  for (let i = 0; i < 20; i++) assert.equal(queue.agregar('compra', { proveedor: 'A' }), true);
  assert.equal(queue.agregar('compra', {}), false);
  assert.equal(queue.retirar(queue.items[0].id), false);
  assert.equal(queue.items.length, 20);
});
test('consumed trigger cleanup selects only matching handler and id', () => {
  const source = readFileSync(new URL('../QTAS_Utils.gs', import.meta.url), 'utf8');
  const start = source.indexOf('function retirarTriggerPostProcesoConsumidoQTAS_(');
  const end = source.indexOf('function withScriptLock_(', start);
  const deleted = [];
  const triggers = [['post','1'],['post','2'],['backup','1']].map(([handler,id]) => ({
    getHandlerFunction: () => handler, getUniqueId: () => id
  }));
  const context = { ScriptApp: { getProjectTriggers: () => triggers, deleteTrigger: row => deleted.push(row) }, Logger: { log() {} } };
  vm.runInNewContext(source.slice(start,end), context);
  context.retirarTriggerPostProcesoConsumidoQTAS_(undefined,'post');
  context.retirarTriggerPostProcesoConsumidoQTAS_({ triggerUid: '1' },'post');
  assert.deepEqual(deleted, [triggers[0]]);
});
