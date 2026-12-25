import assert from 'node:assert/strict';
import test from 'node:test';
import { downloadExcel } from '../src/index.js';

test('下载触发点击，移除链接并延迟释放对象 URL', async (t) => {
  const events: string[] = [];
  const link = {
    href: '',
    download: '',
    click() { events.push('click'); },
    remove() { events.push('remove'); },
  };
  Object.defineProperty(globalThis, 'document', {
    configurable: true,
    value: {
      createElement: () => link,
      body: { appendChild: () => events.push('append') },
    },
  });
  t.after(() => { Reflect.deleteProperty(globalThis, 'document'); });
  const revoke = t.mock.method(URL, 'revokeObjectURL');
  await downloadExcel({
    filename: '明细.xlsx',
    columns: [{ key: 'name', header: '姓名' }],
    data: [{ name: '张三' }],
  });
  assert.equal(link.download, '明细.xlsx');
  assert.deepEqual(events, ['append', 'click', 'remove']);
  assert.equal(revoke.mock.callCount(), 0);
  await new Promise((resolve) => setTimeout(resolve, 1100));
  assert.deepEqual(revoke.mock.calls[0].arguments, [link.href]);
});
