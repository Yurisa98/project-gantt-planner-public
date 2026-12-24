import assert from 'node:assert/strict';
import test from 'node:test';
import ExcelJS from 'exceljs';
import { applyChanges, emptyData, makeRecord } from '../shared/model';
import { importChanges, importWorkbook } from '../src/importer';

type Row = { code: string; title: string; status?: string; priority?: string | number; effort?: string | number };

async function makeWorkbook(rows: Row[], project = 'Alpha') {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Tasks');
  sheet.getCell('E7').value = 'TASK DESCRIPTION';
  rows.forEach((row, index) => {
    const number = 8 + index;
    sheet.getCell(`B${number}`).value = row.code;
    sheet.getCell(`C${number}`).value = project;
    sheet.getCell(`E${number}`).value = row.title;
    sheet.getCell(`F${number}`).value = '2026-01-03';
    sheet.getCell(`G${number}`).value = '2026-01-08';
    if (row.status !== undefined) sheet.getCell(`H${number}`).value = row.status;
    if (row.priority !== undefined) sheet.getCell(`J${number}`).value = row.priority;
    if (row.effort !== undefined) sheet.getCell(`K${number}`).value = row.effort;
  });
  return new Uint8Array(await workbook.xlsx.writeBuffer()).buffer;
}

async function existingWorkspace() {
  return applyChanges(emptyData(), [
    { table: 'Projects', record: makeRecord({ id: 'p1', title: 'Alpha' }), expectedVersion: 0 },
    {
      table: 'Tasks',
      record: makeRecord({
        id: 't1', projectId: 'p1', code: 'T-01', title: 'Old title',
        plannedStart: '2026-01-01', plannedEnd: '2026-01-05',
        status: 'In Progress', progress: 80, notes: 'Keep this note',
        fields: { Priority: 'High', Effort: 5, Custom: 'keep-me' },
      }),
      expectedVersion: 0,
    },
  ]).data;
}

test('blank workbook priority, effort and status columns keep matched values and progress', async () => {
  const existing = await existingWorkspace();
  const preview = await importWorkbook('synthetic.xlsx', await makeWorkbook([
    { code: 'T-01', title: 'Updated title' },
    { code: 'T-02', title: 'New task' },
  ]));
  assert.deepEqual(preview.errors, []);
  const applied = applyChanges(existing, importChanges(preview.data, existing)).data;

  assert.equal(applied.Tasks.length, 2);
  const matched = applied.Tasks.find(row => row.code === 'T-01')!;
  assert.equal(matched.title, 'Updated title');
  assert.equal(matched.plannedStart, '2026-01-03');
  assert.equal(matched.notes, 'Keep this note');
  assert.equal(matched.fields.Priority, 'High');
  assert.equal(matched.fields.Effort, 5);
  assert.equal(matched.fields.Custom, 'keep-me');
  assert.equal(matched.status, 'In Progress');
  assert.equal(matched.progress, 80);

  const created = applied.Tasks.find(row => row.code === 'T-02')!;
  assert.equal(created.status, 'Not Started');
  assert.equal(created.progress, 0);
  assert.equal(created.fields.Priority, '');
  assert.equal(created.fields.Effort, '');
});

test('recognised status changes update progress while blank priority and effort stay', async () => {
  const existing = await existingWorkspace();
  const preview = await importWorkbook('synthetic.xlsx', await makeWorkbook([
    { code: 'T-01', title: 'Updated title', status: 'Completed' },
  ]));
  const applied = applyChanges(existing, importChanges(preview.data, existing)).data;
  const matched = applied.Tasks[0];
  assert.equal(matched.status, 'Completed');
  assert.equal(matched.progress, 100);
  assert.equal(matched.fields.Priority, 'High');
  assert.equal(matched.fields.Effort, 5);
});

test('unrecognised workbook status keeps matched status and progress', async () => {
  const existing = await existingWorkspace();
  const preview = await importWorkbook('synthetic.xlsx', await makeWorkbook([
    { code: 'T-01', title: 'Updated title', status: 'In Review' },
  ]));
  const applied = applyChanges(existing, importChanges(preview.data, existing)).data;
  const matched = applied.Tasks[0];
  assert.equal(matched.status, 'In Progress');
  assert.equal(matched.progress, 80);
  assert.equal(matched.fields.Priority, 'High');
  assert.equal(matched.fields.Effort, 5);
});

test('explicit workbook priority, effort and recognised status updates apply', async () => {
  const existing = await existingWorkspace();
  const preview = await importWorkbook('synthetic.xlsx', await makeWorkbook([
    { code: 'T-01', title: 'Updated title', status: 'On Hold', priority: 'Medium', effort: 3 },
  ]));
  const applied = applyChanges(existing, importChanges(preview.data, existing)).data;
  const matched = applied.Tasks[0];
  assert.equal(matched.status, 'On Hold');
  assert.equal(matched.fields.Priority, 'Medium');
  assert.equal(matched.fields.Effort, '3');
  assert.equal(matched.fields.Custom, 'keep-me');
});
