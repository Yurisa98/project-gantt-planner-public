import assert from 'node:assert/strict';
import test from 'node:test';
import ExcelJS from 'exceljs';
import { applyChanges, emptyData, makeRecord, type Data } from '../shared/model';
import { dependencyWarnings, duplicateTaskWarnings, importChanges, importWorkbook } from '../src/importer';

type Row = {
  code?: string; project?: string; phase?: string; title?: string; start?: string; end?: string;
  status?: string; owner?: string; priority?: string | number; effort?: string | number; deps?: string;
};

async function makeWorkbook(rows: Row[], project = 'Alpha') {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Tasks');
  sheet.getCell('E7').value = 'TASK DESCRIPTION';
  rows.forEach((row, index) => {
    const number = 8 + index;
    if (row.code !== undefined) sheet.getCell(`B${number}`).value = row.code;
    if (row.project !== undefined) sheet.getCell(`C${number}`).value = row.project;
    if (row.phase !== undefined) sheet.getCell(`D${number}`).value = row.phase;
    if (row.title !== undefined) sheet.getCell(`E${number}`).value = row.title;
    if (row.start !== undefined) sheet.getCell(`F${number}`).value = row.start;
    if (row.end !== undefined) sheet.getCell(`G${number}`).value = row.end;
    if (row.status !== undefined) sheet.getCell(`H${number}`).value = row.status;
    if (row.owner !== undefined) sheet.getCell(`I${number}`).value = row.owner;
    if (row.priority !== undefined) sheet.getCell(`J${number}`).value = row.priority;
    if (row.effort !== undefined) sheet.getCell(`K${number}`).value = row.effort;
    if (row.deps !== undefined) sheet.getCell(`L${number}`).value = row.deps;
  });
  return new Uint8Array(await workbook.xlsx.writeBuffer()).buffer;
}

function existingWorkspace() {
  return applyChanges(emptyData(), [
    { table: 'Projects', record: makeRecord({ id: 'p1', title: 'Alpha' }), expectedVersion: 0 },
    {
      table: 'Tasks',
      record: makeRecord({
        id: 't2', projectId: 'p1', code: 'T-02', title: 'Second task', phase: 'Build', owner: 'Aisha',
        plannedStart: '2026-01-06', plannedEnd: '2026-01-08', status: 'Not Started', progress: 0,
      }),
      expectedVersion: 0,
    },
    {
      table: 'Tasks',
      record: makeRecord({
        id: 't1', projectId: 'p1', code: 'T-01', title: 'Existing task', phase: 'Build', owner: 'Aisha',
        plannedStart: '2026-01-01', plannedEnd: '2026-01-05', status: 'In Progress', progress: 80,
        notes: 'Keep this note', dependencies: ['t2'],
        fields: { Priority: 'High', Effort: 5, Custom: 'keep-me', 'Original status': 'In Progress' },
      }),
      expectedVersion: 0,
    },
  ]).data;
}

async function runImport(rows: Row[], existing = existingWorkspace()) {
  const preview = await importWorkbook('synthetic.xlsx', await makeWorkbook(rows));
  const warnings = [...duplicateTaskWarnings(preview.data, existing), ...dependencyWarnings(preview.data, existing), ...preview.warnings];
  const changes = importChanges(preview.data, existing);
  const applied = applyChanges(existing, changes).data;
  return { preview, warnings, changes, applied, matched: applied.Tasks.find(row => row.code === 'T-01')! };
}

const base: Row = { code: 'T-01', project: 'Alpha', start: '2026-01-03', end: '2026-01-08' };

test('blank workbook priority, effort and status columns keep matched values and progress', async () => {
  const { preview, applied, matched } = await runImport([
    { ...base, title: 'Updated title' },
    { code: 'T-03', project: 'Alpha', phase: 'Build', title: 'New task', start: '2026-01-09', end: '2026-01-10' },
  ]);
  assert.deepEqual(preview.errors, []);
  assert.equal(applied.Tasks.length, 3);
  assert.equal(matched.title, 'Updated title');
  assert.equal(matched.plannedStart, '2026-01-03');
  assert.equal(matched.notes, 'Keep this note');
  assert.equal(matched.fields.Priority, 'High');
  assert.equal(matched.fields.Effort, 5);
  assert.equal(matched.fields.Custom, 'keep-me');
  assert.equal(matched.status, 'In Progress');
  assert.equal(matched.progress, 80);

  const created = applied.Tasks.find(row => row.code === 'T-03')!;
  assert.equal(created.status, 'Not Started');
  assert.equal(created.progress, 0);
  assert.equal(created.fields.Priority, '');
  assert.equal(created.fields.Effort, '');
});

test('blank phase, owner and dependency cells preserve matched values', async () => {
  const { matched } = await runImport([{ ...base, title: 'Updated title', deps: '' }]);
  assert.equal(matched.phase, 'Build');
  assert.equal(matched.owner, 'Aisha');
  assert.deepEqual(matched.dependencies, ['t2']);
  assert.equal(matched.status, 'In Progress');
  assert.equal(matched.progress, 80);
});

test('partial XLSX dependency resolves an existing nonarchived same-project task without warning', async () => {
  const { preview, warnings, matched } = await runImport([{ ...base, phase: 'Build', title: 'Updated title', owner: 'Bala', deps: 'T-02' }]);
  assert.deepEqual(preview.errors, []);
  assert.equal(dependencyWarnings(preview.data, existingWorkspace()).length, 0);
  assert.ok(!warnings.some(warning => /did not match|ambiguous/.test(warning)));
  assert.deepEqual(matched.dependencies, ['t2']);
  assert.equal(matched.fields['Dependency codes'], undefined);
});

test('full workbook dependency remapping covers existing and newly created tasks', async () => {
  const { preview, applied, matched } = await runImport([
    { ...base, phase: 'Build', title: 'Updated title', owner: 'Bala', deps: 'T-02' },
    { code: 'T-02', project: 'Alpha', phase: 'Build', title: 'Second task', start: '2026-01-06', end: '2026-01-08', owner: 'Aisha' },
    { code: 'T-03', project: 'Alpha', phase: 'Build', title: 'New task', start: '2026-01-09', end: '2026-01-10', deps: 'T-02,T-04' },
    { code: 'T-04', project: 'Alpha', phase: 'Build', title: 'Another new task', start: '2026-01-06', end: '2026-01-08' },
  ]);
  assert.deepEqual(preview.errors, []);
  assert.deepEqual(matched.dependencies, ['t2']);
  const created = applied.Tasks.find(row => row.code === 'T-03')!;
  const another = applied.Tasks.find(row => row.code === 'T-04')!;
  assert.equal(created.dependencies.length, 2);
  assert.ok(created.dependencies.includes('t2'));
  assert.ok(created.dependencies.includes(another.id));
});

test('unresolved and ambiguous references warn and keep valid links', async () => {
  const partial = await runImport([{ ...base, phase: 'Build', title: 'Updated title', owner: 'Bala', deps: 'T-02,T-99' }]);
  assert.deepEqual(partial.matched.dependencies, ['t2']);
  assert.ok(partial.warnings.some(warning => /T-99/.test(warning) && /kept other valid links/.test(warning)));

  const existing = existingWorkspace();
  // applyChanges forbids duplicate active codes, so simulate an ambiguous legacy dataset directly.
  const legacy: Data = { ...existing, Tasks: [...existing.Tasks, makeRecord({ id: 't-dup', projectId: 'p1', code: 'T-02', title: 'Legacy duplicate', plannedStart: '2026-01-06', plannedEnd: '2026-01-08' })] };
  const preview = await importWorkbook('synthetic.xlsx', await makeWorkbook([{ ...base, title: 'Updated title', deps: 'T-02,T-03' }]));
  const warnings = dependencyWarnings(preview.data, legacy);
  assert.ok(warnings.some(warning => /dependency T-02 is ambiguous/.test(warning)));
  assert.ok(warnings.some(warning => /dependency T-03 did not match/.test(warning)));
  const changes = importChanges(preview.data, legacy);
  assert.deepEqual(changes[0].record.dependencies, ['t2']);
});

test('recognised status changes update progress while On Hold retains matched progress', async () => {
  const completed = await runImport([{ ...base, phase: 'Build', title: 'Updated title', owner: 'Bala', status: 'Completed' }]);
  assert.equal(completed.matched.status, 'Completed');
  assert.equal(completed.matched.progress, 100);
  assert.equal(completed.matched.fields.Priority, 'High');
  assert.equal(completed.matched.fields.Effort, 5);

  const hold = await runImport([{ ...base, phase: 'Build', title: 'Updated title', owner: 'Bala', status: 'On Hold' }]);
  assert.equal(hold.matched.status, 'On Hold');
  assert.equal(hold.matched.progress, 80);
});

test('unknown status warns per row and describes matched retention and new defaults', async () => {
  const { preview, warnings, applied, matched } = await runImport([
    { ...base, phase: 'Build', title: 'Updated title', owner: 'Bala', status: 'In Review', deps: 'T-02' },
    { code: 'T-04', project: 'Alpha', phase: 'Build', title: 'New bad status', start: '2026-01-09', end: '2026-01-10', status: 'In Review' },
  ]);
  assert.equal(matched.status, 'In Progress');
  assert.equal(matched.progress, 80);
  assert.deepEqual(matched.dependencies, ['t2']);
  const created = applied.Tasks.find(row => row.code === 'T-04')!;
  assert.equal(created.status, 'Not Started');
  assert.equal(created.progress, 0);
  const statusWarnings = preview.warnings.filter(warning => /In Review/.test(warning));
  assert.equal(statusWarnings.length, 2);
  assert.ok(statusWarnings[0].includes('Tasks row 8'));
  assert.ok(statusWarnings[1].includes('Tasks row 9'));
  for (const warning of statusWarnings) {
    assert.match(warning, /Matched tasks keep their current status and progress/);
    assert.match(warning, /new tasks use Not Started with 0% progress/);
  }
  assert.ok(warnings.includes(statusWarnings[0]));
});

test('coded row with blank title warns and is skipped while date validation stays intact', async () => {
  const skipped = await runImport([
    { code: 'T-01', project: 'Alpha', phase: 'Phase Two', title: '', start: '2026-01-03', end: '2026-01-08', owner: 'Bala', priority: 'Low' },
    { code: 'T-03', project: 'Alpha', phase: 'Build', title: 'New task', start: '2026-01-09', end: '2026-01-10' },
  ]);
  assert.equal(skipped.applied.Tasks.find(row => row.code === 'T-01')!.title, 'Existing task');
  assert.ok(skipped.preview.warnings.some(warning => /Tasks row 8.*title is blank/.test(warning)));
  assert.equal(skipped.applied.Tasks.find(row => row.code === 'T-03')!.title, 'New task');

  const noStart = await importWorkbook('synthetic.xlsx', await makeWorkbook([
    { code: 'T-01', project: 'Alpha', title: 'Updated title', end: '2026-01-08' },
  ]));
  assert.deepEqual(noStart.errors, ['Tasks row 8: check project and planned dates.']);
  const noProject = await importWorkbook('synthetic.xlsx', await makeWorkbook([
    { code: 'T-01', title: 'Updated title', start: '2026-01-03', end: '2026-01-08' },
  ]));
  assert.deepEqual(noProject.errors, ['Tasks row 8: check project and planned dates.']);
});

test('explicit workbook priority, effort and recognised status updates apply', async () => {
  const { matched } = await runImport([
    { ...base, phase: 'Build', title: 'Updated title', owner: 'Bala', status: 'On Hold', priority: 'Medium', effort: 3 },
  ]);
  assert.equal(matched.status, 'On Hold');
  assert.equal(matched.fields.Priority, 'Medium');
  assert.equal(matched.fields.Effort, '3');
  assert.equal(matched.fields.Custom, 'keep-me');
});
