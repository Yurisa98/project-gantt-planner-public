import assert from 'node:assert/strict';
import test from 'node:test';
import { applyChanges, emptyData, makeRecord } from '../shared/model';
import { duplicateTaskWarnings, importChanges } from '../src/importer';

test('importChanges updates existing tasks by code and preserves actual dates and dependencies', () => {
  const existing = applyChanges(emptyData(), [
    { table: 'Projects', record: makeRecord({ id: 'p1', title: 'Alpha' }), expectedVersion: 0 },
    {
      table: 'Tasks',
      record: makeRecord({
        id: 't1',
        projectId: 'p1',
        code: 'T-01',
        title: 'Old title',
        plannedStart: '2026-01-01',
        plannedEnd: '2026-01-05',
        actualStart: '2026-01-02',
        actualEnd: '2026-01-04',
        notes: 'Keep this note',
        progress: 80,
        status: 'In Progress',
        fields: { Priority: 'High', Custom: 'keep-me' },
      }),
      expectedVersion: 0,
    },
  ]).data;

  const incoming = emptyData();
  incoming.Projects.push(makeRecord({ id: 'imp-p1', title: 'alpha' }));
  incoming.Tasks.push(
    makeRecord({
      id: 'imp-t1',
      projectId: 'imp-p1',
      code: 't-01',
      title: 'Updated title',
      plannedStart: '2026-01-03',
      plannedEnd: '2026-01-08',
      status: 'In Progress',
      progress: 50,
      fields: { Priority: 'Low', 'Original status': 'In Progress' },
    }),
    makeRecord({
      id: 'imp-t2',
      projectId: 'imp-p1',
      code: 'T-02',
      title: 'New dependent task',
      plannedStart: '2026-01-09',
      plannedEnd: '2026-01-12',
      dependencies: ['imp-t1'],
    }),
  );

  const warnings = duplicateTaskWarnings(incoming, existing);
  assert.deepEqual(warnings, ['1 task matches existing task codes and will be updated.']);

  const changes = importChanges(incoming, existing);
  assert.equal(changes.length, 2);
  assert.equal(changes[0].record.id, 't1');
  assert.equal(changes[0].expectedVersion, 1);
  assert.equal(changes[0].record.title, 'Updated title');
  assert.equal(changes[0].record.actualStart, '2026-01-02');
  assert.equal(changes[0].record.actualEnd, '2026-01-04');
  assert.equal(changes[0].record.notes, 'Keep this note');
  assert.equal(changes[0].record.progress, 80);
  assert.equal(changes[0].record.fields.Priority, 'Low');
  assert.equal(changes[0].record.fields.Custom, 'keep-me');
  assert.equal(changes[1].expectedVersion, 0);
  assert.deepEqual(changes[1].record.dependencies, ['t1']);

  const applied = applyChanges(existing, changes).data;
  assert.equal(applied.Tasks.length, 2);
  assert.equal(applied.Tasks[0].title, 'Updated title');
  assert.equal(applied.Tasks[0].version, 2);
  assert.equal(applied.Tasks[0].notes, 'Keep this note');
  assert.equal(applied.Tasks[0].progress, 80);
  assert.equal(applied.Tasks[0].fields.Priority, 'Low');
  assert.equal(applied.Tasks[0].fields.Custom, 'keep-me');
});
