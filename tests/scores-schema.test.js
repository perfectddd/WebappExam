const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

const source = fs.readFileSync('google_apps_script.js', 'utf8');
const context = {};
vm.createContext(context);
vm.runInContext(source, context, { filename: 'google_apps_script.js' });

const resolveScoresSchema = context.resolveScoresSchema;
const buildScoreRow = context.buildScoreRow;
const handleGetLeaderboard = context.handleGetLeaderboard;

function canonicalHeaders() {
  return [' Timestamp ', 'StudentID', 'Name', 'SubjectCode', 'Score', 'TotalQuestions', 'Mode', 'DurationSeconds'];
}

{
  const schema = resolveScoresSchema(canonicalHeaders());
  assert.equal(schema.valid, true);
  assert.equal(schema.kind, 'canonical');
  assert.equal(schema.totalQuestions, 5);
  assert.equal(schema.mode, 6);
}

{
  const schema = resolveScoresSchema(['Timestamp', 'StudentID', 'Name', 'SubjectCode', 'Score', 'Total Questions']);
  assert.equal(schema.valid, true);
  assert.equal(schema.kind, 'legacy_core');
  assert.equal(schema.totalQuestions, 5);
  assert.equal(schema.mode, -1);
}

{
  const schema = resolveScoresSchema(['วันที่', 'รหัสนักเรียน', 'ชื่อ-นามสกุล', 'รหัสวิชา', 'คะแนน', 'จำนวนข้อที่ทำ']);
  assert.equal(schema.valid, true);
  assert.equal(schema.totalQuestions, 5);
}

{
  const schema = resolveScoresSchema(['Timestamp', 'StudentID', 'Name', 'SubjectCode', 'Score', 'Questions used', 'Mode']);
  assert.equal(schema.valid, true);
  assert.equal(schema.kind, 'legacy_positional_total');
  assert.equal(schema.mode, 6);
  assert.equal(schema.durationSeconds, -1);
}

{
  const schema = resolveScoresSchema(['Timestamp', 'StudentID', 'Name', 'SubjectCode', 'Score', '']);
  assert.equal(schema.valid, true);
  assert.equal(schema.totalQuestions, 5);
  assert.equal(schema.durationSeconds, -1);
}

{
  const schema = resolveScoresSchema(['Timestamp', 'StudentID', 'Name', 'SubjectCode', 'Score', '', 'Mode', 'DurationSeconds']);
  assert.equal(schema.valid, true);
  assert.equal(schema.totalQuestions, 5);
  assert.equal(schema.durationSeconds, 7);

  const row = buildScoreRow(schema, {
    timestamp: '2026-08-03', studentId: '1001', name: 'Test', subjectCode: 'LAW',
    score: 3, totalQuestions: 10, mode: 'Exam', durationSeconds: 60
  });
  assert.deepEqual(Array.from(row), ['2026-08-03', '1001', 'Test', 'LAW', 3, 10, 'Exam', 60]);
}

{
  const schema = resolveScoresSchema(['Timestamp', 'StudentID', 'Name', 'SubjectCode', 'Score', '', 'Mode', 'Duration']);
  assert.equal(schema.valid, true);
  assert.equal(schema.durationSeconds, 7);
}

{
  const schema = resolveScoresSchema(['Timestamp', 'StudentID', 'Name', 'SubjectCode', 'Score', '', 'Practice', 'DurationSeconds']);
  assert.equal(schema.valid, false);
}

{
  const scores = [
    ['Timestamp', 'StudentID', 'Name', 'SubjectCode', 'Score', '', 'Mode', 'DurationSeconds'],
    ['2026-08-03T00:00:00Z', '1001', 'Valid', 'LAW', 3, 10, 'Exam', 60],
    ['2026-08-03T00:01:00Z', '1002', 'Missing total', 'LAW', 3, '', 'Exam', 90],
    ['2026-08-03T00:02:00Z', '1003', 'Too high', 'LAW', 11, 10, 'Exam', 90],
    ['2026-08-03T00:03:00Z', '1004', 'Practice', 'LAW', 5, 10, 'Practice', 30]
  ];
  const sheetFor = data => ({ getDataRange: () => ({ getValues: () => data }) });
  const response = handleGetLeaderboard({
    getSheetByName: name => name === 'Scores' ? sheetFor(scores) : sheetFor([['SubjectCode', 'SubjectName'], ['LAW', 'Law']])
  });
  assert.equal(response.success, true);
  assert.equal(response.leaderboard.length, 1);
  assert.equal(response.leaderboard[0].score, 3);
  assert.equal(response.leaderboard[0].totalQuestions, 10);
}

{
  const scores = [
    ['Timestamp', 'StudentID', 'Name', 'SubjectCode', 'Score', 'Total Questions'],
    ['2026-08-03T00:00:00Z', '1001', 'Legacy', 'LAW', 3, 10]
  ];
  const sheetFor = data => ({ getDataRange: () => ({ getValues: () => data }) });
  const response = handleGetLeaderboard({
    getSheetByName: name => name === 'Scores' ? sheetFor(scores) : sheetFor([['SubjectCode', 'SubjectName'], ['LAW', 'Law']])
  });
  assert.equal(response.success, true);
  assert.equal(response.leaderboard[0].totalQuestions, 10);
}

console.log('Scores schema tests passed');
