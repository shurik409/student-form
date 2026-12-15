const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const os = require('node:os');
const path = require('node:path');
const { Readable } = require('node:stream');
const { test } = require('node:test');
const { exportStudents, spreadsheetId } = require('../form');

test('exports formatted Sheets rows and streams a Drive attachment', async context => {
    const root = await fs.mkdtemp(path.join(os.tmpdir(), 'student-form-test-'));
    context.after(() => fs.rm(root, { recursive: true, force: true }));
    await fs.writeFile(path.join(root, 'previous.txt'), 'old export');
    const faculty = 'Исторический факультет';
    const progress = [];
    const replies = [
        { data: { sheets: [{ properties: { index: 0, title: "Today's responses" } }] } },
        { data: { values: [
            ['ФИО', 'Планируемый(-ые) факультеты', 'Мобильный телефон',
                'Прикрепи мотивационное письмо на тему «Почему я хочу стать студентом БГУ на неделю»'],
            ['Test Participant', faculty, '+375291234567', 'https://drive.google.com/file/d/fixture/view'],
        ] } },
        { data: { name: 'letter.pdf' } },
        { data: Readable.from(['fixture content']) },
    ];
    const calls = [];
    const auth = { request: async options => {
        calls.push(options);
        return replies.shift();
    } };
    const output = await exportStudents(auth, 'fixture', root, percent => progress.push(percent));
    const student = await fs.readFile(path.join(output, faculty, 'ИСТ-1.txt'), 'utf8');
    assert.match(student, /Test Participant/);
    assert.match(student, /\+375291234567/);
    assert.equal(await fs.readFile(path.join(output, faculty, 'ИСТ-1-1.pdf'), 'utf8'), 'fixture content');
    assert.equal(await fs.readFile(path.join(root, 'previous.txt'), 'utf8'), 'old export');
    assert.equal(calls[1].params.valueRenderOption, 'FORMATTED_VALUE');
    assert.match(decodeURIComponent(calls[1].url), /'Today''s responses'$/);
    assert.equal(calls[3].responseType, 'stream');
    assert.equal(progress.at(-1), 100);
});

test('accepts a pasted Sheets link and handles an empty sheet', async context => {
    const root = await fs.mkdtemp(path.join(os.tmpdir(), 'student-form-test-'));
    context.after(() => fs.rm(root, { recursive: true, force: true }));
    assert.equal(spreadsheetId(' https://docs.google.com/spreadsheets/d/example/edit#gid=0 '), 'example');
    assert.throws(() => spreadsheetId('https://example.test/spreadsheets/d/example/edit'));
    const output = await exportStudents({request: async () => ({data: {sheets: []}})}, 'example', root,
        percent => assert.equal(percent, 100));
    assert.deepEqual(await fs.readdir(output), []);
});
