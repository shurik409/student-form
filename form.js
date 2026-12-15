const fs = require('node:fs/promises');
const { createWriteStream } = require('node:fs');
const path = require('node:path');
const { pipeline } = require('node:stream/promises');

const sheetsApi = 'https://sheets.googleapis.com/v4/spreadsheets/';
const driveApi = 'https://www.googleapis.com/drive/v3/files/';

const facultyAbbreviations = {
    'Механико-математический факультет': 'ММФ',
    'Биологический факультет': 'БИО',
    'Факультет географии и геоинформатики': 'ГЕО',
    'Институт бизнеса': 'ИБ',
    'Институт теологии': 'ТЕО',
    'Исторический факультет': 'ИСТ',
    'МГЭИ им. А.Д. Сахарова': 'МГЭИ',
    'МГЭИ им. А. Д. Сахарова': 'МГЭИ',
    'Факультет журналистики': 'ФЖ',
    'Факультет международных отношений': 'ФМО',
    'Факультет прикладной математики и информатики': 'ФПМИ',
    'Факультет радиофизики и компьютерных технологий': 'РФиКТ',
    'Факультет социокультурных коммуникаций': 'ФСК',
    'Факультет философии и социальных наук': 'ФФСН',
    'Физический факультет': 'ФИЗ',
    'Филологический факультет': 'ФИЛ',
    'Химический факультет': 'ХИМ',
    'Экономический факультет': 'ЭФ',
    'Географический факультет': 'ГЕО'
}

function spreadsheetId(link) {
    if (typeof link !== 'string') throw new Error('Вставьте ссылку на таблицу Google');
    const url = URL.parse(link.trim());
    const match = url && /^\/spreadsheets\/d\/([\w-]+)(?:\/|$)/.exec(url.pathname);
    if (url?.origin !== 'https://docs.google.com' || !match) {
        throw new Error('Вставьте ссылку на таблицу Google');
    }
    return match[1];
}

function driveFileId(link) {
    const url = URL.parse(link);
    if (url?.origin !== 'https://drive.google.com') return null;
    const id = url.searchParams.get('id') || /^\/file\/d\/([\w-]+)(?:\/|$)/.exec(url.pathname)?.[1];
    return id && /^[\w-]+$/.test(id) ? id : null;
}

function safeFolderName(name) {
    if (!name || name === '.' || /[<>:"/\\|?*\x00-\x1f]|[. ]$/.test(name) ||
        /^(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\.|$)/i.test(name)) {
        throw new Error('В таблице указано недопустимое название факультета');
    }
    return name;
}

function printStudent(student) {
    const { name, link, phone, school, city, faculty, speciality, studyBefore, whichFaculty, motivationLink, mail } = student;
    return `Имя: ${name}
    Ссылка на соц.сеть: ${link}
    Телефон: ${phone}
    Школа: ${school}
    Город: ${city}
    Желаемый факультет: ${faculty.join(', ')}
    Специальность: ${speciality.join(', ')}
    Учился раньше: ${studyBefore}
    Где: ${whichFaculty || ''}
    Мотивация: ${motivationLink.join(', ')}
    Почта: ${mail}`
}

function parseStudent(student) {
    return {
        name: student['фио'],
        link: student['ссылканааккаунтвсоциальнойсетивконтакте'] || student['ссылканааккаунтввконтакте'],
        phone: student['мобильныйтелефон'],
        school: student['учреждениеобразованиясредняяшколагимназиялицейкласс'] || student['учреждениеобразованиясредняяшколагимназиялицейссузкласс'],
        city: student['городпроживания'],
        faculty: (student['планируемыйыефакультеты'] || '').split(',').map(value => value.trim()).filter(Boolean),
        speciality: (student['планируемаяыеспециальностьи'] || '').split(',').map(value => value.trim()).filter(Boolean),
        studyBefore: student['тыужеучаствовалвпроектестудентбгунанеделю'],
        whichFaculty: student['еслидатонакакомфакультетеидокакогоэтапатыпрошелотправилмотивационноеписьмовыполнилзадания2турасталстудентомбгунанеделю'] || student['еслидатонакакомфакультетеидокакогоэтапатыпрошел'],
        motivationLink: (student['прикрепимотивационноеписьмонатемупочемуяхочустатьстудентомбгунанеделю'] || '').split(',').map(value => value.trim()).filter(Boolean),
        mail: student['адресэлектроннойпочты'],
    }
}

async function loadStudents(auth, id) {
    const { data: metadata } = await auth.request({
        url: sheetsApi + id,
        params: { fields: 'sheets(properties(index,title))' },
    });
    const first = metadata.sheets?.find(sheet => sheet.properties.index === 0);
    if (!first) return [];
    const range = `'${first.properties.title.replaceAll("'", "''")}'`;
    const { data } = await auth.request({
        url: `${sheetsApi}${id}/values/${encodeURIComponent(range)}`,
        params: { valueRenderOption: 'FORMATTED_VALUE' },
    });
    const [headings = [], ...rows] = data.values || [];
    const columns = headings.map(value => String(value).normalize('NFKC').toLowerCase().replace(/[^\p{L}\p{N}]/gu, ''));
    return rows.filter(row => row.some(Boolean)).map(row => parseStudent(Object.fromEntries(
        columns.map((column, i) => [column, String(row[i] ?? '')]),
    )));
}

async function exportStudents(auth, id, outputRoot, onProgress) {
    const students = await loadStudents(auth, id);
    for (const student of students) {
        student.faculty = [...new Set(student.faculty.map(safeFolderName))];
    }
    await fs.mkdir(outputRoot, { recursive: true });
    const output = await fs.mkdtemp(path.join(outputRoot, 'Экспорт-'));
    const counts = new Map();
    const downloads = [];

    for (const student of students) {
        const name = student.faculty.map(faculty => {
            const count = (counts.get(faculty) ?? 0) + 1;
            counts.set(faculty, count);
            return `${Object.hasOwn(facultyAbbreviations, faculty) ? facultyAbbreviations[faculty] : 'Ф'}-${count}`;
        }).join(' ');

        for (const faculty of student.faculty) {
            const folder = path.join(output, faculty);
            await fs.mkdir(folder, { recursive: true });
            await fs.writeFile(path.join(folder, `${name}.txt`), printStudent(student), { flag: 'wx' });
            student.motivationLink.forEach((link, index) => {
                const fileId = driveFileId(link);
                if (fileId) downloads.push({ fileId, folder, name: `${name}-${index + 1}` });
            });
        }
    }

    for (const [index, file] of downloads.entries()) {
        const url = driveApi + file.fileId;
        const { data: metadata } = await auth.request({ url, params: { fields: 'name' } });
        const extension = path.extname(metadata.name);
        const suffix = /^\.[a-z0-9]{1,10}$/i.test(extension) ? extension : '';
        const { data } = await auth.request({ url, params: { alt: 'media' }, responseType: 'stream' });
        await pipeline(data, createWriteStream(path.join(file.folder, file.name + suffix), { flags: 'wx' }));
        onProgress(Math.round((index + 1) / downloads.length * 100));
    }
    onProgress(100);
    return output;
}

module.exports = { exportStudents, spreadsheetId };
