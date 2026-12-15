const { app, BrowserWindow, ipcMain } = require('electron');
const { readFile } = require('node:fs/promises');
const path = require('node:path');
const { JWT } = require('google-auth-library');
const { exportStudents, spreadsheetId } = require('./form');

let mainWindow;
let exporting = false;

ipcMain.handle('students:export', async (event, link) => {
    if (event.sender !== mainWindow?.webContents || event.senderFrame !== event.sender.mainFrame || exporting) {
        throw new Error('Экспорт недоступен');
    }
    const id = spreadsheetId(link);
    const credentialsFile = process.env.GOOGLE_APPLICATION_CREDENTIALS;
    if (!credentialsFile) throw new Error('Задайте GOOGLE_APPLICATION_CREDENTIALS');
    exporting = true;
    try {
        const credentials = JSON.parse(await readFile(credentialsFile, 'utf8'));
        const auth = new JWT({
            email: credentials.client_email,
            key: credentials.private_key,
            scopes: [
                'https://www.googleapis.com/auth/spreadsheets.readonly',
                'https://www.googleapis.com/auth/drive.readonly',
            ],
        });
        return await exportStudents(auth, id, path.join(app.getPath('documents'), 'Факультеты'), progress => {
            if (!event.sender.isDestroyed()) event.sender.send('students:progress', progress);
        });
    } catch (error) {
        if (error.code === 'ENOENT') throw new Error('Файл учётных данных не найден');
        if (error.response) throw new Error('Google отклонил запрос. Проверьте доступ сервисного аккаунта');
        throw new Error('Не удалось выполнить экспорт. Проверьте настройки и данные таблицы');
    } finally {
        exporting = false;
    }
});

function createWindow() {
    mainWindow = new BrowserWindow({
        width: 800,
        height: 600,
        webPreferences: {
            preload: path.join(__dirname, 'preload.js'),
            contextIsolation: true,
            nodeIntegration: false,
            sandbox: true,
        },
    });
    mainWindow.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
    mainWindow.webContents.on('will-navigate', event => event.preventDefault());
    mainWindow.loadFile('index.html');
    mainWindow.on('closed', () => { mainWindow = undefined; });
}

app.whenReady().then(createWindow);
app.on('activate', () => { if (!mainWindow) createWindow(); });
app.on('window-all-closed', () => { if (process.platform !== 'darwin') app.quit(); });
