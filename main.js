const { app, BrowserWindow } = require('electron');
const path = require('path');
const fs = require('fs');

function createWindow() {
    const win = new BrowserWindow({
        width: 1200,
        height: 900,
        icon: path.join(__dirname, 'favicon.ico'),
        webPreferences: {
            nodeIntegration: true,
            contextIsolation: false
        }
    });

    // --- LA SOLUCIÓN DEFINITIVA PARA LA BASE DE DATOS ---
    // Si la app está empaquetada (.exe), busca al lado del .exe
    // Si estás programando, busca en la carpeta del proyecto
    const baseDir = app.isPackaged 
        ? path.dirname(app.getPath('exe')) 
        : __dirname;

    const dbName = 'transporte_estudio.db';
    const dbPath = path.join(baseDir, dbName);

    // Guardamos la ruta en una variable global para que el renderer la pueda usar si la necesita
    global.dbPath = dbPath;

    console.log("Buscando base de datos en:", dbPath);

    win.loadFile('index.html');
}

app.whenReady().then(() => {
    createWindow();
});

app.on('window-all-closed', () => {
    if (process.platform !== 'darwin') app.quit();
});