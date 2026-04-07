const { app, BrowserWindow } = require('electron');
const path = require('path');
const fs = require('fs');

function createWindow() {
    const win = new BrowserWindow({
        width: 1000,
        height: 800,
        icon: path.join(__dirname, 'favicon.ico'),
        webPreferences: {
            nodeIntegration: true,
            contextIsolation: false
        }
    });

    // --- CONFIGURACIÓN DE LA BASE DE DATOS ---
    const dbName = 'transporte_estudio.db';
    const userDataPath = app.getPath('userData'); 
    const destPath = path.join(userDataPath, dbName);

    // 1. Verificamos si la carpeta existe
    if (!fs.existsSync(userDataPath)) {
        fs.mkdirSync(userDataPath, { recursive: true });
    }

    // 2. Verificamos si el archivo de la DB ya está ahí
    if (!fs.existsSync(destPath)) {
        // Ruta cuando la app está instalada vs cuando estás programando
        const sourcePath = app.isPackaged 
            ? path.join(process.resourcesPath, dbName) 
            : path.join(__dirname, dbName);

        if (fs.existsSync(sourcePath)) {
            try {
                fs.copyFileSync(sourcePath, destPath);
            } catch (err) {
                console.error("Error al copiar la base de datos:", err);
            }
        }
    }

    win.loadFile('index.html');
}

// INICIO SEGURO: Esperamos a que app esté listo antes de pedirle rutas o nombres
app.whenReady().then(() => {
    app.name = "AppTransporte"; 
    createWindow();
});

app.on('window-all-closed', () => {
    if (process.platform !== 'darwin') {
        app.quit();
    }
});