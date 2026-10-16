const { app, BrowserWindow, ipcMain, dialog } = require('electron');
const path = require('path');
const Store = require('electron-store');
const { registerIpcHandlers } = require('./src/main/ipc-handlers');
const Logger = require('./src/main/logger');

// Setup global error catching
process.on('uncaughtException', (err) => {
    Logger.error('Uncaught Exception', err);
    dialog.showErrorBox(
        'Kritik Uygulama Hatası',
        'Uygulamada beklenmeyen bir hata oluştu ve işlem durduruldu.\nDetaylar log dosyasına kaydedildi.\n\nHata: ' + err.message
    );
});

process.on('unhandledRejection', (reason, promise) => {
    Logger.error('Unhandled Promise Rejection', reason);
});

// Initialize electron-store & Logger
Store.initRenderer();
const store = new Store();
Logger.init();

let mainWindow;

function createWindow() {
    // Load saved window bounds
    const bounds = store.get('windowBounds') || { width: 1280, height: 850 };

    mainWindow = new BrowserWindow({
        width: bounds.width,
        height: bounds.height,
        x: bounds.x,
        y: bounds.y,
        minWidth: 1000,
        minHeight: 700,
        webPreferences: {
            nodeIntegration: false,
            contextIsolation: true,
            preload: path.join(__dirname, 'preload.js')
        },
        icon: path.join(__dirname, 'icon.ico'),
        title: "IE-Excel Pro | Endüstri Mühendisleri için Excel Formül Asistanı"
    });

    // Remove default menu
    mainWindow.setMenuBarVisibility(false);

    mainWindow.loadFile('index.html');

    // Save window bounds on close (prevent negative coords when minimized)
    mainWindow.on('close', () => {
        try {
            if (mainWindow && !mainWindow.isMinimized()) {
                store.set('windowBounds', mainWindow.getBounds());
            }
        } catch (e) {
            console.error('Failed to save window bounds:', e);
        }
    });

    // Open devtools if needed for debugging
    // mainWindow.webContents.openDevTools();
}

// Single Instance Lock (prevent concurrent instances corrupting store)
const gotTheLock = app.requestSingleInstanceLock();

if (!gotTheLock) {
    app.quit();
} else {
    app.on('second-instance', () => {
        if (mainWindow) {
            if (mainWindow.isMinimized()) mainWindow.restore();
            mainWindow.focus();
        }
    });

    app.whenReady().then(() => {
        // Register IPC Handlers once on startup
        registerIpcHandlers(ipcMain, () => mainWindow);

        createWindow();

        app.on('activate', () => {
            if (BrowserWindow.getAllWindows().length === 0) createWindow();
        });
    });

    app.on('window-all-closed', () => {
        if (process.platform !== 'darwin') app.quit();
    });
}
