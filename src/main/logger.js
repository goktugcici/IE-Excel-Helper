const { app } = require('electron');
const fs = require('fs');
const path = require('path');

const Logger = {
    logPath: null,

    init() {
        try {
            const userDataPath = app.getPath('userData');
            const logsDir = path.join(userDataPath, 'logs');
            
            if (!fs.existsSync(logsDir)) {
                fs.mkdirSync(logsDir, { recursive: true });
            }
            
            this.logPath = path.join(logsDir, 'error.log');
        } catch (e) {
            console.error('Failed to initialize error logger:', e);
        }
    },

    error(message, errorObject = null) {
        if (!this.logPath) this.init();
        
        try {
            const timestamp = new Date().toISOString();
            let logMsg = `[${timestamp}] ERROR: ${message}\n`;
            if (errorObject) {
                logMsg += `Stack: ${errorObject.stack || errorObject}\n`;
            }
            logMsg += `--------------------------------------------------\n`;
            
            if (this.logPath) {
                fs.appendFileSync(this.logPath, logMsg, 'utf8');
            }
            console.error(message, errorObject);
        } catch (e) {
            console.error('Failed to write to error log file:', e);
        }
    }
};

module.exports = Logger;
