const fs = require('fs');
const path = require('path');

const filePath = path.join(__dirname, '..', 'index.html');
const lines = fs.readFileSync(filePath, 'utf8').split('\n');

lines.forEach((line, index) => {
    if (line.includes('src/renderer/modules/spc-charts.js')) {
        console.log(`spc-charts tag line: ${index + 1}`);
        console.log(`${index + 1}: ${line}`);
    }
    if (line.includes('src="app.js"')) {
        console.log(`app.js tag line: ${index + 1}`);
        console.log(`${index + 1}: ${line}`);
    }
});
