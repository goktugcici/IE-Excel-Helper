const fs = require('fs');
const path = require('path');

const filePath = path.join(__dirname, '..', 'index.html');
const lines = fs.readFileSync(filePath, 'utf8').split('\n');

lines.forEach((line, index) => {
    if (line.includes('data-tab="advanced-lookup"')) {
        console.log(`Nav button found on line: ${index + 1}`);
        // print a few lines around it
        for (let i = Math.max(0, index - 2); i < Math.min(lines.length, index + 8); i++) {
            console.log(`${i + 1}: ${lines[i]}`);
        }
    }
    if (line.includes('id="tab-advanced-lookup"')) {
        console.log(`Tab panel found on line: ${index + 1}`);
        for (let i = Math.max(0, index - 2); i < Math.min(lines.length, index + 8); i++) {
            console.log(`${i + 1}: ${lines[i]}`);
        }
    }
    if (line.includes('id="tab-ie-calcs"')) {
        console.log(`Next tab panel found on line: ${index + 1}`);
        for (let i = Math.max(0, index - 5); i < Math.min(lines.length, index + 3); i++) {
            console.log(`${i + 1}: ${lines[i]}`);
        }
    }
});
