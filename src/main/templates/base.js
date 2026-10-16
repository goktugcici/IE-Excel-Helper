const ExcelJS = require('exceljs');

// Color Palette Definition (Modern Corporate Steel Blue & Cool Grey)
const headerFill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FF1F497D' } // Steel Blue
};
const headerFont = {
    name: 'Segoe UI',
    size: 11,
    bold: true,
    color: { argb: 'FFFFFFFF' }
};

const headerFillDark = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FF404040' } // Charcoal
};

const headerFillTeal = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FF366092' } // Teal/Blue
};

const summaryFill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFF2F2F2' } // Light Grey
};
const summaryFont = {
    name: 'Segoe UI',
    size: 10,
    bold: true,
    color: { argb: 'FF000000' }
};

const defaultFont = {
    name: 'Segoe UI',
    size: 10,
    color: { argb: 'FF000000' }
};

const borderThin = {
    top: { style: 'thin', color: { argb: 'FFD3D3D3' } },
    left: { style: 'thin', color: { argb: 'FFD3D3D3' } },
    bottom: { style: 'thin', color: { argb: 'FFD3D3D3' } },
    right: { style: 'thin', color: { argb: 'FFD3D3D3' } }
};

const doubleBottomBorder = {
    top: { style: 'thin', color: { argb: 'FFD3D3D3' } },
    left: { style: 'thin', color: { argb: 'FFD3D3D3' } },
    bottom: { style: 'double', color: { argb: 'FF000000' } },
    right: { style: 'thin', color: { argb: 'FFD3D3D3' } }
};

function applySheetStyles(ws) {
    ws.views = [{ showGridLines: true }];
    ws.eachRow((row) => {
        row.eachCell((cell) => {
            if (!cell.font) cell.font = defaultFont;
            if (!cell.border) cell.border = borderThin;
        });
    });
}

function autoFitWidths(ws) {
    ws.columns.forEach((column) => {
        let maxLength = 10;
        column.eachCell({ includeEmpty: true }, (cell) => {
            const val = cell.value;
            let strLen = 0;
            if (val !== null && val !== undefined) {
                if (typeof val === 'object' && val.formula) {
                    strLen = 12;
                } else {
                    strLen = String(val).length;
                }
            }
            if (strLen > maxLength) {
                maxLength = strLen;
            }
        });
        column.width = maxLength + 3;
    });
}

// Generators map

module.exports = {
    ExcelJS,
    headerFill,
    headerFont,
    headerFillDark,
    headerFillTeal,
    summaryFill,
    summaryFont,
    defaultFont,
    borderThin,
    doubleBottomBorder,
    applySheetStyles,
    autoFitWidths
};
