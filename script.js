// DOM Elements
let sheetData;
let fileName = '';

const uploadArea = document.getElementById('uploadArea');
const fileInput = document.getElementById('costingSheet');
const fileInfo = document.getElementById('fileInfo');
const fileNameSpan = document.getElementById('fileName');
const previewTable = document.getElementById('previewTable');
const previewGrid = document.getElementById('previewGrid');
const processBtn = document.getElementById('processBtn');
const statusDiv = document.getElementById('status');

// Upload area click handler
uploadArea.addEventListener('click', () => {
    fileInput.click();
});

// Drag and drop handlers
uploadArea.addEventListener('dragover', (e) => {
    e.preventDefault();
    uploadArea.style.borderColor = 'var(--accent)';
    uploadArea.style.background = 'rgba(36, 36, 36, 0.8)';
});

uploadArea.addEventListener('dragleave', (e) => {
    e.preventDefault();
    uploadArea.style.borderColor = 'var(--border)';
    uploadArea.style.background = 'var(--bg-elevated)';
});

uploadArea.addEventListener('drop', (e) => {
    e.preventDefault();
    uploadArea.style.borderColor = 'var(--border)';
    uploadArea.style.background = 'var(--bg-elevated)';
    
    const file = e.dataTransfer.files[0];
    if (file && (file.name.endsWith('.xlsx') || file.name.endsWith('.xls'))) {
        fileInput.files = e.dataTransfer.files;
        handleFile(file);
    } else {
        showStatus('Please upload an Excel file (.xlsx or .xls)', 'error');
    }
});

fileInput.addEventListener('change', function(e) {
    const file = e.target.files[0];
    if (file) {
        handleFile(file);
    }
});

function handleFile(file) {
    fileName = file.name;
    fileNameSpan.textContent = fileName;
    fileInfo.style.display = 'flex';
    showStatus('Loading file...', 'info');
    
    const reader = new FileReader();
    reader.onload = (e) => {
        try {
            // Read the file and get calculated values, not formulas
            sheetData = XLSX.read(e.target.result, { 
                type: 'array',
                cellFormula: false, // Don't keep formulas
                cellText: false,     // Don't keep formatted text
                cellDates: true      // Keep dates if any
            });
            updatePreview();
            processBtn.disabled = false;
            showStatus('File loaded successfully! Ready to extract.', 'success');
        } catch (err) {
            showStatus('Error reading file: ' + err.message, 'error');
            processBtn.disabled = true;
        }
    };
    reader.readAsArrayBuffer(file);
}

function getValue(cell) {
    if (!sheetData) return '';
    const sheet = sheetData.Sheets[sheetData.SheetNames[0]];
    const cellData = sheet[cell];
    
    // Return the value (v) which is the calculated result, not the formula (f)
    if (cellData && cellData.v !== undefined) {
        return cellData.v;
    }
    return '';
}

function formatValue(value) {
    if (value === '' || value === null || value === undefined) return '—';
    if (typeof value === 'number') {
        return new Intl.NumberFormat('en-IN', {
            maximumFractionDigits: 2,
            minimumFractionDigits: 2
        }).format(value);
    }
    return value;
}

function updatePreview() {
    // Get the first 10 costing items from P14:P23 using values only
    const costingItems = [
        ['1. PLC HW', getValue('P14')],
        ['2. PLC SW', getValue('P15')],
        ['3. IT HW', getValue('P16')],
        ['4. IT SW', getValue('P17')],
        ['5. DRV SinG', getValue('P18')],
        ['6. DRV SinS', getValue('P19')],
        ['7. DRV DC', getValue('P20')],
        ['8. DRV MC', getValue('P21')],
        ['9. MotorsAC', getValue('P22')],
        ['10. MotorsDC', getValue('P23')]
    ];
    
    let html = '';
    costingItems.forEach(item => {
        const formattedValue = formatValue(item[1]);
        html += `
            <div class="preview-item">
                <span class="label">${item[0]}</span>
                <span class="value">${formattedValue}</span>
            </div>
        `;
    });
    
    previewGrid.innerHTML = html;
    previewTable.style.display = 'block';
}

function showStatus(message, type) {
    statusDiv.textContent = message;
    statusDiv.className = 'status ' + type;
}

processBtn.addEventListener('click', function() {
    if (!sheetData) {
        showStatus('Please upload a file first', 'error');
        return;
    }
    
    try {
        showStatus('Generating report...', 'info');
        
        // Extract the main item values from P14:P44 (31 items total) - using VALUES not formulas
        const allMainItems = [
            '1. PLC HW', '2. PLC SW', '3. IT HW', '4. IT SW', '5. DRV SinG',
            '6. DRV SinS', '7. DRV DC', '8. DRV MC', '9. MotorsAC', '10. MotorsDC',
            '11. MotorsServ', '12. SGR-SieStd', '13. SGR-SieSpl', '14. SGR Other', '15. Panels',
            '16. Busbars', '17. Wires', '18. Ax Panels ( Accessories)', '19. Misc1', '20. Misc2',
            '21. Mfg Manpower cost & Factory cost', '22. Phoenix', '23. MTL', '24. Others3', '25. Others4',
            '26. Others5', '27. Others6', '28. Others7', '29. Others8', '30. Others9', '31. Others10'
        ];
        
        // Items to exclude (Phoenix through Others10 - 10 items)
        const excludeItems = [
            '22. Phoenix', '23. MTL', '24. Others3', '25. Others4', '26. Others5',
            '27. Others6', '28. Others7', '29. Others8', '30. Others9', '31. Others10'
        ];
        
        // Filter out the excluded items and renumber
        const mainItems = [];
        const mainValues = [];
        let newNumber = 1;
        
        for (let i = 0; i < allMainItems.length; i++) {
            const item = allMainItems[i];
            // Get the VALUE from the cell, not the formula
            const value = getValue(`P${14 + i}`) || 0;
            
            // Check if this item should be excluded
            if (!excludeItems.includes(item)) {
                // Renumber the item
                const itemWithoutNumber = item.substring(item.indexOf('.') + 2); // Remove the number and dot
                mainItems.push(`${newNumber}. ${itemWithoutNumber}`);
                mainValues.push(value);
                newNumber++;
            }
        }
        
        // Extract additional values - using VALUES not formulas
        const p112 = getValue('P112') || ''; // Duty Clearance
        const p86 = getValue('P86') || '';   // Packing Material
        const p93 = getValue('P93') || '';   // Site Cost
        const p63 = getValue('P63') || '';   // E & C Site Cost
        const p87 = getValue('P87') || '';   // Transport to client
        const p89 = getValue('P89') || '';   // Cost to Money
        const p90 = getValue('P90') || '';   // Insurance
        const p91 = getValue('P91') || '';   // Contingency
        const p51 = getValue('P51') || '';   // Inhouse mandays
        
        const aa2 = getValue('AA3') || ''; // Total Value from Costing sheet
        const aa3 = getValue('AA3') || ''; // Expected VA from Costing sheet
        const aa4 = getValue('AA4') || ''; // For H71
        const aa5 = getValue('AA5') || ''; // Expected SM from Costing sheet
        const aa6 = getValue('AA6') || ''; // For H72
        
        // Create data array with the new structure
        const data = [
            // Header rows (0-24)
            ['PROJECT :', '', '', '', '', '', '', '', ''],
            ['', '', '', '', '', '', '', '', ''],
            ['Client :', '', 'End Client :', '', '', '', 'USD Conversion rates', '', ''],
            ['Order No. :', '', 'Works Order No.:', '', '', '', 'For Costing Sheet', '', ''],
            ['', '', '', '', '', '', 'For Cost/Expenses', '', ''],
            ['Technical Details', '', '', '', '', '', '', '', ''],
            ['Process', '', '', '', '', '', 'EURO Conversion rates', '', ''],
            ['PLC', '', '', '', '', '', 'For Cost/Expenses', '', ''],
            ['SCADA', '', '', '', '', '', '', '', ''],
            ['Drives', '', '', '', '', '', '', '', ''],
            ['Other 3. Number of SCADA stations', '', '1', '', '', '', '', '', ''],
            ['', '', '', '', '', '', '', '', ''],
            ['Important Dates', '', '', '', '', '', '', '', ''],
            ['', '', '', 'Date', '', '', '', '', ''],
            ['', '', '', 'Planned', 'Actual', '', '', '', ''],
            ['1. First Project Review', '', '', '', '', '', '', '', ''],
            ['2. Mid Project Review', '', '', '', '', '', '', '', ''],
            ['3. FAT', '', '', '', '', '', '', '', ''],
            ['4. Commissioning', '', '', '', '', '', '', '', ''],
            ['5. Handover', '', '', '', '', '', '', '', ''],
            ['', '', '', '', '', '', '', '', ''],
            ['Costing Details', '', '', '', '', '', '', '', ''],
            ['', 'Cost', '', '', '', '', '', '', ''],
            ['', 'Considered', 'Actual', 'Difference', 'Remark', '% cost Used', 'Job Completion', 'More Cost Required', 'Saving'],
            ['', '', '', '', '', '', '', '', '']
        ];
        
        // Add the main item rows (now 21 items: original 20 + Mfg Manpower)
        for (let i = 0; i < mainItems.length; i++) {
            const rowIndex = 25 + i; // This will be rows 26-46 in Excel
            
            // Make sure we have data arrays ready
            while (data.length <= rowIndex) {
                data.push(['', '', '', '', '', '', '', '', '']);
            }
            
            // Column A: Item number + description
            data[rowIndex][0] = mainItems[i];
            
            // Column B: Value from corresponding P column (already a value, not formula)
            data[rowIndex][1] = mainValues[i];
        }
        
        // Add the remaining additional cost items (starting after the main items)
        const additionalItems = [
            ['22. Duty Clearance', p112],
            ['23. Packing Material', p86],
            ['24. Site Cost ( Deputation )', p93],
            ['25. E & C Site Cost', p63],
            ['26. Transport to client', p87],
            ['27. Cost to Money', p89],
            ['28. Insurance', p90],
            ['29. Contingency', p91],
            ['30. Inhouse mandays', p51]
        ];
        
        // Add additional items to data array (starting after main items)
        const startAdditionalRow = 25 + mainItems.length; // Row after the last main item
        additionalItems.forEach((item, index) => {
            const rowIndex = startAdditionalRow + index;
            while (data.length <= rowIndex) {
                data.push(['', '', '', '', '', '', '', '', '']);
            }
            data[rowIndex][0] = item[0];
            data[rowIndex][1] = item[1];
        });
        
        // Add blank row and TOTAL row
        const lastItemRow = startAdditionalRow + additionalItems.length - 1; // Last item row index
        const blankRowIndex = lastItemRow + 1;
        const totalRowIndex = blankRowIndex + 1;
        
        // Ensure we have rows up to totalRowIndex
        while (data.length <= totalRowIndex) {
            data.push(['', '', '', '', '', '', '', '', '']);
        }
        
        // Add blank separator row
        data[blankRowIndex] = ['', '', '', '', '', '', '', '', ''];
        
        // Add TOTAL label row
        data[totalRowIndex] = ['TOTAL', '', '', '', '', '', '', '', ''];
        
        // Add project summary rows (starting after TOTAL row)
        const summaryStartIndex = totalRowIndex + 2; // Leave one blank row after TOTAL
        data.push(['', '', '', '', '', '', '', '', '']); // Blank separator
        
        // Add all summary rows with updated labels to match the formulas
        data.push(['Project Summary', '', '', '', '', 'Cost Projections', '', '', 'Remark']);
        data.push(['Description', '', '', 'Price', '', 'Description', '', 'Price', '']);
        data.push(['Total Value', '', '', aa2, '', 'Total Value', '', aa2, '']); // Row 61 (D61, H61)
        data.push(['', '', 'Variations', '0', '', 'Variations', '', '0', '']); // Row 62 (D62, H62)
        data.push(['', '', 'SUBTOTAL', '', '', 'SUBTOTAL', '', '', '']); // Row 63 (D63, H63)
        data.push(['', '', '', '', '', '', '', '', '']); // Row 64 - Blank
        data.push(['All Expenses (Except Manpower)', '', '', '', '', 'All Expenses (Except Manpower)', '', '', '']); // Row 65 (D65)
        data.push(['Manday Expenses', '', '', '', '', 'Manday Expenses', '', '', '']); // Row 66 (D66, H66)
        data.push(['SUBTOTAL', '', '', '', '', 'SUBTOTAL', '', '', '']); // Row 67 (D67, H67)
        data.push(['', '', '', '', '', '', '', '', '']); // Row 68 - Blank
        data.push(['Present VA', '', '', '', '', 'Final VA', '', aa3, '']); // Row 69 (D69, H69)
        data.push(['Present SM', '', '', '', '', 'Final SM', '', aa5, '']); // Row 70 (D70, H70)
        data.push(['', '', '', '', '', 'Expected VA', '', aa4, '']); // Row 71 (H71 from AA4)
        data.push(['', '', '', '', '', 'Expected SM', '', aa6, '']); // Row 72 (H72 from AA6)
        
        // Create worksheet
        const ws = XLSX.utils.aoa_to_sheet(data);
        
        // Calculate the last data row (last item row)
        const lastDataRow = lastItemRow;
        
        // Add formulas for all item rows from rows 26 to last data row
        for (let row = 25; row <= lastDataRow; row++) {
            const rowNumber = row + 1; // Convert to 1-based for Excel
            
            // Check if this row has a value in column B (to avoid empty rows)
            if (data[row] && data[row][1] !== undefined && data[row][1] !== '') {
                
                // 1. Difference formula: =B{row}-C{row} (Column D)
                const diffCell = XLSX.utils.encode_cell({ r: row, c: 3 }); // Column D (index 3)
                ws[diffCell] = {
                    t: 'n',
                    f: `=B${rowNumber}-C${rowNumber}`
                };
                
                // 2. Remark formula: =IF(D{row}<0,"ALERT","") (Column E)
                const remarkCell = XLSX.utils.encode_cell({ r: row, c: 4 }); // Column E (index 4)
                ws[remarkCell] = {
                    t: 's',
                    f: `=IF(D${rowNumber}<0,"ALERT","")`
                };
                
                // 3. % cost Used formula: =IFERROR(C{row}/B{row}, "") (Column F)
                const percentCell = XLSX.utils.encode_cell({ r: row, c: 5 }); // Column F (index 5)
                ws[percentCell] = {
                    t: 'n',
                    f: `=IFERROR(C${rowNumber}/B${rowNumber}, "")`
                };
                
                // 4. More Cost Required formula: =(1-G{row})*B{row} (Column H)
                const moreCostCell = XLSX.utils.encode_cell({ r: row, c: 7 }); // Column H (index 7)
                ws[moreCostCell] = {
                    t: 'n',
                    f: `=(1-G${rowNumber})*B${rowNumber}`
                };
                
                // 5. Saving formula: =B{row}-(C{row}+H{row}) (Column I)
                const savingCell = XLSX.utils.encode_cell({ r: row, c: 8 }); // Column I (index 8)
                ws[savingCell] = {
                    t: 'n',
                    f: `=B${rowNumber}-(C${rowNumber}+H${rowNumber})`
                };
            }
        }
        
        // ============= TOTAL ROW =============
        const totalRow = totalRowIndex;
        
        // B{totalRow} = SUM(B26:B{lastDataRow+1})
        const bTotalCell = XLSX.utils.encode_cell({ r: totalRow, c: 1 });
        ws[bTotalCell] = {
            t: 'n',
            f: `=SUM(B26:B${lastDataRow+1})`
        };
        
        // C{totalRow} = SUM(C26:C{lastDataRow+1})
        const cTotalCell = XLSX.utils.encode_cell({ r: totalRow, c: 2 });
        ws[cTotalCell] = {
            t: 'n',
            f: `=SUM(C26:C${lastDataRow+1})`
        };
        
        // D{totalRow} = SUM(D26:D{lastDataRow+1})
        const dTotalCell = XLSX.utils.encode_cell({ r: totalRow, c: 3 });
        ws[dTotalCell] = {
            t: 'n',
            f: `=SUM(D26:D${lastDataRow+1})`
        };
        
        // H{totalRow} = SUM(H26:H{lastDataRow+1})
        const hTotalCell = XLSX.utils.encode_cell({ r: totalRow, c: 7 });
        ws[hTotalCell] = {
            t: 'n',
            f: `=SUM(H26:H${lastDataRow+1})`
        };
        
        // I{totalRow} = SUM(I26:I{lastDataRow+1})
        const iTotalCell = XLSX.utils.encode_cell({ r: totalRow, c: 8 });
        ws[iTotalCell] = {
            t: 'n',
            f: `=SUM(I26:I${lastDataRow+1})`
        };
        
        // ============= PROJECT SUMMARY FORMULAS =============
        // The summary section starts at summaryStartIndex
        const summaryStart = summaryStartIndex;
        
        // Get specific row indices within summary section
        const row61 = summaryStart + 2; // Total Value row (D61, H61)
        const row62 = summaryStart + 3; // Variations row (D62, H62)
        const row63 = summaryStart + 4; // SUBTOTAL row (D63, H63)
        const row64 = summaryStart + 5; // Blank row
        const row65 = summaryStart + 6; // All Expenses row (D65)
        const row66 = summaryStart + 7; // Manday Expenses row (D66, H66)
        const row67 = summaryStart + 8; // SUBTOTAL row (D67, H67)
        const row68 = summaryStart + 9; // Blank row
        const row69 = summaryStart + 10; // Present VA / Final VA row (D69, H69)
        const row70 = summaryStart + 11; // Present SM / Final SM row (D70, H70)
        const row71 = summaryStart + 12; // Expected VA row (H71)
        const row72 = summaryStart + 13; // Expected SM row (H72)
        
        // Row 63 (D63 = D61 + D62)
        const d63Cell = XLSX.utils.encode_cell({ r: row63, c: 3 });
        ws[d63Cell] = {
            t: 'n',
            f: `=D${row61+1}+D${row62+1}`
        };

        // Row 63 (H63 = H61 + H62)
        const h63Cell = XLSX.utils.encode_cell({ r: row63, c: 7 });
        ws[h63Cell] = {
            t: 'n',
            f: `=H${row61+1}+H${row62+1}`
        };

        // Row 65 (D65 = SUM(C26:C54))
        const d65Cell = XLSX.utils.encode_cell({ r: row65, c: 3 });
        ws[d65Cell] = {
            t: 'n',
            f: `=SUM(C26:C54)`
        };

        // Row 66 (D66 = C55)
        const d66Cell = XLSX.utils.encode_cell({ r: row66, c: 3 });
        ws[d66Cell] = {
            t: 'n',
            f: `=C55`
        };

        // Row 67 (D67 = D65 + D66)
        const d67Cell = XLSX.utils.encode_cell({ r: row67, c: 3 });
        ws[d67Cell] = {
            t: 'n',
            f: `=D${row65+1}+D${row66+1}`
        };

        // Row 69 (D69 = D63 - D65)
        const d69Cell = XLSX.utils.encode_cell({ r: row69, c: 3 });
        ws[d69Cell] = {
            t: 'n',
            f: `=D${row63+1}-D${row65+1}`
        };

        // Row 70 (D70 = D69 - D66)
        const d70Cell = XLSX.utils.encode_cell({ r: row70, c: 3 });
        ws[d70Cell] = {
            t: 'n',
            f: `=D${row69+1}-D${row66+1}`
        };

        // Row 69 (E69 = (D69/D61)*100)
        const e69Cell = XLSX.utils.encode_cell({ r: row69, c: 4 });
        ws[e69Cell] = {
            t: 'n',
            f: `=(D${row69+1}/D${row61+1})*100`
        };

        // Row 70 (E70 = (D70/D61)*100)
        const e70Cell = XLSX.utils.encode_cell({ r: row70, c: 4 });
        ws[e70Cell] = {
            t: 'n',
            f: `=(D${row70+1}/D${row61+1})*100`
        };

        // Row 65 (H65 = H57 - H55)
        const h65Cell = XLSX.utils.encode_cell({ r: row65, c: 7 });
        ws[h65Cell] = {
            t: 'n',
            f: `=H${totalRow+1}-H${totalRow-1}`
        };
        
        // Row 66 (H66 = H55)
        const h66Cell = XLSX.utils.encode_cell({ r: row66, c: 7 });
        ws[h66Cell] = {
            t: 'n',
            f: `=H${totalRow-1}`
        };

        // Row 67 (H67 = H65 + H66)
        const h67Cell = XLSX.utils.encode_cell({ r: row67, c: 7 });
        ws[h67Cell] = {
            t: 'n',
            f: `=H${row65+1}+H${row66+1}`
        };

        // Row 69 (H69 = H63 - H65 - D65)
        const h69Cell = XLSX.utils.encode_cell({ r: row69, c: 7 });
        ws[h69Cell] = {
            t: 'n',
            f: `=H${row63+1}-H${row65+1}-D${row65+1}`
        };

        // Row 69 (I69 = (H69/H61)*100)
        const i69Cell = XLSX.utils.encode_cell({ r: row69, c: 8 });
        ws[i69Cell] = {
            t: 'n',
            f: `=(H${row69+1}/H${row61+1})*100`
        };

        // Row 70 (I70 = (H70/H61)*100)
        const i70Cell = XLSX.utils.encode_cell({ r: row70, c: 8 });
        ws[i70Cell] = {
            t: 'n',
            f: `=(H${row70+1}/H${row61+1})*100`
        };

        // Row 71 (H71 = AA4) - from costing sheet
        const h71Cell = XLSX.utils.encode_cell({ r: row71, c: 7 });
        ws[h71Cell] = {
            t: 'n',
            v: aa4
        };

        // Row 72 (H72 = AA6) - from costing sheet
        const h72Cell = XLSX.utils.encode_cell({ r: row72, c: 7 });
        ws[h72Cell] = {
            t: 'n',
            v: aa6
        };

        // Row 71 (I71 = (H71/H63)*100)
        const i71Cell = XLSX.utils.encode_cell({ r: row71, c: 8 });
        ws[i71Cell] = {
            t: 'n',
            f: `=(H${row71+1}/H${row63+1})*100`
        };
        
        // Row 70 (H70 = H69 - H66 - D66)
        const h70Cell = XLSX.utils.encode_cell({ r: row70, c: 7 });
        ws[h70Cell] = {
            t: 'n',
            f: `=H${row69+1}-H${row66+1}-D${row66+1}`
        };

        // Row 72 (I72 = (H72/H63)*100)
        const i72Cell = XLSX.utils.encode_cell({ r: row72, c: 8 });
        ws[i72Cell] = {
            t: 'n',
            f: `=(H${row72+1}/H${row63+1})*100`
        };
        
        // Set column widths for better readability
        ws['!cols'] = [
            { wch: 35 }, // A - Description column
            { wch: 15 }, // B - Cost Considered
            { wch: 15 }, // C - Actual
            { wch: 15 }, // D - Difference
            { wch: 12 }, // E - Remark
            { wch: 12 }, // F - % cost Used
            { wch: 12 }, // G - Job Completion (user filled)
            { wch: 15 }, // H - More Cost Required
            { wch: 15 }  // I - Saving
        ];
        
        // Apply professional light theme colors to the Excel file
        for (let R = 0; R < data.length; R++) {
            for (let C = 0; C < 9; C++) {
                const cellRef = XLSX.utils.encode_cell({ r: R, c: C });
                if (!ws[cellRef]) {
                    ws[cellRef] = { t: 's', v: '' };
                }
                
                // Initialize style object
                ws[cellRef].s = ws[cellRef].s || {};
                ws[cellRef].s.font = ws[cellRef].s.font || { name: 'Arial', sz: 10, color: { rgb: '333333' } };
                ws[cellRef].s.alignment = ws[cellRef].s.alignment || { vertical: 'center', horizontal: 'left' };
                
                // Default borders for all cells (light grey)
                ws[cellRef].s.border = {
                    top: { style: 'thin', color: { rgb: 'DDDDDD' } },
                    bottom: { style: 'thin', color: { rgb: 'DDDDDD' } },
                    left: { style: 'thin', color: { rgb: 'DDDDDD' } },
                    right: { style: 'thin', color: { rgb: 'DDDDDD' } }
                };
                
                // SECTION 1: Main Headers (Project Info, Technical Details, etc.)
                if (R === 0 || R === 5 || R === 12 || R === 21 || R === summaryStart) {
                    ws[cellRef].s.font.bold = true;
                    ws[cellRef].s.font.color = { rgb: '1E3A5F' }; // Dark blue
                    ws[cellRef].s.font.sz = 11;
                    ws[cellRef].s.fill = { fgColor: { rgb: 'E8F0FE' } }; // Light blue background
                }
                
                // SECTION 2: Column Headers (Costing Details table headers)
                if (R === 23) {
                    ws[cellRef].s.font.bold = true;
                    ws[cellRef].s.font.color = { rgb: 'FFFFFF' };
                    ws[cellRef].s.fill = { fgColor: { rgb: '2C5F8A' } }; // Medium blue background
                    ws[cellRef].s.alignment.horizontal = 'center';
                }
                
                // SECTION 3: Item rows (Rows 26 to last data row) - ALL ITEMS IN ONE TABLE
                if (R >= 25 && R <= lastDataRow) {
                    if (C === 0) { // Column A - item numbers and descriptions
                        ws[cellRef].s.font.bold = true;
                        ws[cellRef].s.font.color = { rgb: '1E3A5F' }; // Dark blue
                        ws[cellRef].s.fill = { fgColor: { rgb: 'F5F9FF' } }; // Very light blue
                        ws[cellRef].s.alignment.horizontal = 'left';
                    } else if (C >= 1 && C <= 8) { // Columns B-I - data cells
                        ws[cellRef].s.fill = { fgColor: { rgb: 'FFF9E6' } }; // Light cream/yellow for entry cells
                        
                        // Center alignment for numeric columns
                        ws[cellRef].s.alignment.horizontal = 'center';
                    }
                    
                    // Alternating row colors for better readability
                    if (R % 2 === 0) {
                        ws[cellRef].s.fill = ws[cellRef].s.fill || { fgColor: { rgb: 'FFFFFF' } }; // White for even rows
                    } else {
                        ws[cellRef].s.fill = ws[cellRef].s.fill || { fgColor: { rgb: 'F5F5F5' } }; // Light grey for odd rows
                    }
                }
                
                // SECTION 4: Blank separator row before TOTAL
                if (R === blankRowIndex) {
                    // Just keep default styling
                }
                
                // SECTION 5: TOTAL row
                if (R === totalRow) {
                    ws[cellRef].s.font.bold = true;
                    ws[cellRef].s.font.color = { rgb: '1E3A5F' }; // Dark blue
                    ws[cellRef].s.fill = { fgColor: { rgb: 'E8F0FE' } }; // Light blue
                    
                    // Add top border to separate from data
                    ws[cellRef].s.border.top = { style: 'medium', color: { rgb: '1E3A5F' } };
                    ws[cellRef].s.border.bottom = { style: 'medium', color: { rgb: '1E3A5F' } };
                }
                
                // SECTION 6: Project Summary section - with separate borders for each table
                if (R >= summaryStart && R <= summaryStart + 13) {
                    
                    // Create separate borders for Project Summary table (columns 0-3)
                    if (C >= 0 && C <= 3) {
                        // Thicker border around the entire Project Summary table
                        if (R === summaryStart) {
                            ws[cellRef].s.border.top = { style: 'medium', color: { rgb: '1E3A5F' } };
                        }
                        if (R === summaryStart + 13) {
                            ws[cellRef].s.border.bottom = { style: 'medium', color: { rgb: '1E3A5F' } };
                        }
                        if (C === 0) {
                            ws[cellRef].s.border.left = { style: 'medium', color: { rgb: '1E3A5F' } };
                        }
                        if (C === 3) {
                            ws[cellRef].s.border.right = { style: 'medium', color: { rgb: '1E3A5F' } };
                        }
                    }
                    
                    // Create separate borders for Cost Projections table (columns 5-8)
                    if (C >= 5 && C <= 8) {
                        // Thicker border around the entire Cost Projections table
                        if (R === summaryStart) {
                            ws[cellRef].s.border.top = { style: 'medium', color: { rgb: '1E3A5F' } };
                        }
                        if (R === summaryStart + 13) {
                            ws[cellRef].s.border.bottom = { style: 'medium', color: { rgb: '1E3A5F' } };
                        }
                        if (C === 5) {
                            ws[cellRef].s.border.left = { style: 'medium', color: { rgb: '1E3A5F' } };
                        }
                        if (C === 8) {
                            ws[cellRef].s.border.right = { style: 'medium', color: { rgb: '1E3A5F' } };
                        }
                    }
                    
                    // Price columns styling
                    if (C === 3 || C === 7) { // Price columns
                        ws[cellRef].s.fill = { fgColor: { rgb: 'FFF9E6' } }; // Light cream
                        ws[cellRef].s.alignment.horizontal = 'right';
                    }
                    
                    // Sub-headers in Project Summary
                    if (R === summaryStart || R === summaryStart + 1) {
                        ws[cellRef].s.font.bold = true;
                        ws[cellRef].s.font.color = { rgb: '1E3A5F' };
                        ws[cellRef].s.fill = { fgColor: { rgb: 'E8F0FE' } };
                    }
                    
                    // Highlight cells with AA values
                    if ((R === summaryStart + 2 && C === 3) || (R === summaryStart + 2 && C === 7) || 
                        (R === summaryStart + 10 && C === 7) || (R === summaryStart + 11 && C === 7) ||
                        (R === summaryStart + 12 && C === 7) || (R === summaryStart + 13 && C === 7)) {
                        ws[cellRef].s.font.bold = true;
                        ws[cellRef].s.font.color = { rgb: '2C5F8A' };
                    }
                }
                
                // SECTION 7: Special formatting for USD/EURO conversion cells
                if ((R === 2 && C === 6) || (R === 6 && C === 6)) {
                    ws[cellRef].s.font.bold = true;
                    ws[cellRef].s.font.color = { rgb: '2C5F8A' };
                }
                
                // SECTION 8: Red text for ALERT in Remark column (Column E)
                if (R >= 25 && R <= lastDataRow && C === 4) { // Remark column for all item rows
                    // Set font color to red for ALERT text
                    ws[cellRef].s.font.color = { rgb: 'FF0000' }; // Red
                }
            }
        }
        
        // ============= DARK BLUE BORDERS AROUND SECTIONS =============

        // 1. Dark blue border around PROJECT section (rows 0-4, cols 0-8)
        for (let R = 0; R <= 4; R++) {
            for (let C = 0; C <= 8; C++) {
                const cellRef = XLSX.utils.encode_cell({ r: R, c: C });
                if (ws[cellRef]) {
                    if (!ws[cellRef].s) ws[cellRef].s = {};
                    if (!ws[cellRef].s.border) ws[cellRef].s.border = {};
                    
                    if (R === 0) ws[cellRef].s.border.top = { style: 'medium', color: { rgb: '1E3A5F' } };
                    if (R === 4) ws[cellRef].s.border.bottom = { style: 'medium', color: { rgb: '1E3A5F' } };
                    if (C === 0) ws[cellRef].s.border.left = { style: 'medium', color: { rgb: '1E3A5F' } };
                    if (C === 8) ws[cellRef].s.border.right = { style: 'medium', color: { rgb: '1E3A5F' } };
                }
            }
        }

        // 2. Dark blue border around Technical Details section (rows 5-11, cols 0-8)
        for (let R = 5; R <= 11; R++) {
            for (let C = 0; C <= 8; C++) {
                const cellRef = XLSX.utils.encode_cell({ r: R, c: C });
                if (ws[cellRef]) {
                    if (!ws[cellRef].s) ws[cellRef].s = {};
                    if (!ws[cellRef].s.border) ws[cellRef].s.border = {};
                    
                    if (R === 5) ws[cellRef].s.border.top = { style: 'medium', color: { rgb: '1E3A5F' } };
                    if (R === 11) ws[cellRef].s.border.bottom = { style: 'medium', color: { rgb: '1E3A5F' } };
                    if (C === 0) ws[cellRef].s.border.left = { style: 'medium', color: { rgb: '1E3A5F' } };
                    if (C === 8) ws[cellRef].s.border.right = { style: 'medium', color: { rgb: '1E3A5F' } };
                }
            }
        }

        // 3. Dark blue border around Important Dates section (rows 12-20, cols 0-8)
        for (let R = 12; R <= 20; R++) {
            for (let C = 0; C <= 8; C++) {
                const cellRef = XLSX.utils.encode_cell({ r: R, c: C });
                if (ws[cellRef]) {
                    if (!ws[cellRef].s) ws[cellRef].s = {};
                    if (!ws[cellRef].s.border) ws[cellRef].s.border = {};
                    
                    if (R === 12) ws[cellRef].s.border.top = { style: 'medium', color: { rgb: '1E3A5F' } };
                    if (R === 20) ws[cellRef].s.border.bottom = { style: 'medium', color: { rgb: '1E3A5F' } };
                    if (C === 0) ws[cellRef].s.border.left = { style: 'medium', color: { rgb: '1E3A5F' } };
                    if (C === 8) ws[cellRef].s.border.right = { style: 'medium', color: { rgb: '1E3A5F' } };
                }
            }
        }

        // 4. Dark blue border around USD Conversion rates (rows 2-4, cols 6-8)
        for (let R = 2; R <= 4; R++) {
            for (let C = 6; C <= 8; C++) {
                const cellRef = XLSX.utils.encode_cell({ r: R, c: C });
                if (ws[cellRef]) {
                    if (!ws[cellRef].s) ws[cellRef].s = {};
                    if (!ws[cellRef].s.border) ws[cellRef].s.border = {};
                    
                    if (R === 2) ws[cellRef].s.border.top = { style: 'medium', color: { rgb: '1E3A5F' } };
                    if (R === 4) ws[cellRef].s.border.bottom = { style: 'medium', color: { rgb: '1E3A5F' } };
                    if (C === 6) ws[cellRef].s.border.left = { style: 'medium', color: { rgb: '1E3A5F' } };
                    if (C === 8) ws[cellRef].s.border.right = { style: 'medium', color: { rgb: '1E3A5F' } };
                }
            }
        }

        // 5. Dark blue border around EURO Conversion rates (rows 6-8, cols 6-8)
        for (let R = 6; R <= 8; R++) {
            for (let C = 6; C <= 8; C++) {
                const cellRef = XLSX.utils.encode_cell({ r: R, c: C });
                if (ws[cellRef]) {
                    if (!ws[cellRef].s) ws[cellRef].s = {};
                    if (!ws[cellRef].s.border) ws[cellRef].s.border = {};
                    
                    if (R === 6) ws[cellRef].s.border.top = { style: 'medium', color: { rgb: '1E3A5F' } };
                    if (R === 8) ws[cellRef].s.border.bottom = { style: 'medium', color: { rgb: '1E3A5F' } };
                    if (C === 6) ws[cellRef].s.border.left = { style: 'medium', color: { rgb: '1E3A5F' } };
                    if (C === 8) ws[cellRef].s.border.right = { style: 'medium', color: { rgb: '1E3A5F' } };
                }
            }
        }

        // 6. Dark blue border around Costing Details section (rows 21 to totalRow, cols 0-8)
        for (let R = 21; R <= totalRow; R++) {
            for (let C = 0; C <= 8; C++) {
                const cellRef = XLSX.utils.encode_cell({ r: R, c: C });
                if (ws[cellRef]) {
                    if (!ws[cellRef].s) ws[cellRef].s = {};
                    if (!ws[cellRef].s.border) ws[cellRef].s.border = {};
                    
                    if (R === 21) ws[cellRef].s.border.top = { style: 'medium', color: { rgb: '1E3A5F' } };
                    if (R === totalRow) ws[cellRef].s.border.bottom = { style: 'medium', color: { rgb: '1E3A5F' } };
                    if (C === 0) ws[cellRef].s.border.left = { style: 'medium', color: { rgb: '1E3A5F' } };
                    if (C === 8) ws[cellRef].s.border.right = { style: 'medium', color: { rgb: '1E3A5F' } };
                }
            }
        }

        // Note: Project Summary borders are now handled in SECTION 6 with separate borders for each table
        
        // Create workbook
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, 'Costing Report');
        
        // Download the file
        XLSX.writeFile(wb, 'Costing_Report.xlsx');
        
        showStatus('✅ Report downloaded successfully!', 'success');
        
    } catch (err) {
        showStatus('Error: ' + err.message, 'error');
        console.error(err);
    }
});