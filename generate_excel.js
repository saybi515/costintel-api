import ExcelJS from 'exceljs';
import fs from 'fs';

async function buildShouldCostModel(productData) {
    console.log("Initializing Excel Workbook...");
    const workbook = new ExcelJS.Workbook();
    workbook.creator = 'Cost Intel App';
    workbook.created = new Date();

    const sheet = workbook.addWorksheet('DDP Cost Model', {
        properties: { tabColor: { argb: 'FF1B5EB2' } }
    });

    // Formatting: Define columns
    sheet.columns = [
        { header: 'Cost Component', key: 'component', width: 30 },
        { header: 'Logic / Driver', key: 'logic', width: 40 },
        { header: 'Value ($)', key: 'value', width: 15, style: { numFmt: '"$"#,##0.00' } }
    ];

    // Header Row Styling
    sheet.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
    sheet.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1B5EB2' } };

    // Input values (These would normally be passed dynamically from LLM JSON output)
    const rawMaterialInput = 12.50;
    const laborInput = 4.20;
    const tariffRate = 0.25; // 25% Section 301 tariff

    // Add Data Rows
    sheet.addRow({ component: 'Raw Materials', logic: 'Market Index Input', value: rawMaterialInput });
    sheet.addRow({ component: 'Manufacturing & Labor', logic: 'Hourly Rate * Cycle Time', value: laborInput });

    // Formula Row: Total Ex-Works
    const exWorksRow = sheet.addRow({ 
        component: 'Total Ex-Works', 
        logic: 'Sum(Materials, Labor)', 
        value: { formula: 'SUM(C2:C3)' } 
    });
    exWorksRow.font = { bold: true };

    // Add Logistics and Duties
    sheet.addRow({ component: 'Ocean Freight FCL', logic: 'Allocated per unit', value: 1.10 });

    // Formula Row: Tariffs (Based on Ex-Works * Rate)
    const dutyRow = sheet.addRow({
        component: 'Duties & Tariffs (Section 301)',
        logic: `Ex-Works * ${(tariffRate * 100)}%`,
        value: { formula: `C4*${tariffRate}` }
    });
    dutyRow.font = { color: { argb: 'FFE65100' } }; // Warning Orange/Red

    // Formula Row: Landed DDP Cost
    const totalRow = sheet.addRow({
        component: 'Total Landed Cost (DDP)',
        logic: 'Ex-Works + Freight + Duties',
        value: { formula: 'C4+C5+C6' }
    });
    totalRow.font = { bold: true, size: 14, color: { argb: 'FF2E7D32' } }; // Accent Green

    // Save File
    const filename = `CostIntel_${productData.name || 'Product'}_${new Date().toISOString().split('T')[0]}.xlsx`;
    await workbook.xlsx.writeFile(filename);
    console.log(`Excel file successfully generated with live formulas: ${filename}`);
}

// Execute dummy run
buildShouldCostModel({ name: 'Coil_Roofing_Nails' });
