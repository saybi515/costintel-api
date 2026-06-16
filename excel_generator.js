import ExcelJS from 'exceljs';

export async function generateExcelBuffer(productData, costData) {
    const workbook = new ExcelJS.Workbook();
    workbook.creator = 'Cost Intel App';
    const sheet = workbook.addWorksheet('DDP Cost Model', {
        properties: { tabColor: { argb: 'FF1B5EB2' } }
    });

    sheet.columns = [
        { header: 'Cost Component', key: 'component', width: 30 },
        { header: 'Logic / Driver', key: 'logic', width: 40 },
        { header: 'Value ($)', key: 'value', width: 15, style: { numFmt: '"$"#,##0.00' } }
    ];

    sheet.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
    sheet.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1B5EB2' } };

    // CostData is expected to be parsed JSON from LLM:
    // { materialCost: 12.50, laborCost: 4.20, freightCost: 1.10, tariffRate: 0.25 }

    sheet.addRow({ component: 'Raw Materials', logic: 'Market Index Input', value: costData.materialCost });
    sheet.addRow({ component: 'Manufacturing & Labor', logic: 'Hourly Rate * Cycle Time', value: costData.laborCost });

    const exWorksRow = sheet.addRow({ 
        component: 'Total Ex-Works', 
        logic: 'Sum(Materials, Labor)', 
        value: { formula: 'SUM(C2:C3)' } 
    });
    exWorksRow.font = { bold: true };

    sheet.addRow({ component: 'Logistics / Freight', logic: 'Allocated per unit', value: costData.freightCost });

    const dutyRow = sheet.addRow({
        component: 'Duties & Tariffs',
        logic: `Ex-Works * ${(costData.tariffRate * 100)}%`,
        value: { formula: `C4*${costData.tariffRate}` }
    });
    dutyRow.font = { color: { argb: 'FFE65100' } };

    const totalRow = sheet.addRow({
        component: 'Total Landed Cost (DDP)',
        logic: 'Ex-Works + Freight + Duties',
        value: { formula: 'C4+C5+C6' }
    });
    totalRow.font = { bold: true, size: 14, color: { argb: 'FF2E7D32' } };

    // Return buffer instead of writing to file so Express can send it
    return await workbook.xlsx.writeBuffer();
}
