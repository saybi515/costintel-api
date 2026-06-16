import express from 'express';
import cors from 'cors';
import { fetchCostAssumptions } from './llm_service.js';
import { generateExcelBuffer } from './excel_generator.js';

const app = express();
const corsOptions = {
  // This tells the backend to accept requests from the FRONTEND_URL variable (used in production), 
  // or fallback to localhost:5173 (used when testing on your own laptop).
  origin: process.env.FRONTEND_URL || 'http://localhost:5173',
  optionsSuccessStatus: 200
};
app.use(cors(corsOptions));app.use(express.json());

app.post('/api/generate-model', async (req, res) => {
    try {
        const { productName, prompt, model } = req.body;

        console.log(`Generating model for: ${productName} via ${model}`);

        // 1. Call Anthropic API to get structured JSON cost data
        const costData = await fetchCostAssumptions(prompt, model);
        console.log('LLM returned:', costData);

        // 2. Convert LLM JSON to formula-driven Excel using ExcelJS
        const excelBuffer = await generateExcelBuffer({ name: productName }, costData);

        // 3. Send file back to frontend
        res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        res.setHeader('Content-Disposition', `attachment; filename="CostIntel_${productName.replace(/\s+/g, '_')}_Model.xlsx"`);
        res.send(excelBuffer);

    } catch (error) {
        console.error(error);
        res.status(500).json({ error: error.message });
    }
});

const PORT = process.env.PORT || 3001;
app.listen(PORT, () => {
    console.log(`Cost Intel Backend running on http://localhost:${PORT}`);
});
