import Anthropic from '@anthropic-ai/sdk';
import dotenv from 'dotenv';
dotenv.config();

const anthropic = new Anthropic({
  apiKey: process.env.ANTHROPIC_API_KEY,
});

export async function fetchCostAssumptions(promptText, modelString = 'claude-3-5-sonnet-20240620') {
    const systemPrompt = `You are a procurement should-cost engineering AI. 
Analyze the provided product specifications and sourcing scope. 
You MUST respond with valid JSON ONLY. No markdown formatting, no explanation.
Format:
{
  "materialCost": number,
  "laborCost": number,
  "freightCost": number,
  "tariffRate": number (as decimal, e.g., 0.25)
}`;

    try {
        const response = await anthropic.messages.create({
            model: modelString,
            max_tokens: 1024,
            system: systemPrompt,
            messages: [
                { role: 'user', content: promptText }
            ]
        });

        const jsonString = response.content[0].text;
        return JSON.parse(jsonString);
    } catch (error) {
        console.error("LLM API Error:", error);
        throw new Error("Failed to generate cost assumptions from LLM.");
    }
}
