require('dotenv').config();
const fs = require('fs');
const path = require('path');
const { GoogleGenerativeAI } = require('@google/generative-ai');
const puppeteer = require('puppeteer');
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, BorderStyle, HeadingLevel, AlignmentType, WidthType } = require('docx');
const marked = require('marked');

// --- Configuration ---
const API_KEY = process.env.GEMINI_API_KEY;
const MODEL_NAME = process.env.GEMINI_MODEL || 'gemini-2.0-flash-exp';
const INPUT_FILE = 'questions.txt'; // Fallback to java.txt if extracted file missing
const OUTPUT_FILE_TXT = 'answers.txt';
const OUTPUT_FILE_PDF = 'answers.pdf';
const OUTPUT_FILE_DOCX = 'answers.docx';
const BATCH_SIZE = 5;
const MAX_RETRIES = 10;
const RETRY_DELAY_BASE = 2000;

// --- Validation ---
if (!API_KEY) {
    console.error('Error: GEMINI_API_KEY is not set in .env file.');
    process.exit(1);
}

const genAI = new GoogleGenerativeAI(API_KEY);
const model = genAI.getGenerativeModel({ model: MODEL_NAME });

// --- Helper Functions ---

const sleep = (ms) => new Promise(resolve => setTimeout(resolve, ms));

function readAssignmentFile() {
    // Try extracted file first, then fallback
    const extractedPath = path.join(__dirname, 'java_questions_extracted.txt');
    if (fs.existsSync(extractedPath)) return fs.readFileSync(extractedPath, 'utf-8');

    const fallbackPath = path.join(__dirname, INPUT_FILE);
    if (!fs.existsSync(fallbackPath)) {
        throw new Error(`Input file "${INPUT_FILE}" not found.`);
    }
    return fs.readFileSync(fallbackPath, 'utf-8');
}

/**
 * Parses text into individual questions using regex.
 * Assumes questions start with numbers like "1.", "2.", etc.
 */
function parseQuestions(text) {
    // Regex looks for:
    // (Start of line OR newline) + (Number + dot) + (Content) 
    // ...until... (Next Number + dot OR End of string)
    const regex = /(?:^|\n)(\d+\..*?)(?=\n\d+\.|$)/gs;
    const matches = text.match(regex);

    if (!matches) {
        // Fallback: if no numbered list found, treat whole text as one chunk
        console.warn('Warning: No numbered questions detected. Treating file as single chunk.');
        return [text.trim()];
    }

    return matches.map(q => q.trim());
}

/**
 * Strips Markdown characters for clean text output (TXT).
 */
function cleanMarkdown(text) {
    return text
        .replace(/\*\*(.*?)\*\*/g, '$1')
        .replace(/\*(.*?)\*/g, '$1')
        .replace(/__(.*?)__/g, '$1')
        .replace(/`(.*?)`/g, '$1')
        .replace(/^[\s\t]*\*[\s\t]+/gm, '- ')
        .replace(/^#+\s/gm, '')
        .replace(/\n\n+/g, '\n\n');
}

// --- DOCX Generation Helpers ---

function parseInline(text) {
    // Simple inline parser for bold and italic
    // Splits text into TextRun objects
    const parts = [];
    let currentText = '';
    // Simple inline parser for bold, italic, and inline code
    if (!text) return [];

    // Split by bold (**...**), italic (*...*), and code (`...`)
    // Note: This regex is basic and might need tuning for complex nested styles
    const tokens = text.split(/(\*\*.*?\*\*|\*.*?\*|`.*?`)/g);

    return tokens.map(token => {
        if (token.startsWith('**') && token.endsWith('**')) {
            return new TextRun({ text: token.slice(2, -2), bold: true });
        } else if (token.startsWith('*') && token.endsWith('*') && token.length > 2) {
            return new TextRun({ text: token.slice(1, -1), italics: true });
        } else if (token.startsWith('`') && token.endsWith('`')) {
            return new TextRun({ text: token.slice(1, -1), font: 'Courier New', color: '333333' });
        } else {
            return new TextRun({ text: token });
        }
    });
}

function processTokens(tokens, level = 0) {
    const children = [];

    tokens.forEach(token => {
        if (token.type === 'heading') {
            const levels = [HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3, HeadingLevel.HEADING_4, HeadingLevel.HEADING_5, HeadingLevel.HEADING_6];
            children.push(new Paragraph({
                children: parseInline(token.text),
                heading: levels[token.depth - 1] || HeadingLevel.HEADING_1,
                spacing: { before: 200, after: 100 }
            }));
        }
        else if (token.type === 'paragraph') {
            children.push(new Paragraph({
                children: parseInline(token.text),
                spacing: { after: 100 }
            }));
        }
        else if (token.type === 'list') {
            token.items.forEach(item => {
                if (item.tokens && item.tokens.length > 0) {
                    item.tokens.forEach(subToken => {
                        if (subToken.type === 'paragraph') {
                            children.push(new Paragraph({
                                children: parseInline(subToken.text),
                                bullet: { level: level }
                            }));
                        } else if (subToken.type === 'list') {
                            children.push(...processTokens([subToken], level + 1));
                        } else if (subToken.type === 'code') {
                            const lines = subToken.text.split('\n');
                            const isOutput = subToken.text.includes('Process exited after');
                            lines.forEach(line => {
                                children.push(new Paragraph({
                                    children: [new TextRun({ text: String(line), font: 'Courier New', size: 20 })],
                                    indent: { left: 720 * (level + 1) },
                                    ...(isOutput ? { shading: { fill: 'F5F5F5' } } : {})
                                }));
                            });
                        } else if (subToken.type === 'text') {
                            children.push(new Paragraph({
                                children: parseInline(subToken.text),
                                bullet: { level: level }
                            }));
                        }
                    });
                } else {
                    children.push(new Paragraph({
                        children: parseInline(item.text),
                        bullet: { level: level }
                    }));
                }
            });
        }
        else if (token.type === 'code') {
            const lines = token.text.split('\n');
            // Check if this is the "Output" block based on the footer
            const isOutput = token.text.includes('Process exited after');

            lines.forEach(line => {
                children.push(new Paragraph({
                    children: [new TextRun({ text: String(line), font: 'Courier New', size: 20 })],
                    ...(isOutput ? { shading: { fill: 'F5F5F5' } } : {})
                }));
            });
        }
        else if (token.type === 'table') {
            const rows = [
                new TableRow({
                    children: token.header.map(cell => new TableCell({
                        children: [new Paragraph({ text: cell.text, bold: true })],
                        shading: { fill: 'DDDDDD' }
                    }))
                }),
                ...token.rows.map(row => new TableRow({
                    children: row.map(cell => new TableCell({
                        children: [new Paragraph({ text: cell.text })]
                    }))
                }))
            ];
            children.push(new Table({
                rows: rows,
                width: { size: 100, type: WidthType.PERCENTAGE }
            }));
            children.push(new Paragraph({ text: '' }));
        }
    });

    return children;
}

async function createDocx(text, outputPath) {
    console.log(`Generating DOCX: ${outputPath}...`);
    const tokens = marked.lexer(text);
    const doc = new Document({
        sections: [{
            properties: {},
            children: processTokens(tokens)
        }]
    });
    const buffer = await Packer.toBuffer(doc);
    fs.writeFileSync(outputPath, buffer);
}

// --- PDF Generation (Puppeteer) ---

async function createPDF(markdownText, outputPath) {
    console.log(`Generating PDF: ${outputPath}...`);

    // Configure marked to use custom renderer for code blocks
    const renderer = new marked.Renderer();
    renderer.code = (token) => {
        const text = token.text || token;
        const codeStr = String(text || '');
        const escapedCode = codeStr
            .replace(/&/g, "&amp;")
            .replace(/</g, "&lt;")
            .replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;")
            .replace(/'/g, "&#039;");
        const isOutput = codeStr.includes('Process exited after');
        const className = isOutput ? 'output-block' : 'code-block';
        return `<pre class="${className}"><code>${escapedCode}</code></pre>`;
    };

    // Convert Markdown to HTML using the custom renderer
    const htmlContent = marked.parse(markdownText, { renderer: renderer });

    const fullHtml = `
    <!DOCTYPE html>
    <html>
    <head>
        <style>
            body { font-family: 'Helvetica', 'Arial', sans-serif; line-height: 1.6; padding: 40px; }
            h1, h2, h3 { color: #333; }
            code { padding: 2px 5px; border-radius: 3px; font-family: 'Courier New', monospace; }
            
            /* Output Block - Gray Background */
            .output-block { background: #f4f4f4; padding: 10px; border-radius: 5px; overflow-x: auto; }
            
            /* Code Block - Transparent Background */
            .code-block { background: transparent; padding: 10px; border-radius: 5px; overflow-x: auto; }
            
            table { border-collapse: collapse; width: 100%; margin: 20px 0; }
            th, td { border: 1px solid #ddd; padding: 8px; text-align: left; }
            th { background-color: #f2f2f2; }
            ul, ol { margin-bottom: 20px; }
            li { margin-bottom: 5px; }
        </style>
    </head>
    <body>
        ${htmlContent}
    </body>
    </html>
    `;

    const browser = await puppeteer.launch({ headless: 'new' });
    const page = await browser.newPage();
    await page.setContent(fullHtml, { waitUntil: 'networkidle0' });
    await page.pdf({
        path: outputPath,
        format: 'A4',
        printBackground: true,
        margin: { top: '20mm', right: '20mm', bottom: '20mm', left: '20mm' }
    });
    await browser.close();
}

async function processBatch(questions, batchIndex, totalBatches) {
    //     const prompt = `
    // You are an expert academic assistant.
    // Answer the following ${questions.length} questions.

    // RULES:
    // 1. Answer EACH question in detail.
    // 2. Maintain the original question number.
    // 3. Format: "**Question Number. Question Text**" followed by the answer.
    // 4. Use clear paragraphs.
    // 5. Use bullet points where appropriate (use * for bullets).
    // 6. Use Markdown tables if data comparison is needed.
    // 7. Use Markdown code blocks for code examples.

    // QUESTIONS:
    // ${questions.join('\n\n')}
    // `;

    //     const prompt = `
    // You are an expert academic assistant.
    // Answer the following ${questions.length} questions.

    // RULES:
    // 1. Answer EACH question briefly and concisely.
    // 2. Maintain the original question number.
    // 3. Format: "**Question Number. Question Text**" followed by the answer.
    // 4. Use clear paragraphs but keep them short.
    // 5. Use bullet points where appropriate (use * for bullets).
    // 6. Use Markdown tables if data comparison is needed.
    // 7. Use Markdown code blocks for code examples.

    // QUESTIONS:
    // ${questions.join('\n\n')}
    // `;

    const prompt = `
You are an expert academic assistant for C++ programming.
Answer the following ${questions.length} questions.

RULES:
1. Answer EACH question briefly.
2. Maintain the original question number.
3. Format: "**Question Number. Question Text**" followed by the answer.
4. **The Code:** Provide the working C++ code as PLAIN TEXT.
   - Do NOT use markdown code blocks.
   - Do NOT use triple backticks (\`\`\`).
   - Just write the code directly with proper indentation.
5. **The Output:**
   - Immediately after the code, place a bold heading: "**Output:**".
   - Below the heading, create a code block showing the program execution.
   - The output MUST end with this specific Dev-C++ footer:
     
     --------------------------------
     Process exited after 0.124 seconds with return value 0
     Press any key to continue . . .

   - Do NOT include compilation commands (like g++) or shell prompts (user@pc).

QUESTIONS:
${questions.join('\n\n')}
`;

    let attempt = 0;
    while (attempt < MAX_RETRIES) {
        try {
            console.log(`Processing Batch ${batchIndex + 1}/${totalBatches} (${questions.length} questions)... (Attempt ${attempt + 1})`);
            const result = await model.generateContent(prompt);
            const response = await result.response;
            return response.text();
        } catch (error) {
            attempt++;
            const isRateLimit = error.message.includes('429') || error.message.includes('Quota exceeded') || error.message.includes('Resource exhausted');

            console.error(`Error processing batch ${batchIndex + 1} (Attempt ${attempt}):`, error.message);

            if (isRateLimit) {
                if (questions.length > 1) {
                    console.log(`Rate limit hit on batch of ${questions.length}. Splitting into smaller batches...`);
                    // Split batch into two halves
                    const mid = Math.ceil(questions.length / 2);
                    const firstHalf = questions.slice(0, mid);
                    const secondHalf = questions.slice(mid);

                    // Recursively process both halves
                    // We pass 'batchIndex' just for logging context, though it's a sub-batch now
                    const result1 = await processBatch(firstHalf, `${batchIndex}.1`, totalBatches);
                    // Small delay between sub-batches to be nice
                    await sleep(1000);
                    const result2 = await processBatch(secondHalf, `${batchIndex}.2`, totalBatches);

                    return result1 + '\n\n' + result2;
                } else {
                    console.log('Rate limit hit on single question. Waiting 60s...');
                    await sleep(60000);
                    // Continue loop to retry this single question
                    continue;
                }
            }

            if (attempt >= MAX_RETRIES) throw error;

            let delay = RETRY_DELAY_BASE * Math.pow(2, attempt - 1);
            await sleep(delay);
        }
    }
}

// --- Main Execution ---

async function main() {
    try {
        console.log('Starting Optimized Gemini Solver...');

        // 1. Read & Parse
        const text = readAssignmentFile();
        const questions = parseQuestions(text);
        console.log(`Found ${questions.length} questions.`);

        // 2. Prepare Batches
        const batches = [];
        for (let i = 0; i < questions.length; i += BATCH_SIZE) {
            batches.push(questions.slice(i, i + BATCH_SIZE));
        }
        console.log(`Created ${batches.length} batches (Size: ${BATCH_SIZE}).`);

        // 3. Process & Incremental Save
        // Clear previous output
        fs.writeFileSync(path.join(__dirname, OUTPUT_FILE_TXT), '', 'utf-8');

        let fullRawOutput = ''; // For PDF and DOCX (keeps markdown)

        for (let i = 0; i < batches.length; i++) {
            const batchOutput = await processBatch(batches[i], i, batches.length);

            // Append Clean Text to TXT file
            const cleanOutput = cleanMarkdown(batchOutput);
            fs.appendFileSync(path.join(__dirname, OUTPUT_FILE_TXT), cleanOutput + '\n\n' + '-'.repeat(40) + '\n\n');

            // Keep Raw for PDF and DOCX
            fullRawOutput += batchOutput + '\n\n';

            // Small pause between batches to be nice to API
            if (i < batches.length - 1) await sleep(2000);
        }

        console.log(`\nAll answers saved to ${OUTPUT_FILE_TXT}`);

        // 4. Generate DOCX
        await createDocx(fullRawOutput, path.join(__dirname, OUTPUT_FILE_DOCX));
        console.log(`DOCX saved to ${OUTPUT_FILE_DOCX}`);

        // 5. Generate PDF
        await createPDF(fullRawOutput, path.join(__dirname, OUTPUT_FILE_PDF));
        console.log(`PDF saved to ${OUTPUT_FILE_PDF}`);

    } catch (error) {
        console.error('Fatal Error:', error.message);
    }
}

main();
