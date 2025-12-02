# Gemini Assignment Solver

A robust Node.js tool that automatically solves assignment questions using Google's Gemini API. It is designed for reliability and high-quality output, generating answers in clean text, formatted DOCX, and professional PDF formats.

## Features

- **Adaptive Batch Sizing**: Smartly handles API rate limits (429 errors) by automatically splitting batches and retrying, ensuring large assignments are processed without interruption.
- **Rich Output Formats**:
    - **`answers.docx`**: Native Word document with proper headings, nested lists, tables, and styled code blocks.
    - **`answers.pdf`**: High-quality PDF generated via Puppeteer, matching the DOCX layout with custom CSS styling.
- **Visual Styling**:
    - **Code Blocks**: Clean, transparent background with no borders for better readability.
    - **Output Blocks**: Distinct gray background for program output (e.g., "Process exited after...").
    - **HTML Escaping**: Correctly renders C++ headers like `<iostream>` in PDF.
- **Robust Error Handling**: Includes exponential backoff and recursive retry logic for network or API failures.
- **Configurable**: Easily switch between Gemini models (e.g., `gemini-2.0-flash-exp`).

## Prerequisites

- Node.js (LTS version recommended)
- A Google Gemini API Key (Get one [here](https://aistudio.google.com/))

## Installation

1.  **Install dependencies**:
    ```bash
    npm install
    ```

2.  **Configure Environment**:
    - Rename `.env.example` to `.env`.
    - Open `.env` and paste your API key:
      ```env
      GEMINI_API_KEY=your_actual_api_key_here
      GEMINI_MODEL=gemini-2.0-flash-exp
      ```

## Usage

1.  **Prepare Input**:
    - Place your assignment questions in a file named `java.txt` (or `java_questions_extracted.txt`) in the project directory.

2.  **Run the Solver**:
    ```bash
    npm start
    ```
    *Or directly:*
    ```bash
    node index.js
    ```

3.  **Get Results**:
    - `answers.txt`: Clean plain text answers.
    - `answers.docx`: Formatted Word document.
    - `answers.pdf`: Professional PDF document.

## Troubleshooting

- **API Rate Limits (429)**: The tool handles this automatically by reducing batch sizes. Just wait for it to finish.
- **`[object Object]` in Output**: This issue (caused by `marked` v17) has been fixed. Ensure you are using the latest code.
- **Missing Headers in PDF**: Issues with `<iostream>` disappearing have been resolved via HTML escaping.
