# LLM Excel Analysis (VBA + DeepSeek)

This project brings the power of Large Language Models (LLMs) directly into Excel using VBA. It allows users to analyze data on any sheet via natural language, automatically invoking tools to read ranges, pivot tables, or entire sheets, and providing insights without leaving the spreadsheet.

## Features

- **Natural Language Analysis**: Ask questions about your data in plain English (or Russian) and get structured insights.
- **Tool Calling (ReAct)**: The agent autonomously decides which VBA tool to use (`GetSheetData`, `GetPivotData`, etc.) based on the user's prompt.
- **Preset System**: Pre-configure roles and contexts for specific sheets in the `preset` tab. No code changes needed to add new sheets.
- **Change Tracking**: The agent tracks changes in the data (snapshots) and notifies the model if the data has been modified since the last query.
- **Multi-turn Dialog**: Maintains conversation history per sheet. Supports follow-up questions and context switching.
- **Typing Effect**: Simulates a streaming response for a better user experience.
- **Export**: Save the chat log to a `.txt` file.

## Prerequisites

- Microsoft Excel (Windows).
- An API key from [DeepSeek](https://platform.deepseek.com/).
- Basic knowledge of VBA (to import modules).

## Installation

1. **Clone the repository** or download the `.xlsb` file.
2. Open the file in Excel. Enable macros.
3. **Import VBA Modules**:
   - Open the VBA editor (`Alt + F11`).
   - Import `JsonConverter.bas` (from the `VBA-JSON` library https://github.com/VBA-tools/VBA-JSON).
   - Import `modDeepSeek.bas` and `modAgent.bas`.
   - In VBA editor, go to the Tools menu → References, and select Microsoft Scripting Runtime.
4. **Configure the API Key**:
   - Go to the `api` sheet.
   - Paste your DeepSeek API key into cell `B1`.
5. **Check the Presets**:
   - Go to the `preset` sheet.
   - Ensure the `DataRange` column (G) matches the data range of your sheets (e.g., `A1:D100`).

## Usage

1. Click the "StartDialog" button (or run the `StartDialog` macro).
2. Select a sheet from the dropdown (e.g., `example1` or `example2`).
3. The `Role`, `Context`, and `Default Question` will load automatically from the `preset` sheet.
4. Type your question (or use the default one) and click **Send**.
5. The agent will analyze the data and return a structured response.

## Project Structure

- **`example1`**: Flat table with sales data (contains typos and missing values for testing).
- **`example2`**: Pivot table with sales by year and month.
- **`api`**: Stores your API key.
- **`preset`**: Contains sheet-specific configurations:
  - `SheetName`: The target sheet.
  - `Description`: Context for the LLM.
  - `ToolType`: `flat` (range) or `pivot` (pivot table).
  - `Role`: System prompt for the LLM.
  - `Short Role`: Displayed in the form.
  - `Default Question`: Pre-filled question.
  - `DataRange`: Range used for snapshot comparison.
- **`history`**: Stores the dialog history. Do not edit manually.

## Example Prompts

- **For `example1` (Data Quality)**: "Find typos in the 'month' and 'product_name' columns. Highlight missing values and suggest how to fix them."
- **For `example2` (Pivot)**: "Analyze the seasonal patterns and year-over-year growth. Which months have the highest sales?"

## License

This project is licensed under the MIT License. See the `LICENSE` file for details.