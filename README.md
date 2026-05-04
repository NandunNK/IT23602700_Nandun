# Assignment 1 - Transliteration Accuracy Testing

This repository contains the automated Playwright script for testing the transliteration accuracy of a Chat-style Singlish to Sinhala converter.

## Prerequisites

- Python 3.10 or higher
- Google Chrome (optional, Playwright installs Chromium by default)

## Installation

1. Open a command prompt or terminal in this repository's root directory.
2. Install the required Python packages:
   ```bash
   pip install -r requirements.txt
   ```
   *Note: If you don't have a `requirements.txt` file, you can install the dependencies directly:*
   ```bash
   pip install playwright openpyxl
   ```
3. Install the Playwright browser binaries:
   ```bash
   playwright install chromium
   ```

## Running the Tests

To execute the test script and automatically populate the Excel file with the results, run the following command in the terminal:

```bash
python test_automation.py --excel "Assignment 1 - Test cases.xlsx" --input-col "Input" --url "https://www.pixelssuite.com/chat-translator" --wait-ms 2000 --type-delay-ms 40 --save-every 5
```

### Expected Outcome
The script will open a Chromium browser instance, navigate to the chat translator site, and input the 50 predefined Singlish test cases one by one. It will compare the generated Sinhala output against the expected outputs, and mark the status as `FAIL` or `PASS` directly in the provided Excel file.
