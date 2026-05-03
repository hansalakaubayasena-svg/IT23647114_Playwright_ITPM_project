# IT3040 – ITPM Assignment 1: Option 1

## Transliteration Accuracy Testing (Singlish to Sinhala)

This project contains automation scripts to test the accuracy of the Singlish to Sinhala transliteration application at [Pixels Suite Chat Translator](https://www.pixelssuite.com/chat-translator).

### Prerequisites
- Python 3.11 or higher
- Google Chrome browser (or Playwright will install Chromium)

### Installation
1. Clone the repository:
   ```bash
   git clone https://github.com/hansalakaubayasena-svg/IT23647114_Playwright_ITPM_project.git
   cd test_automation
   ```
2. Install dependencies:
   ```bash
   pip install playwright openpyxl
   python -m playwright install chromium
   ```

### Execution
To run the test automation and record results in the Excel file:
```bash
python test_automation.py --excel "Assignment 1 - Test cases.xlsx" --url "https://www.pixelssuite.com/chat-translator" --wait-ms 5000 --type-delay-ms 80 --save-every 1
```

### Files
- `Assignment 1 - Test cases.xlsx`: The completed Excel file with 50 test cases.
- `test_automation.py`: The Playwright script for automation.
- `README.md`: This instruction file.

### Test Case Categories
The test cases cover all 24 categories specified in the assignment document, including:
1. Question forms
2. Command forms
3. Greetings
...
24. Inputs Containing Emojis

### Author
Registration Number: IT23647114
