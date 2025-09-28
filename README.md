# SBPI Industry Log

A Python-based desktop application for managing industry transactions with GST calculations.

## Features

- Separate entry forms for In and Out transactions
- GST calculation with CGST, SGST, and IGST support
- Daily transaction summaries
- Analytics dashboard with graphs and trends
- Data export functionality with custom date ranges
- Real-time transaction tracking

## Requirements

- Python 3.9+
- Required packages:
  - pandas
  - openpyxl
  - Pillow (PIL)
  - matplotlib
  - tkinter (usually comes with Python)

## Installation

1. Clone the repository:
```bash
git clone https://github.com/yourusername/sbpi-industry-log.git
```

2. Install required packages:
```bash
pip install pandas openpyxl Pillow matplotlib
```

3. Run the application:
```bash
python main.py
```

## Usage

1. **Entry Forms**: Use the "Entry (In)" and "Entry (Out)" tabs to record transactions
2. **View Data**: Use the "View" tab to see transaction history and export data
3. **Analytics**: Check the "Summary" tab for graphs and financial analysis

## Configuration

- Place your logo at `C:\Users\H606222\Downloads\LOG.jpeg`
- Data is stored in `industry_log.xlsx` in the application directory

## License

MIT License