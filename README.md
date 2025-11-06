# 📊 Excel Report Automation

A beautiful web-based application that automates the complete Excel processing pipeline for Journey and RDS data files. Upload two files, get one comprehensive report with sales and quantity data!

![Python](https://img.shields.io/badge/Python-3.7+-blue.svg)
![Flask](https://img.shields.io/badge/Flask-3.1.2-green.svg)
![License](https://img.shields.io/badge/License-MIT-yellow.svg)

## 🎯 What Does This Do?

This application automates a complex multi-step Excel processing workflow:

1. **Filters Journey data** - Removes rows containing specific keywords (RMM, MAC, CDS, MAG, Zinio)
2. **Creates Journey pivot table** - Aggregates email campaign metrics
3. **Creates RDS pivot table** - Filters campaigns starting with 'ej' and aggregates sales data
4. **Merges both datasets** - Matches campaigns and adds sales/quantity to Journey data
5. **Cleans final output** - Removes rows without campaign matches

**Result:** One clean CSV file with complete campaign performance data including sales and quantity metrics!

## ✨ Features

- 🎨 **Beautiful Modern UI** - Clean, intuitive interface with gradient design
- 🚀 **One-Click Processing** - Upload 2 files, get 1 complete report
- 📊 **Automated Pipeline** - All processing steps run automatically
- 📈 **Real-time Statistics** - See processing results and metrics instantly
- ⬇️ **Instant Download** - Download your processed report immediately
- 🔒 **Secure** - Files are automatically deleted after processing
- 💪 **Robust Error Handling** - Clear error messages if something goes wrong

## 🖼️ Screenshots

### Main Interface
Upload your Journey and RDS files in a clean, modern interface.

### Processing Results
Get detailed statistics about your data processing with one-click download.

## 🚀 Quick Start

### Prerequisites

- Python 3.7 or higher
- pip (Python package manager)

### Installation

1. **Clone the repository**
```bash
git clone https://github.com/preethigowdaB/report_automation.git
cd report_automation
```

2. **Install dependencies**
```bash
pip install -r requirements.txt
```

3. **Run the application**
```bash
python app.py
```

4. **Open in browser**
```
http://localhost:5000
```

## 📖 How to Use

### Step 1: Upload Files
- **Journey File**: Your email campaign data (Excel format, .xlsx or .xls)
- **RDS File**: Your sales/revenue data (CSV or Excel format)

### Step 2: Process
Click the **"Process Files & Generate Report"** button

### Step 3: Download
Download your final report with all data merged and cleaned!

## 📋 Input File Requirements

### Journey File
- **Format**: Excel (.xlsx or .xls)
- **Header Row**: Row 7 (the application handles this automatically)
- **Required Column**: "Email Content Name"
- **Other Columns**: Email Sends, Email Deliveries, Email Unique Opens, Email Unique Clicks, Email Unique Unsubscribes

### RDS File
- **Format**: CSV or Excel (.csv, .xlsx, .xls)
- **Required Columns**: 
  - Campaign (containing campaign codes)
  - Quantity
  - Sales

## 📊 Processing Pipeline

```
Journey File                    RDS File
     ↓                              ↓
Filter Keywords              Filter 'ej' campaigns
     ↓                              ↓
Create Pivot Table          Create Pivot Table
     ↓                              ↓
     └──────────┬───────────────────┘
                ↓
         Merge on Campaign
                ↓
      Remove Empty Campaigns
                ↓
         Final Report.csv
```

## 📁 Project Structure

```
report_automation/
├── app.py                      # Flask application (backend)
├── templates/
│   └── index.html             # Web interface (frontend)
├── requirements.txt           # Python dependencies
├── README.md                  # This file
├── .gitignore                # Git ignore rules
├── uploads/                   # Temporary upload folder (auto-created)
└── outputs/                   # Processed files (auto-created)
```

## 🛠️ Technologies Used

- **Backend**: Flask (Python web framework)
- **Data Processing**: pandas, openpyxl
- **Frontend**: HTML5, CSS3, JavaScript
- **Design**: Modern gradient UI with responsive layout

## 📊 Output Format

The final report is a CSV file containing:

- **Email Content Name** - Original campaign name
- **Campaign** - Matched campaign code
- **Quantity** - Sales quantity from RDS
- **Sales** - Sales amount from RDS
- **Email Sends** - Number of emails sent
- **Email Deliveries** - Number of emails delivered
- **Email Unique Opens** - Unique open count
- **Email Unique Clicks** - Unique click count
- **Email Unique Unsubscribes** - Unsubscribe count

## 🔧 Configuration

### Change Port
Edit `app.py` line 315:
```python
app.run(debug=True, host='0.0.0.0', port=5000)  # Change port here
```

### Change Max File Size
Edit `app.py` line 11:
```python
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB
```

## 🐛 Troubleshooting

### Port Already in Use
```bash
# Windows
netstat -ano | findstr :5000
taskkill /PID <PID> /F

# Linux/Mac
lsof -ti:5000 | xargs kill -9
```

### Module Not Found
```bash
pip install -r requirements.txt
```

### File Permission Error
- Close the file if it's open in Excel
- Make sure you have write permissions in the directory

## 🤝 Contributing

Contributions are welcome! Please feel free to submit a Pull Request.

1. Fork the repository
2. Create your feature branch (`git checkout -b feature/AmazingFeature`)
3. Commit your changes (`git commit -m 'Add some AmazingFeature'`)
4. Push to the branch (`git push origin feature/AmazingFeature`)
5. Open a Pull Request

## 📝 License

This project is licensed under the MIT License - see the LICENSE file for details.

## 👤 Author

**Preethi B Gowda**

- GitHub: [@preethigowdaB](https://github.com/preethigowdaB)

## 🙏 Acknowledgments

- Built with Flask and pandas
- Inspired by the need to automate repetitive Excel processing tasks
- Modern UI design for better user experience

## 📞 Support

If you have any questions or run into issues, please open an issue on GitHub.

---

**Made with ❤️ by Preethi B Gowda**

⭐ Star this repository if you find it helpful!

