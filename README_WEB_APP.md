# 📊 Excel Processing Web Application

A beautiful web-based application to process Excel files with an easy-to-use interface.

## 🚀 Features

### 1️⃣ Filter Journey File
- Upload Journey Excel file
- Automatically removes rows containing keywords: **RMM, MAC, CDS, MAG, Zinio**
- Download cleaned Excel file

### 2️⃣ Create Journey Pivot Table
- Upload cleaned Journey file
- Creates pivot table with Email Content Name and metrics:
  - Email Sends
  - Email Deliveries
  - Email Unique Opens
  - Email Unique Clicks
  - Email Unique Unsubscribes
- Download pivot table as Excel file

### 3️⃣ Create RDS Pivot Table
- Upload RDS file (CSV or Excel)
- Filters campaigns starting with **'ej'**
- Creates pivot table with:
  - Campaign
  - Quantity
  - Sales
- Download pivot table as Excel file

### 4️⃣ Merge Journey & RDS Data
- Upload both Journey Pivot and RDS Pivot files
- Matches campaigns from RDS with Email Content Names in Journey
- Adds **sales** and **quantity** columns to Journey data
- Removes rows with empty campaigns
- Download merged CSV file

---

## 📋 Requirements

- Python 3.7 or higher
- Flask
- pandas
- openpyxl

---

## 🔧 Installation

### Step 1: Install Dependencies

```powershell
python -m pip install flask pandas openpyxl
```

---

## ▶️ How to Run

### Step 1: Start the Application

Open terminal in the project folder and run:

```powershell
python app.py
```

### Step 2: Open in Browser

The application will start and display:

```
======================================================================
EXCEL PROCESSING WEB APPLICATION
======================================================================

Starting server...
Open your browser and go to: http://localhost:5000

Press Ctrl+C to stop the server
======================================================================
```

Open your browser and navigate to: **http://localhost:5000**

### Step 3: Use the Application

1. **Choose a process** (Filter, Pivot, or Merge)
2. **Upload your file(s)** by clicking the file upload button
3. **Click the process button** to start processing
4. **Download the result** when processing is complete

---

## 📁 File Structure

```
report/
├── app.py                          # Main Flask application
├── templates/
│   └── index.html                  # Web interface
├── uploads/                        # Temporary upload folder (auto-created)
├── outputs/                        # Processed files (auto-created)
├── requirements.txt                # Python dependencies
└── README_WEB_APP.md              # This file
```

---

## 🎯 Usage Examples

### Example 1: Complete Journey Processing

1. **Upload Journey file** → Filter Journey File → Download cleaned file
2. **Upload cleaned file** → Create Journey Pivot Table → Download pivot
3. **Upload RDS file** → Create RDS Pivot Table → Download RDS pivot
4. **Upload both pivots** → Merge Journey & RDS Data → Download merged file

### Example 2: Quick RDS Processing

1. **Upload RDS CSV file** → Create RDS Pivot Table → Download pivot

---

## 🛡️ Features

✅ **Beautiful UI** - Modern, responsive design  
✅ **Real-time feedback** - Loading indicators and progress messages  
✅ **Error handling** - Clear error messages if something goes wrong  
✅ **File validation** - Only accepts Excel and CSV files  
✅ **Auto-cleanup** - Temporary files are automatically deleted  
✅ **Statistics** - Shows processing statistics for each operation  

---

## 🔒 Security Notes

- Maximum file size: **50MB**
- Allowed file types: **.xlsx, .xls, .csv**
- Files are automatically deleted after processing
- This is a development server - for production use, deploy with a proper WSGI server

---

## 🐛 Troubleshooting

### Port Already in Use

If you see an error about port 5000 being in use:

```powershell
# Kill the process using port 5000
netstat -ano | findstr :5000
taskkill /PID <PID> /F
```

### Module Not Found

If you see "ModuleNotFoundError":

```powershell
python -m pip install flask pandas openpyxl
```

### File Permission Error

If you get a permission error when downloading:
- Close the file if it's open in Excel
- Try downloading again

---

## 🛑 Stopping the Server

Press **Ctrl+C** in the terminal where the app is running.

---

## 📞 Support

For issues or questions, check the error messages displayed in the web interface or terminal.

---

## 🎉 Enjoy!

Your Excel processing is now just a few clicks away! 🚀

