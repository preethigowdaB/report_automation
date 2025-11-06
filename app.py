from flask import Flask, render_template, request, send_file, jsonify, session
import pandas as pd
import os
from werkzeug.utils import secure_filename
import uuid
from datetime import datetime

app = Flask(__name__)
app.secret_key = 'your-secret-key-here-change-in-production'
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['OUTPUT_FOLDER'] = 'outputs'
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB max file size

# Create folders if they don't exist
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['OUTPUT_FOLDER'], exist_ok=True)

ALLOWED_EXTENSIONS = {'xlsx', 'xls', 'csv'}

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def filter_journey_excel(input_file, output_file):
    """Filter Journey Excel file - remove rows with keywords"""
    keywords = ["RMM", "MAC", "CDS", "MAG", "Zinio"]
    
    # Read Excel file - header is in row 7 (index 6)
    df = pd.read_excel(input_file, engine='openpyxl', header=6)
    
    # Find Email Content Name column
    email_column = None
    for col in df.columns:
        if 'email content name' in str(col).lower():
            email_column = col
            break
    
    if email_column is None:
        raise ValueError("Could not find 'Email Content Name' column")
    
    # Filter out rows containing keywords
    mask = df[email_column].astype(str).str.contains(
        '|'.join(keywords), 
        case=False, 
        na=False
    )
    filtered_df = df[~mask]
    
    # Save filtered data
    filtered_df.to_excel(output_file, index=False, engine='openpyxl')
    
    return len(df), len(filtered_df)

def create_journey_pivot(input_file, output_file):
    """Create pivot table from Journey cleaned file"""
    df = pd.read_excel(input_file, engine='openpyxl')
    
    pivot = pd.pivot_table(
        df,
        index='Email Content Name',
        values=[
            'Email Sends',
            'Email Deliveries',
            'Email Unique Opens',
            'Email Unique Clicks',
            'Email Unique Unsubscribes'
        ],
        aggfunc='sum',
        fill_value=0
    )
    
    pivot_reset = pivot.reset_index()
    column_order = [
        'Email Content Name',
        'Email Sends',
        'Email Deliveries',
        'Email Unique Opens',
        'Email Unique Clicks',
        'Email Unique Unsubscribes'
    ]
    pivot_reset = pivot_reset[column_order]
    pivot_reset = pivot_reset.sort_values('Email Sends', ascending=False)
    
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        pivot_reset.to_excel(writer, sheet_name='Pivot Table', index=False)
    
    return len(pivot_reset)

def create_rds_pivot(input_file, output_file):
    """Create pivot table from RDS file - filter campaigns starting with 'ej'"""
    file_ext = os.path.splitext(input_file)[1].lower()
    
    if file_ext == '.csv':
        df = pd.read_csv(input_file)
    else:
        df = pd.read_excel(input_file, engine='openpyxl')
    
    # Find campaign column
    campaign_col = None
    for col in df.columns:
        if 'campaign' in str(col).lower():
            campaign_col = col
            break
    
    if campaign_col is None:
        raise ValueError("Could not find 'campaign' column")
    
    # Find quantity and sales columns
    quantity_col = None
    sales_col = None
    
    for col in df.columns:
        col_lower = str(col).lower()
        if 'quantity' in col_lower or 'qty' in col_lower:
            quantity_col = col
        if 'sales' in col_lower or 'sale' in col_lower:
            sales_col = col
    
    if quantity_col is None or sales_col is None:
        raise ValueError("Could not find 'quantity' or 'sales' columns")
    
    # Filter campaigns starting with 'ej'
    df_filtered = df[df[campaign_col].astype(str).str.lower().str.startswith('ej')]
    
    # Create pivot table
    pivot = pd.pivot_table(
        df_filtered,
        index=campaign_col,
        values=[quantity_col, sales_col],
        aggfunc='sum',
        fill_value=0
    )
    
    pivot_reset = pivot.reset_index()
    column_order = [campaign_col, quantity_col, sales_col]
    pivot_reset = pivot_reset[column_order]
    pivot_reset = pivot_reset.sort_values(sales_col, ascending=False)
    
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        pivot_reset.to_excel(writer, sheet_name='Pivot Table', index=False)
    
    return len(df_filtered), len(pivot_reset)

def merge_journey_rds(journey_file, rds_file, output_file):
    """Merge Journey and RDS pivot files"""
    journey_df = pd.read_excel(journey_file, engine='openpyxl')
    rds_df = pd.read_excel(rds_file, engine='openpyxl')
    
    # Initialize new columns
    journey_df['campaign'] = None
    journey_df['quantity'] = 0
    journey_df['Sales'] = 0.0
    
    # Convert to string
    rds_df['campaign'] = rds_df['campaign'].astype(str)
    journey_df['Email Content Name'] = journey_df['Email Content Name'].astype(str)
    
    # Match campaigns
    matched_count = 0
    for idx, journey_row in journey_df.iterrows():
        email_content_name = journey_row['Email Content Name']
        
        for _, rds_row in rds_df.iterrows():
            campaign = rds_row['campaign']
            
            if campaign in email_content_name:
                journey_df.at[idx, 'campaign'] = campaign
                journey_df.at[idx, 'quantity'] = rds_row['quantity']
                journey_df.at[idx, 'Sales'] = rds_row['Sales']
                matched_count += 1
                break
    
    # Reorder columns
    cols = list(journey_df.columns)
    cols.remove('campaign')
    cols.remove('quantity')
    cols.remove('Sales')
    email_col_idx = cols.index('Email Content Name')
    cols.insert(email_col_idx + 1, 'campaign')
    cols.insert(email_col_idx + 2, 'quantity')
    cols.insert(email_col_idx + 3, 'Sales')
    journey_df = journey_df[cols]
    
    # Remove rows with empty campaigns
    journey_df = journey_df[journey_df['campaign'].notna()]
    
    # Save to CSV
    journey_df.to_csv(output_file, index=False)
    
    return matched_count, len(journey_df)

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/process-all', methods=['POST'])
def process_all():
    """Process both files through all steps and return final merged file"""
    try:
        # Check if both files are uploaded
        if 'journey_file' not in request.files or 'rds_file' not in request.files:
            return jsonify({'error': 'Both Journey and RDS files are required'}), 400

        journey_file = request.files['journey_file']
        rds_file = request.files['rds_file']

        if journey_file.filename == '' or rds_file.filename == '':
            return jsonify({'error': 'Please select both files'}), 400

        if not allowed_file(journey_file.filename) or not allowed_file(rds_file.filename):
            return jsonify({'error': 'Invalid file type. Please upload Excel or CSV files.'}), 400

        # Generate unique ID for this processing session
        unique_id = str(uuid.uuid4())[:8]
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')

        # Save uploaded files
        journey_ext = os.path.splitext(secure_filename(journey_file.filename))[1]
        rds_ext = os.path.splitext(secure_filename(rds_file.filename))[1]

        journey_input = os.path.join(app.config['UPLOAD_FOLDER'], f"{unique_id}_journey_input{journey_ext}")
        rds_input = os.path.join(app.config['UPLOAD_FOLDER'], f"{unique_id}_rds_input{rds_ext}")

        journey_file.save(journey_input)
        rds_file.save(rds_input)

        # Track processing steps
        steps = []

        # STEP 1: Filter Journey File
        steps.append({'step': 1, 'name': 'Filtering Journey file', 'status': 'processing'})
        journey_cleaned = os.path.join(app.config['UPLOAD_FOLDER'], f"{unique_id}_journey_cleaned.xlsx")
        original_rows, filtered_rows = filter_journey_excel(journey_input, journey_cleaned)
        steps[-1]['status'] = 'complete'
        steps[-1]['details'] = f'Removed {original_rows - filtered_rows} rows'

        # STEP 2: Create Journey Pivot
        steps.append({'step': 2, 'name': 'Creating Journey pivot table', 'status': 'processing'})
        journey_pivot = os.path.join(app.config['UPLOAD_FOLDER'], f"{unique_id}_journey_pivot.xlsx")
        journey_unique = create_journey_pivot(journey_cleaned, journey_pivot)
        steps[-1]['status'] = 'complete'
        steps[-1]['details'] = f'{journey_unique} unique email campaigns'

        # STEP 3: Create RDS Pivot
        steps.append({'step': 3, 'name': 'Creating RDS pivot table', 'status': 'processing'})
        rds_pivot = os.path.join(app.config['UPLOAD_FOLDER'], f"{unique_id}_rds_pivot.xlsx")
        rds_filtered, rds_unique = create_rds_pivot(rds_input, rds_pivot)
        steps[-1]['status'] = 'complete'
        steps[-1]['details'] = f'{rds_unique} campaigns starting with "ej"'

        # STEP 4: Merge Journey and RDS
        steps.append({'step': 4, 'name': 'Merging Journey and RDS data', 'status': 'processing'})
        output_filename = f"Final_Report_{timestamp}.csv"
        output_path = os.path.join(app.config['OUTPUT_FOLDER'], output_filename)
        matched_count, final_rows = merge_journey_rds(journey_pivot, rds_pivot, output_path)
        steps[-1]['status'] = 'complete'
        steps[-1]['details'] = f'{final_rows} rows with sales data'

        # Clean up temporary files
        for temp_file in [journey_input, rds_input, journey_cleaned, journey_pivot, rds_pivot]:
            if os.path.exists(temp_file):
                os.remove(temp_file)

        # Return success response
        result = {
            'success': True,
            'message': 'All processing completed successfully!',
            'steps': steps,
            'stats': {
                'journey_original_rows': original_rows,
                'journey_filtered_rows': filtered_rows,
                'journey_removed_rows': original_rows - filtered_rows,
                'journey_unique_campaigns': journey_unique,
                'rds_campaigns_with_ej': rds_unique,
                'matched_campaigns': matched_count,
                'final_rows': final_rows
            },
            'download_url': f'/download/{output_filename}',
            'filename': output_filename
        }

        return jsonify(result)

    except Exception as e:
        # Clean up any temporary files on error
        try:
            for temp_file in [journey_input, rds_input, journey_cleaned, journey_pivot, rds_pivot]:
                if 'temp_file' in locals() and os.path.exists(temp_file):
                    os.remove(temp_file)
        except:
            pass

        return jsonify({'error': str(e)}), 500

@app.route('/download/<filename>')
def download_file(filename):
    try:
        file_path = os.path.join(app.config['OUTPUT_FOLDER'], filename)
        return send_file(file_path, as_attachment=True)
    except Exception as e:
        return jsonify({'error': str(e)}), 404

if __name__ == '__main__':
    print("\n" + "="*70)
    print("EXCEL PROCESSING WEB APPLICATION")
    print("="*70)
    print("\nStarting server...")
    print("Open your browser and go to: http://localhost:5000")
    print("\nPress Ctrl+C to stop the server")
    print("="*70 + "\n")
    app.run(debug=True, host='0.0.0.0', port=5000)

