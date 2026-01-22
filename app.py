from flask import Flask, render_template, request, send_file, jsonify, flash, redirect, url_for
from werkzeug.utils import secure_filename
import os
import pandas as pd
from datetime import datetime
import io

app = Flask(__name__, template_folder="pages")
app.config["APP_NAME"] = "BMG Alphalist BIR"
app.config["UPLOAD_FOLDER"] = "uploads"
app.config["OUTPUT_FOLDER"] = "output"
app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024  # 16 MB max
app.secret_key = "your-secret-key-here"  # Required for flash messages

# BIR Alphalist Form Types and their required columns
BIR_FORMS = {
    "7.1": {
        "name": "Alphalist of Payees Subject to Expanded Withholding Tax",
        "required_columns": [
            "TIN", "Registered_Name", "Last_Name", "First_Name", "Middle_Name",
            "ATC_Code", "Tax_Rate", "Gross_Income", "Tax_Withheld"
        ]
    },
    "7.3": {
        "name": "Alphalist of Payees Subject to Final Withholding Tax",
        "required_columns": [
            "TIN", "Registered_Name", "Last_Name", "First_Name", "Middle_Name",
            "ATC_Code", "Tax_Rate", "Gross_Income", "Tax_Withheld"
        ]
    },
    "7.5": {
        "name": "Alphalist of Employees Receiving Compensation",
        "required_columns": [
            "TIN", "Last_Name", "First_Name", "Middle_Name",
            "Gross_Compensation", "Non_Taxable_Compensation", 
            "Taxable_Compensation", "Tax_Withheld", "Year_End_Adjustment",
            "Substituted_Filing"
        ]
    }
}

def validate_tin(tin):
    """Validate TIN format (should be 9 or 12 digits)"""
    tin_str = str(tin).replace("-", "").strip()
    return tin_str.isdigit() and len(tin_str) in [9, 12]

def format_tin(tin):
    """Format TIN to standard format"""
    tin_str = str(tin).replace("-", "").strip()
    if len(tin_str) == 9:
        return f"{tin_str[:3]}-{tin_str[3:6]}-{tin_str[6:]}"
    elif len(tin_str) == 12:
        return f"{tin_str[:3]}-{tin_str[3:6]}-{tin_str[6:9]}-{tin_str[9:]}"
    return tin_str

def format_amount(value):
    """Format amount to 2 decimal places"""
    try:
        return f"{float(value):.2f}"
    except (ValueError, TypeError):
        return "0.00"

def format_date(date_val):
    """Format date to MM/DD/YYYY"""
    if pd.isna(date_val):
        return ""
    if isinstance(date_val, str):
        try:
            date_obj = pd.to_datetime(date_val)
            return date_obj.strftime("%m/%d/%Y")
        except:
            return date_val
    elif isinstance(date_val, (pd.Timestamp, datetime)):
        return date_val.strftime("%m/%d/%Y")
    return ""

def clean_text(text):
    """Clean and format text fields"""
    if pd.isna(text):
        return ""
    return str(text).strip().upper()

def validate_excel_data(df, form_type):
    """Validate Excel data structure and content"""
    errors = []
    form_info = BIR_FORMS.get(form_type)
    
    if not form_info:
        return False, [f"Invalid form type: {form_type}"]
    
    # Check if required columns exist
    missing_columns = []
    for col in form_info["required_columns"]:
        if col not in df.columns:
            missing_columns.append(col)
    
    if missing_columns:
        errors.append(f"Missing required columns: {', '.join(missing_columns)}")
        return False, errors
    
    # Validate TIN format for each row
    for idx, row in df.iterrows():
        if not validate_tin(row.get("TIN", "")):
            errors.append(f"Row {idx + 2}: Invalid TIN format - {row.get('TIN', '')}")
    
    # Check for empty required fields
    for col in form_info["required_columns"]:
        if df[col].isna().any():
            empty_rows = df[df[col].isna()].index.tolist()
            errors.append(f"Column '{col}' has empty values in rows: {[r+2 for r in empty_rows]}")
    
    return len(errors) == 0, errors

def generate_dat_file_7_1(df, output_path):
    """Generate DAT file for Form 7.1 - Expanded Withholding Tax"""
    with open(output_path, 'w', encoding='utf-8') as f:
        for idx, row in df.iterrows():
            # Format each field according to BIR specifications
            tin = format_tin(row['TIN'])
            registered_name = clean_text(row.get('Registered_Name', ''))
            last_name = clean_text(row.get('Last_Name', ''))
            first_name = clean_text(row.get('First_Name', ''))
            middle_name = clean_text(row.get('Middle_Name', ''))
            atc_code = clean_text(row.get('ATC_Code', ''))
            tax_rate = format_amount(row.get('Tax_Rate', 0))
            gross_income = format_amount(row.get('Gross_Income', 0))
            tax_withheld = format_amount(row.get('Tax_Withheld', 0))
            
            # Create pipe-delimited row
            dat_row = "|".join([
                tin,
                registered_name,
                last_name,
                first_name,
                middle_name,
                atc_code,
                tax_rate,
                gross_income,
                tax_withheld
            ])
            
            f.write(dat_row + "\n")

def generate_dat_file_7_3(df, output_path):
    """Generate DAT file for Form 7.3 - Final Withholding Tax"""
    with open(output_path, 'w', encoding='utf-8') as f:
        for idx, row in df.iterrows():
            tin = format_tin(row['TIN'])
            registered_name = clean_text(row.get('Registered_Name', ''))
            last_name = clean_text(row.get('Last_Name', ''))
            first_name = clean_text(row.get('First_Name', ''))
            middle_name = clean_text(row.get('Middle_Name', ''))
            atc_code = clean_text(row.get('ATC_Code', ''))
            tax_rate = format_amount(row.get('Tax_Rate', 0))
            gross_income = format_amount(row.get('Gross_Income', 0))
            tax_withheld = format_amount(row.get('Tax_Withheld', 0))
            
            dat_row = "|".join([
                tin,
                registered_name,
                last_name,
                first_name,
                middle_name,
                atc_code,
                tax_rate,
                gross_income,
                tax_withheld
            ])
            
            f.write(dat_row + "\n")

def generate_dat_file_7_5(df, output_path):
    """Generate DAT file for Form 7.5 - Employee Compensation"""
    with open(output_path, 'w', encoding='utf-8') as f:
        for idx, row in df.iterrows():
            tin = format_tin(row['TIN'])
            last_name = clean_text(row.get('Last_Name', ''))
            first_name = clean_text(row.get('First_Name', ''))
            middle_name = clean_text(row.get('Middle_Name', ''))
            gross_comp = format_amount(row.get('Gross_Compensation', 0))
            non_taxable_comp = format_amount(row.get('Non_Taxable_Compensation', 0))
            taxable_comp = format_amount(row.get('Taxable_Compensation', 0))
            tax_withheld = format_amount(row.get('Tax_Withheld', 0))
            year_end_adj = format_amount(row.get('Year_End_Adjustment', 0))
            sub_filing = clean_text(row.get('Substituted_Filing', 'N'))
            
            dat_row = "|".join([
                tin,
                last_name,
                first_name,
                middle_name,
                gross_comp,
                non_taxable_comp,
                taxable_comp,
                tax_withheld,
                year_end_adj,
                sub_filing
            ])
            
            f.write(dat_row + "\n")

@app.route("/")
def home():
    return render_template("index.html")

@app.route("/upload", methods=["POST"])
def upload_file():
    try:
        # Check if file exists in request
        if "file" not in request.files:
            return jsonify({"error": "No file uploaded"}), 400
        
        file = request.files["file"]
        
        if file.filename == "":
            return jsonify({"error": "No file selected"}), 400
        
        # Validate file extension
        if not (file.filename.endswith(".xlsx") or file.filename.endswith(".xls")):
            return jsonify({"error": "Invalid file type. Please upload .xls or .xlsx files"}), 400
        
        # Get form type from request (default to 7.1)
        form_type = request.form.get("form_type", "7.1")
        
        if form_type not in BIR_FORMS:
            return jsonify({"error": f"Invalid BIR form type: {form_type}"}), 400
        
        # Secure filename and save
        filename = secure_filename(file.filename)
        filepath = os.path.join(app.config["UPLOAD_FOLDER"], filename)
        file.save(filepath)
        
        # Read Excel file
        df = pd.read_excel(filepath)
        
        # Validate data
        is_valid, errors = validate_excel_data(df, form_type)
        
        if not is_valid:
            os.remove(filepath)  # Clean up uploaded file
            return jsonify({
                "error": "Data validation failed",
                "details": errors
            }), 400
        
        # Generate DAT file
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        dat_filename = f"BIR_Form_{form_type.replace('.', '_')}_{timestamp}.DAT"
        dat_filepath = os.path.join(app.config["OUTPUT_FOLDER"], dat_filename)
        
        # Generate appropriate DAT file based on form type
        if form_type == "7.1":
            generate_dat_file_7_1(df, dat_filepath)
        elif form_type == "7.3":
            generate_dat_file_7_3(df, dat_filepath)
        elif form_type == "7.5":
            generate_dat_file_7_5(df, dat_filepath)
        
        # Clean up uploaded Excel file
        os.remove(filepath)
        
        # Return the DAT file for download
        return send_file(
            dat_filepath,
            as_attachment=True,
            download_name=dat_filename,
            mimetype='text/plain'
        )
        
    except Exception as e:
        return jsonify({"error": f"An error occurred: {str(e)}"}), 500

@app.route("/validate", methods=["POST"])
def validate_file():
    """Endpoint to validate Excel file without generating DAT"""
    try:
        if "file" not in request.files:
            return jsonify({"error": "No file uploaded"}), 400
        
        file = request.files["file"]
        form_type = request.form.get("form_type", "7.1")
        
        # Save temporarily
        filename = secure_filename(file.filename)
        filepath = os.path.join(app.config["UPLOAD_FOLDER"], filename)
        file.save(filepath)
        
        # Read and validate
        df = pd.read_excel(filepath)
        is_valid, errors = validate_excel_data(df, form_type)
        
        # Clean up
        os.remove(filepath)
        
        if is_valid:
            return jsonify({
                "valid": True,
                "message": "File validation successful",
                "row_count": len(df)
            })
        else:
            return jsonify({
                "valid": False,
                "errors": errors
            }), 400
            
    except Exception as e:
        return jsonify({"error": f"Validation error: {str(e)}"}), 500

if __name__ == "__main__":
    # Ensure folders exist
    for folder in [app.config["UPLOAD_FOLDER"], app.config["OUTPUT_FOLDER"]]:
        if not os.path.exists(folder):
            os.makedirs(folder)
    
    app.run(debug=True, host='0.0.0.0', port=5000)