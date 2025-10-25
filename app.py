from flask import Flask, render_template, request, send_file, jsonify
import pandas as pd
import os
from datetime import datetime, timedelta
import io
import tempfile

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = tempfile.gettempdir()
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max file size

# Corrected shift timings mapping
SHIFT_TIMINGS = {
    # Standard Shifts
    "2nd shift": {"start": "15:00:00", "end": "01:00:00"},
    "3pm-1am": {"start": "15:00:00", "end": "01:00:00"},
    "11am-8pm": {"start": "11:00:00", "end": "20:00:00"},
    "5pm-1am": {"start": "17:00:00", "end": "01:00:00"},
    "7pm-1am": {"start": "19:00:00", "end": "01:00:00"},
    "12pm-8pm": {"start": "12:00:00", "end": "20:00:00"},
    "11am-9pm": {"start": "11:00:00", "end": "21:00:00"},
    "4pm-1am": {"start": "16:00:00", "end": "01:00:00"},
    "7:30am-5:30pm": {"start": "07:30:00", "end": "17:30:00"},
    
    # Break Shift - Single 2-day shift as requested
    "break shift": {"start": "11:00:00", "end": "01:00:00"},
    
    # Other shifts
    "break shift morning": {"start": "11:00:00", "end": "15:00:00"},
    "break shift evening": {"start": "19:00:00", "end": "01:00:00"},
    "eve": {"start": "18:00:00", "end": "22:00:00"}
}

def parse_time_string(time_str, base_date):
    """Parse time string like '2pm', '7:30am', '14:00' etc."""
    time_str = str(time_str).strip().lower()
    
    try:
        # Remove any shift indicators
        time_str = time_str.replace('shift', '').strip()
        
        # Handle 12-hour format with am/pm
        if 'am' in time_str or 'pm' in time_str:
            time_str = time_str.replace('am', ' AM').replace('pm', ' PM')
            # Handle cases without colon (like "2pm")
            if ':' not in time_str:
                time_str = time_str.replace(' AM', ':00 AM').replace(' PM', ':00 PM')
            time_obj = datetime.strptime(time_str.strip(), '%I:%M %p')
        elif '.' in time_str:
            # Handle decimal format like "3.30"
            parts = time_str.split('.')
            hours = int(parts[0])
            minutes = int(parts[1]) if len(parts) > 1 else 0
            time_obj = datetime.strptime(f"{hours:02d}:{minutes:02d}", '%H:%M')
        else:
            # Handle 24-hour format
            if ':' in time_str:
                time_obj = datetime.strptime(time_str, '%H:%M')
            else:
                # Assume it's just hours
                hours = int(time_str)
                time_obj = datetime.strptime(f"{hours:02d}:00", '%H:%M')
        
        return base_date.replace(hour=time_obj.hour, minute=time_obj.minute, second=0)
    except Exception as e:
        print(f"Error parsing time '{time_str}': {e}")
        return base_date.replace(hour=9, minute=0, second=0)  # Default time

def parse_shift_times(shift_text, date):
    """Convert shift text to start_date and end_date"""
    shift_text = str(shift_text).strip().lower()
    
    if shift_text in ['off', 'leave', '']:
        return None
    
    # Check if it's a predefined shift
    if shift_text in SHIFT_TIMINGS:
        shift_config = SHIFT_TIMINGS[shift_text]
        
        # Parse start time
        start_time_str = shift_config["start"]
        start_time = datetime.strptime(start_time_str, '%H:%M:%S')
        start_date = date.replace(hour=start_time.hour, minute=start_time.minute, second=start_time.second)
        
        # Parse end time
        end_time_str = shift_config["end"]
        end_time = datetime.strptime(end_time_str, '%H:%M:%S')
        end_date = date.replace(hour=end_time.hour, minute=end_time.minute, second=end_time.second)
        
        # Handle next day for shifts ending after midnight
        if end_date <= start_date:
            end_date += timedelta(days=1)
        
        return {
            'start_date': start_date,
            'end_date': end_date,
            'shift_type': shift_text
        }
    
    # Parse specific time ranges (like "2pm-12am")
    if '-' in shift_text:
        try:
            time_parts = shift_text.split('-')
            if len(time_parts) == 2:
                start_time_str = time_parts[0].strip()
                end_time_str = time_parts[1].strip()
                
                start_date = parse_time_string(start_time_str, date)
                end_date = parse_time_string(end_time_str, date)
                
                if end_date <= start_date:
                    end_date += timedelta(days=1)
                
                return {
                    'start_date': start_date,
                    'end_date': end_date,
                    'shift_type': shift_text
                }
        except Exception as e:
            print(f"Error parsing time range '{shift_text}': {e}")
    
    return None

def convert_biometric_to_frappe(file_path):
    """Convert biometric Excel to Frappe Shift Assignment format"""
    try:
        # Read the Excel file
        df = pd.read_excel(file_path)
        
        # Prepare data for Frappe Shift Assignment
        frappe_data = []
        
        # Iterate through each row (employee)
        for index, row in df.iterrows():
            employee_id = row['E ID']
            employee_name = row['NAME']
            
            # Iterate through each date column
            for col in df.columns[2:]:  # Skip E ID and NAME columns
                if pd.notna(row[col]) and str(row[col]).strip().lower() not in ['', 'nan', 'off', 'leave']:
                    try:
                        # Parse date from column header
                        date_str = str(col).split()[0] if ' ' in str(col) else str(col)
                        current_date = datetime.strptime(date_str, '%d/%m/%Y')
                        
                        # Get shift times
                        shift_info = parse_shift_times(row[col], current_date)
                        
                        if shift_info:
                            frappe_data.append({
                                'employee': employee_id,
                                'employee_name': employee_name,
                                'start_date': shift_info['start_date'].strftime('%Y-%m-%d %H:%M:%S'),
                                'end_date': shift_info['end_date'].strftime('%Y-%m-%d %H:%M:%S'),
                                'shift_type': shift_info['shift_type'],
                                'status': 'Active'
                            })
                    
                    except Exception as e:
                        print(f"Error processing {employee_id} on {col}: {e}")
                        continue
        
        # Create DataFrame and sort by employee and start_date
        result_df = pd.DataFrame(frappe_data)
        if not result_df.empty:
            result_df = result_df.sort_values(['employee', 'start_date']).reset_index(drop=True)
        
        return result_df
    
    except Exception as e:
        print(f"Error reading file: {e}")
        return None

def convert_to_simple_shift_assignment(file_path):
    """Simple conversion - one shift assignment per day without times"""
    try:
        # Read the Excel file
        df = pd.read_excel(file_path)
        
        # Prepare data for Shift Assignment
        shift_assignment_data = []
        
        # Iterate through each row (employee)
        for index, row in df.iterrows():
            employee_id = row['E ID']
            employee_name = row['NAME']
            
            # Iterate through each date column
            for col in df.columns[2:]:  # Skip E ID and NAME columns
                shift_text = str(row[col]).strip().lower()
                
                if shift_text not in ['', 'nan', 'off', 'leave']:
                    try:
                        # Parse date from column header
                        date_str = str(col).split()[0] if ' ' in str(col) else str(col)
                        current_date = datetime.strptime(date_str, '%d/%m/%Y')
                        
                        # Use the shift text as shift type
                        shift_assignment_data.append({
                            'employee': employee_id,
                            'employee_name': employee_name,
                            'start_date': current_date.strftime('%Y-%m-%d'),
                            'shift_type': shift_text.title(),
                            'status': 'Active'
                        })
                    
                    except Exception as e:
                        print(f"Error processing {employee_id} on {col}: {e}")
                        continue
        
        return pd.DataFrame(shift_assignment_data)
    
    except Exception as e:
        print(f"Error reading file for shift assignment: {e}")
        return None

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_file():
    if 'file' not in request.files:
        return jsonify({'error': 'No file selected'}), 400
    
    file = request.files['file']
    conversion_type = request.form.get('conversion_type', 'shift_detailed')
    
    if file.filename == '':
        return jsonify({'error': 'No file selected'}), 400
    
    if not file.filename.endswith(('.xlsx', '.xls')):
        return jsonify({'error': 'Please upload an Excel file (.xlsx or .xls)'}), 400
    
    try:
        # Save uploaded file
        filename = datetime.now().strftime("%Y%m%d_%H%M%S_") + file.filename
        file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(file_path)
        
        # Convert the file based on selected type
        if conversion_type == 'shift_simple':
            converted_df = convert_to_simple_shift_assignment(file_path)
            output_prefix = "shift_simple"
        else:
            converted_df = convert_biometric_to_frappe(file_path)
            output_prefix = "shift_detailed"
        
        if converted_df is None or converted_df.empty:
            return jsonify({'error': 'No valid data found or conversion failed'}), 400
        
        # Create output file
        output_filename = f"{output_prefix}_import_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
        output_path = os.path.join(app.config['UPLOAD_FOLDER'], output_filename)
        
        # Save CSV with Excel-compatible settings
        converted_df.to_csv(
            output_path, 
            index=False, 
            encoding='utf-8-sig',
            date_format='%Y-%m-%d %H:%M:%S'
        )
        
        # Clean up input file
        os.remove(file_path)
        
        return jsonify({
            'success': True,
            'filename': output_filename,
            'records': len(converted_df),
            'preview': converted_df.head(10).to_dict('records'),
            'conversion_type': conversion_type
        })
    
    except Exception as e:
        return jsonify({'error': f'Processing failed: {str(e)}'}), 500

@app.route('/download/<filename>')
def download_file(filename):
    try:
        file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        
        if not os.path.exists(file_path):
            return jsonify({'error': 'File not found'}), 404
        
        # Determine download name based on file type
        if 'shift_simple' in filename:
            download_name = f"justblr_shift_simple_import_{datetime.now().strftime('%Y%m%d')}.csv"
        else:
            download_name = f"justblr_shift_detailed_import_{datetime.now().strftime('%Y%m%d')}.csv"
        
        return send_file(
            file_path,
            as_attachment=True,
            download_name=download_name,
            mimetype='text/csv'
        )
    
    except Exception as e:
        return jsonify({'error': f'Download failed: {str(e)}'}), 500

@app.route('/cleanup/<filename>', methods=['DELETE'])
def cleanup_file(filename):
    try:
        file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        if os.path.exists(file_path):
            os.remove(file_path)
        return jsonify({'success': True})
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/shift-timings')
def get_shift_timings():
    """API endpoint to get current shift timings configuration"""
    return jsonify(SHIFT_TIMINGS)

if __name__ == '__main__':
    # Create upload folder if it doesn't exist
    os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
    
    print("=" * 60)
    print("JustBLR Biometric to Frappe Converter")
    print("=" * 60)
    print("Available Shift Timings:")
    for shift, timing in SHIFT_TIMINGS.items():
        print(f"  {shift:20} → {timing['start']} to {timing['end']}")
    print("=" * 60)
    print("Server running on: http://0.0.0.0:5000")
    print("=" * 60)
    
    app.run(debug=True, host='0.0.0.0', port=5000)