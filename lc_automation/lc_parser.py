import pandas as pd
import re

def parse_lc_file(file_obj):
    """
    Reads the extracted L/C analysis Excel file (e.g., 2026020045.xlsx) 
    and extracts data from SWIFT_Layout_Display and 일반정보_박스.
    Returns a dictionary of mapped fields for the UI.
    """
    import os
    import tempfile
    try:
        # Determine engine from extension
        ext = ".xlsx"
        if hasattr(file_obj, "name"):
            ext = os.path.splitext(file_obj.name)[1].lower()
            
        engine = 'openpyxl' if ext == '.xlsx' else 'xlrd'
        
        # Save to a temporary file
        with tempfile.NamedTemporaryFile(delete=False, suffix=ext) as tmp:
            tmp.write(file_obj.getvalue())
            tmp_path = tmp.name

        df_swift = None
        df_info = None

        try:
            # 1. Try Pandas first (fast)
            excel_file = pd.ExcelFile(tmp_path, engine=engine)
            sheets = excel_file.sheet_names
            
            swift_sheet = next((s for s in sheets if 'SWIFT' in s.upper()), None)
            if swift_sheet:
                df_swift = pd.read_excel(excel_file, sheet_name=swift_sheet)
                
            info_sheet = next((s for s in sheets if '일반정보_박스' in s or '일반정보' in s), None)
            if info_sheet:
                df_info = pd.read_excel(excel_file, sheet_name=info_sheet)

        except Exception as e:
            # 2. Fallback to xlwings (handles DRM, HTML-xls, etc.)
            print(f"Pandas parsing failed ({e}). Falling back to xlwings...")
            import pythoncom
            pythoncom.CoInitialize()
            import xlwings as xw
            app = xw.App(visible=False)
            try:
                wb = app.books.open(tmp_path)
                sheets = [sheet.name for sheet in wb.sheets]
                
                swift_sheet = next((s for s in sheets if 'SWIFT' in s.upper()), None)
                if swift_sheet:
                    df_swift = wb.sheets[swift_sheet].used_range.options(pd.DataFrame, index=False, header=True).value
                    
                info_sheet = next((s for s in sheets if '일반정보_박스' in s or '일반정보' in s), None)
                if info_sheet:
                    df_info = wb.sheets[info_sheet].used_range.options(pd.DataFrame, index=False, header=True).value
            finally:
                app.quit()
        finally:
            try:
                os.remove(tmp_path)
            except:
                pass

        parsed_data = {}
        
        if df_swift is not None:
            tag_col = next((c for c in df_swift.columns if '번호' in str(c) or 'tag' in str(c).lower()), df_swift.columns[0])
            content_col = next((c for c in df_swift.columns if '내용' in str(c) or 'content' in str(c).lower()), df_swift.columns[3] if len(df_swift.columns) > 3 else df_swift.columns[-1])
            
            swift_dict_raw = {}
            current_tag = None
            current_content = []
            
            for _, row in df_swift.iterrows():
                tag_val = row[tag_col]
                content_val = row[content_col]
                
                if pd.notna(tag_val) and str(tag_val).strip() != "":
                    if current_tag:
                        swift_dict_raw[current_tag] = current_content
                    
                    current_tag = str(tag_val).strip().upper()
                    m = re.match(r':?([0-9]{2}[A-Z]?):?', current_tag)
                    if m:
                        current_tag = m.group(1)
                        
                    content_str = str(content_val) if pd.notna(content_val) else ""
                    current_content = [content_str]
                else:
                    if current_tag:
                        content_str = str(content_val) if pd.notna(content_val) else ""
                        if content_str:
                            current_content.append(content_str)
                            
            if current_tag:
                swift_dict_raw[current_tag] = current_content

            parsed_data['lc_no'] = "".join(swift_dict_raw.get('20', []))
            parsed_data['lc_issue_date'] = "".join(swift_dict_raw.get('31C', []))
            
            # Applicant 50
            app_lines = swift_dict_raw.get('50', [])
            if app_lines:
                parsed_data['applicant_name'] = app_lines[0].strip()
                for i in range(1, min(len(app_lines), 6)):
                    parsed_data[f'applicant_address_{i}'] = app_lines[i].strip()
            
            # Beneficiary 59
            ben_lines = swift_dict_raw.get('59', [])
            if ben_lines:
                parsed_data['beneficiary_name'] = ben_lines[0].strip()
                for i in range(1, min(len(ben_lines), 4)):
                    parsed_data[f'beneficiary_address_{i}'] = ben_lines[i].strip()
                
            # Notify Party (태그 50번을 Applicant와 동일하게 입력)
            if app_lines:
                parsed_data['notify_party_name'] = app_lines[0].strip()
                for i in range(1, min(len(app_lines), 6)):
                    parsed_data[f'notify_party_address_{i}'] = app_lines[i].strip()
            
            parsed_data['port_of_loading'] = "".join(swift_dict_raw.get('44E', []))
            parsed_data['final_destination'] = "".join(swift_dict_raw.get('44F', []))
            parsed_data['shipment_date'] = "" # 실제 선적일은 나중에 수기로 입력하므로 비워둠
            
            desc_lines = swift_dict_raw.get('45A', [])
            for i in range(15):
                val = desc_lines[i].strip() if i < len(desc_lines) else ""
                parsed_data[f'description_of_goods_{i+1}'] = val
            
        else:
            swift_dict_raw = {}

        if df_info is not None:
            for idx, row in df_info.iterrows():
                if len(row) >= 2 and pd.notna(row.iloc[0]):
                    key = str(row.iloc[0]).strip()
                    val = str(row.iloc[1]).strip() if pd.notna(row.iloc[1]) else ""
                    # A열에 SWIFT전문발신은행 또는 SWIFT MT Sender 가 포함된 경우
                    if 'SWIFT전문발신은행' in key or 'MT Sender' in key or '발신은행' in key:
                        # Find the next lines that have nan in column 0
                        iss_vals = []
                        if val:
                            iss_vals.append(val)
                        
                        # Loop through subsequent rows
                        for j in range(idx + 1, len(df_info)):
                            next_row = df_info.iloc[j]
                            if pd.notna(next_row.iloc[0]) and str(next_row.iloc[0]).strip() != "":
                                break # Stop when a new key is found
                            if pd.notna(next_row.iloc[1]):
                                iss_vals.append(str(next_row.iloc[1]).strip())
                        
                        if iss_vals:
                            # Usually the first is the name, and the rest are addresses, or the last is a SWIFT code
                            # Let's check if there's a swift code at the end
                            if len(iss_vals[-1]) <= 11 and not ' ' in iss_vals[-1] and iss_vals[-1].isupper():
                                parsed_data['issuing_bank_swift'] = iss_vals[-1]
                                iss_vals = iss_vals[:-1]
                                
                            if iss_vals:
                                parsed_data['issuing_bank_name'] = iss_vals[0]
                                for k in range(1, min(len(iss_vals), 6)):
                                    parsed_data[f'issuing_bank_address_{k}'] = iss_vals[k]
                        break

        # Ensure all required fields exist for the UI
        required_fields = ['lc_no', 'lc_issue_date', 'invoice_no', 'invoice_date',
                           'applicant_name', 'applicant_address_1', 'applicant_address_2', 'applicant_address_3', 'applicant_address_4', 'applicant_address_5',
                           'beneficiary_name', 'beneficiary_address_1', 'beneficiary_address_2', 'beneficiary_address_3',
                           'issuing_bank_swift', 'issuing_bank_name', 'issuing_bank_address_1', 'issuing_bank_address_2', 'issuing_bank_address_3', 'issuing_bank_address_4', 'issuing_bank_address_5',
                           'notify_party_name', 'notify_party_address_1', 'notify_party_address_2', 'notify_party_address_3', 'notify_party_address_4', 'notify_party_address_5',
                           'port_of_loading', 'final_destination', 'vessel_name', 'shipment_date'] + [f'description_of_goods_{i+1}' for i in range(15)]
        
        for f in required_fields:
            if f not in parsed_data:
                parsed_data[f] = ''
                
        return parsed_data, swift_dict_raw
        
    except Exception as e:
        raise ValueError(f"Failed to read/parse Excel file: {e}\n{traceback.format_exc()}")
