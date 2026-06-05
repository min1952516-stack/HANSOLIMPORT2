import xlwings as xw
import yaml
import os
import shutil

class ExcelWriter:
    def __init__(self, config_dir, template_path):
        self.config_dir = config_dir
        self.template_path = template_path
        self.mapping = self._load_yaml("template_mapping.yaml").get("mapping", {})
        self.sheet_rules = self._load_yaml("sheet_rules.yaml").get("rules", {})

    def _load_yaml(self, filename):
        path = os.path.join(self.config_dir, filename)
        with open(path, 'r', encoding='utf-8') as f:
            return yaml.safe_load(f)

    def write_output(self, output_path, extracted_fields, detected_clauses, clause_targets=None, master_input_data=None, print_control_data=None, sap_input_data=None):
        """
        Creates a new Excel file by copying the template and filling it with data.
        """
        # Copy template to output path to preserve all formatting perfectly
        shutil.copy2(self.template_path, output_path)

        # Launch Excel invisibly
        app = xw.App(visible=False)
        app.display_alerts = False
        try:
            wb = app.books.open(output_path)
            
            # 1. Fill the INPUT sheet
            if "INPUT" in [s.name for s in wb.sheets]:
                input_sheet = wb.sheets["INPUT"]
                
                for field_key, cell_address in self.mapping.items():
                    value = extracted_fields.get(field_key, "")
                    
                    if field_key == "lc_issue_date_display":
                        value = extracted_fields.get("lc_issue_date", "")
                        
                    try:
                        input_sheet.range(cell_address).value = value
                    except Exception as e:
                        print(f"Error writing to cell {cell_address}: {e}")

            # 2. Dynamic Clause Routing
            if clause_targets and len(detected_clauses) == len(clause_targets):
                import collections
                sheet_clauses = collections.defaultdict(list)
                for i, text in enumerate(detected_clauses):
                    target = clause_targets[i]
                    if target and target != "선택 안 함" and str(text).strip():
                        if target in ["B/L", "CI", "PL"]:
                            target = "선적서류_통합(SAP용)"
                        sheet_clauses[target].append(text)
                        
                def get_base_sheet_name(target_name):
                    if target_name.startswith("CERTI"): return "CERTI (1)"
                    if target_name.startswith("SA보험"): return "SA보험"
                    if target_name.startswith("E-MAIL"): return "E-MAIL"
                    if target_name.startswith("DHL"): return "DHL"
                    if target_name.startswith("FAX"): return "FAX"
                    if target_name in ["B/L", "CI", "PL", "선사써티", "STUFFING LIST", "선적서류_통합(SAP용)"]: return "NEW_BLANK"
                    return None
                    
                # ALL 타겟 조항 분리
                all_clauses = []
                for target_key in list(sheet_clauses.keys()):
                    if target_key.strip().upper() == "ALL":
                        all_clauses.extend(sheet_clauses.pop(target_key))
                        
                for target_sheet_name, clauses in sheet_clauses.items():
                    base_name = get_base_sheet_name(target_sheet_name)
                    if not base_name:
                        continue
                        
                    # 개별 조항 뒤에 ALL 조항 일괄 추가
                    combined_clauses = clauses + all_clauses
                        
                    import re
                    # Excel 시트명 금지 문자 제거 및 길이 제한
                    safe_sheet_name = re.sub(r'[\\/?*\[\]:]', '', target_sheet_name)[:31]
                        
                    if safe_sheet_name not in [s.name for s in wb.sheets]:
                        if base_name == "NEW_BLANK":
                            wb.sheets.add(safe_sheet_name)
                        elif base_name in [s.name for s in wb.sheets]:
                            base_sheet = wb.sheets[base_name]
                            base_sheet.api.Copy(After=wb.sheets[-1].api)
                            wb.sheets[-1].name = safe_sheet_name
                        else:
                            continue
                            
                    sheet = wb.sheets[safe_sheet_name]
                    
                    start_row = 20
                    if base_name == "SA보험": start_row = 24
                    elif base_name == "E-MAIL": start_row = 19
                    elif base_name == "DHL": start_row = 43
                    elif base_name == "FAX": start_row = 19
                    elif base_name == "CERTI (1)": start_row = 20
                    elif base_name == "NEW_BLANK": start_row = 1
                    
                    import re
                    import textwrap
                    
                    end_col = "H"
                    chars_per_line = 90
                    
                    lines_to_write = []
                    for clause in combined_clauses:
                        # 1. 문구 앞부분 불필요한 부분 제거 (WE CERTIFY THAT 등)
                        clean_clause = re.sub(r"^(?:WE\s+(?:HEREBY|HEBERY\s+)?CERTIFY\s+THAT|WE\s+ARE\s+PLEASED\s+TO\s+INFORM\s+YOU\s+SHIPMENT\s+ADVICE\s+AS\s+FOLLOWS|WE\s+ARE\s+PLEASED\s+TO\s+YOU\s+SHIPMENT\s+ADVICE\s+AS\s+FOLLOWS)[:\s-]*", "", str(clause), flags=re.IGNORECASE).strip()
                        clean_clause = re.sub(r"^[-:.]\s*", "", clean_clause).strip()
                        
                        for paragraph in clean_clause.split('\n'):
                            if paragraph.strip():
                                wrapped = textwrap.wrap(paragraph, width=chars_per_line)
                                lines_to_write.extend(wrapped)
                        
                        # 각 조항 사이에 빈 줄 추가
                        lines_to_write.append("")
                        
                    # 마지막 빈 줄 제거
                    if lines_to_write and lines_to_write[-1] == "":
                        lines_to_write.pop()
                        
                    # 기존 템플릿에서 미리 확보된 빈 줄 수 (이후에는 행 삽입 필요)
                    capacity_map = {"CERTI (1)": 3, "SA보험": 1, "E-MAIL": 2, "DHL": 1, "FAX": 2, "NEW_BLANK": 100}
                    capacity = capacity_map.get(base_name, 1)
                    
                    current_row = start_row
                    for idx, line_text in enumerate(lines_to_write):
                        try:
                            if idx >= capacity:
                                sheet.range(f'{current_row}:{current_row}').insert(shift='down')
                                
                            sheet.range(f'A{current_row}').value = line_text
                            
                            # 2. 텍스트가 양식 밖으로 삐져나가지 않도록 한 줄씩 분리하여 적용 (병합 후 WrapText 해제)
                            cell_range = sheet.range(f'A{current_row}:{end_col}{current_row}')
                            cell_range.api.Merge()
                            cell_range.api.WrapText = False
                            sheet.range(f'{current_row}:{current_row}').api.RowHeight = 18
                            
                            current_row += 1
                        except Exception as e:
                            print(f"Error writing to {target_sheet_name} A{current_row}: {e}")

            # 3. Handle extra sheets (AI_MASTER_INPUT, PRINT_CONTROL, SAP_INPUT)
            import pandas as pd
            
            if master_input_data and "AI_MASTER_INPUT" in [s.name for s in wb.sheets]:
                try:
                    df = pd.DataFrame(master_input_data)
                    wb.sheets["AI_MASTER_INPUT"].range("A1").options(index=False).value = df
                except Exception as e:
                    print(f"Error writing to AI_MASTER_INPUT: {e}")

            if print_control_data and "PRINT_CONTROL" in [s.name for s in wb.sheets]:
                try:
                    df = pd.DataFrame(print_control_data)
                    wb.sheets["PRINT_CONTROL"].range("A1").options(index=False).value = df
                except Exception as e:
                    print(f"Error writing to PRINT_CONTROL: {e}")

            if sap_input_data and "SAP_INPUT" in [s.name for s in wb.sheets]:
                try:
                    df = pd.DataFrame(sap_input_data)
                    wb.sheets["SAP_INPUT"].range("A1").options(index=False).value = df
                except Exception as e:
                    print(f"Error writing to SAP_INPUT: {e}")

            # 4. Hide unselected sheets logic removed
            # All sheets in the template will be preserved and visible natively.
            
            wb.save()
        finally:
            app.quit()
