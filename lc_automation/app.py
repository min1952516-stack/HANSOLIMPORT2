import streamlit as st
import pandas as pd
import os
import tempfile
import traceback

from lc_parser import parse_lc_file
from excel_writer import ExcelWriter
from rule_engine import RuleEngine

# Config directory and template path
CONFIG_DIR = os.path.join(os.path.dirname(__file__), "config")
# 상위 폴더(루트)를 기준으로 템플릿 경로 설정 (다른 PC에서도 작동하도록)
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TEMPLATE_PATH = os.path.join(BASE_DIR, "방글라데시 LC 빈양식.xls")

def main():
    st.set_page_config(page_title="방글라데시 L/C 자동화 도구", layout="wide")
    st.title("방글라데시 L/C 자동화 도구 (INPUT 시트 자동 맵핑)")
    
    st.markdown("""
    안티그래비티 등을 통해 **추출된 L/C 엑셀 파일**(예: `2026020045.xlsx`)을 업로드하면,
    자동으로 데이터를 분석하여 기본 `방글라데시 LC 빈양식.xls`의 **INPUT 시트**에 맞게 데이터를 매핑합니다.
    """)

    col1, col2 = st.columns(2)
    
    with col1:
        st.subheader("1. 데이터 파일 업로드")
        lc_file = st.file_uploader("L/C 분석 엑셀 파일 업로드 (.xlsx)", type=["xls", "xlsx"])
        
    if lc_file is not None:
        import hashlib
        file_hash = hashlib.md5(lc_file.getvalue()).hexdigest()
        
        if st.session_state.get('parsed_file_hash') != file_hash:
            try:
                with st.spinner("엑셀 파일 파싱 중..."):
                    extracted_fields, swift_dict_raw = parse_lc_file(lc_file)
                    
                    # Rule engine processing
                    rule_engine = RuleEngine(CONFIG_DIR)
                    st.session_state['detected_clauses'] = rule_engine.detect_clauses(swift_dict_raw)
                    st.session_state['swift_dict_raw'] = swift_dict_raw
                    st.session_state['extracted_fields'] = extracted_fields
                    st.session_state['parsed_file_hash'] = file_hash
                    
            except Exception as e:
                st.error(f"파일 파싱 오류: {e}")
                st.code(traceback.format_exc())
                return
                
        extracted_fields = st.session_state['extracted_fields']
        swift_dict_raw = st.session_state['swift_dict_raw']
            
        with col2:
            st.subheader("2. 분석 결과 요약")
            st.success("데이터 추출이 완료되었습니다.")
            st.info(f"파싱된 데이터 항목 수: {len(extracted_fields)}개")

        st.subheader("3. 추출 데이터 검토 및 수정")
        
        # Build DataFrame for extracted fields
        df_fields_list = []
        # 한국어 라벨 매핑 (UI 표시용)
        field_labels = {
            'lc_no': 'L/C 번호',
            'lc_issue_date': 'L/C 발행일',
            'invoice_no': '인보이스 번호',
            'invoice_date': '인보이스 날짜',
            
            'applicant_name': 'Applicant (신청인) 이름',
            'applicant_address_1': 'Applicant 주소 1',
            'applicant_address_2': 'Applicant 주소 2',
            'applicant_address_3': 'Applicant 주소 3',
            'applicant_address_4': 'Applicant 주소 4',
            'applicant_address_5': 'Applicant 주소 5',
            
            'beneficiary_name': 'Beneficiary (수익자) 이름',
            'beneficiary_address_1': 'Beneficiary 주소 1',
            'beneficiary_address_2': 'Beneficiary 주소 2',
            'beneficiary_address_3': 'Beneficiary 주소 3',
            
            'issuing_bank_swift': 'Issuing Bank (발행은행) SWIFT',
            'issuing_bank_name': 'Issuing Bank 이름',
            'issuing_bank_address_1': 'Issuing Bank 주소 1',
            'issuing_bank_address_2': 'Issuing Bank 주소 2',
            'issuing_bank_address_3': 'Issuing Bank 주소 3',
            'issuing_bank_address_4': 'Issuing Bank 주소 4',
            'issuing_bank_address_5': 'Issuing Bank 주소 5',
            
            'notify_party_name': 'Notify Party 이름',
            'notify_party_address_1': 'Notify Party 주소 1',
            'notify_party_address_2': 'Notify Party 주소 2',
            'notify_party_address_3': 'Notify Party 주소 3',
            'notify_party_address_4': 'Notify Party 주소 4',
            'notify_party_address_5': 'Notify Party 주소 5',
            
            'port_of_loading': '선적항 (Port of Loading)',
            'final_destination': '도착항 (Final Destination)',
            'vessel_name': '선박명 (Vessel Name)',
            'shipment_date': '선적일 (Shipment Date)',
        }
        for i in range(15):
            field_labels[f'description_of_goods_{i+1}'] = f'상품 명세 {i+1} (Description of Goods {i+1})'
        
        # UI Display Order based on logical grouping
        ordered_display_keys = [
            'lc_no', 'lc_issue_date', 'invoice_no', 'invoice_date',
            'applicant_name', 'applicant_address_1', 'applicant_address_2', 'applicant_address_3', 'applicant_address_4', 'applicant_address_5',
            'notify_party_name', 'notify_party_address_1', 'notify_party_address_2', 'notify_party_address_3', 'notify_party_address_4', 'notify_party_address_5',
            'beneficiary_name', 'beneficiary_address_1', 'beneficiary_address_2', 'beneficiary_address_3',
            'issuing_bank_swift', 'issuing_bank_name', 'issuing_bank_address_1', 'issuing_bank_address_2', 'issuing_bank_address_3', 'issuing_bank_address_4', 'issuing_bank_address_5',
            'port_of_loading', 'final_destination', 'vessel_name', 'shipment_date'
        ] + [f'description_of_goods_{i+1}' for i in range(15)]
        
        for key in ordered_display_keys:
            val = extracted_fields.get(key, '')
            df_fields_list.append({
                "항목 ID": key,
                "항목명": field_labels.get(key, key),
                "추출된 값": val,
                "최종 입력 값": val,
                "검토 상태": "검토 필요"
            })
            
        # Add any extra fields that might not be in ordered_display_keys
        for key, val in extracted_fields.items():
            if key not in ordered_display_keys and not key.startswith("certi_clause_"):
                df_fields_list.append({
                    "항목 ID": key,
                    "항목명": field_labels.get(key, key),
                    "추출된 값": val,
                    "최종 입력 값": val,
                    "검토 상태": "검토 필요"
                })
        df_fields = pd.DataFrame(df_fields_list)
        
        # Interactive Editor
        st.write("아래 표에서 '최종 입력 값'이나 '검토 상태'를 직접 수정할 수 있습니다:")
        edited_fields_df = st.data_editor(
            df_fields, 
            column_config={
                "검토 상태": st.column_config.SelectboxColumn(
                    "검토 상태",
                    help="데이터 검토 상태",
                    width="medium",
                    options=["검토 필요", "승인 완료", "수정됨"],
                    required=True,
                ),
                "항목 ID": st.column_config.Column(disabled=True),
                "항목명": st.column_config.Column(disabled=True),
                "추출된 값": st.column_config.Column(disabled=True)
            },
            hide_index=True,
            use_container_width=True,
            key="fields_editor"
        )
        
        st.subheader("4. 특수 서류 조건 (46A/47A) 검토 및 조항 생성")
        st.markdown("규칙 엔진이 원문에서 자동으로 찾아낸 특수 조항 초안입니다. **필요에 따라 직접 수정하시거나 빈칸에 추가 조항을 입력하세요.**")
        
        # Display Raw Text
        with st.expander("원본 46A / 47A 텍스트 보기 (항목별 개별 복사 가능)", expanded=True):
            swift_dict_raw = st.session_state.get('swift_dict_raw', {})
            has_data = False
            
            def split_into_clauses(text_list):
                clauses = []
                current_clause = []
                for line in text_list:
                    line_str = str(line).strip()
                    if line_str in ["", ".", "-"]:
                        if current_clause:
                            clauses.append("\n".join(current_clause))
                            current_clause = []
                    else:
                        current_clause.append(line_str)
                if current_clause:
                    clauses.append("\n".join(current_clause))
                return clauses
                
            for tag in ["46A", "47A"]:
                if tag in swift_dict_raw:
                    has_data = True
                    st.markdown(f"#### [{tag}] 원문")
                    val = swift_dict_raw[tag]
                    
                    if isinstance(val, list):
                        clauses = split_into_clauses(val)
                        for idx, clause in enumerate(clauses):
                            # Use text_area so Ctrl+C doesn't trigger Streamlit's 'c' clear cache shortcut
                            # Calculate approximate height based on line count (min 68, ~24px per line)
                            line_count = clause.count('\n') + 1
                            box_height = max(68, line_count * 24 + 40)
                            st.text_area(f"항목 {idx+1}", value=clause, height=box_height, key=f"raw_{tag}_{idx}", label_visibility="collapsed")
                    else:
                        st.text_area(f"{tag} 원문", value=str(val), height=100, key=f"raw_{tag}_single", label_visibility="collapsed")
                        
            if not has_data:
                st.info("46A 또는 47A 원문 데이터가 없습니다.")
            
        # Clause Inputs
        st.write("### CERTI 적용 조항 (INPUT 시트 B30~B39 매핑)")
        
        # Initialize clauses in session_state if not present
        if 'custom_clauses' not in st.session_state or st.session_state.get('last_uploaded_file') != lc_file.name:
            st.session_state['last_uploaded_file'] = lc_file.name
            
            initial_clauses = []
            diff_htmls = []
            
            detected_clauses = st.session_state.get('detected_clauses', [])
            rule_engine = RuleEngine(CONFIG_DIR)
            
            # Get all raw clauses
            all_raw_clauses = []
            for tag in ["46A", "47A"]:
                if tag in swift_dict_raw:
                    val = swift_dict_raw[tag]
                    if isinstance(val, list):
                        all_raw_clauses.extend(split_into_clauses(val))
                    else:
                        all_raw_clauses.append(str(val))
                        
            for raw_clause in all_raw_clauses:
                wording = ""
                # Check if regex detected something specific (like HS Code)
                for dc in detected_clauses:
                    if dc.get("matched_text") and dc["matched_text"] in raw_clause:
                        wording = dc.get("recommended_wording", "")
                        extracted = dc.get("extracted_values", [])
                        if "{hs_code}" in wording and len(extracted) > 1:
                            wording = wording.replace("{hs_code}", extracted[1])
                        elif "{tin_no}" in wording and len(extracted) > 1:
                            wording = wording.replace("{tin_type}", extracted[0]).replace("{tin_no}", extracted[1])
                        break
                        
                if not wording:
                    wording = rule_engine.smart_transform_clause(raw_clause)
                    
                if wording:
                    initial_clauses.append(wording)
                    diff_html = rule_engine.generate_html_diff(raw_clause, wording)
                    diff_htmls.append(diff_html)
            
            # Pad to at least 10 slots
            while len(initial_clauses) < 10:
                initial_clauses.append("")
                diff_htmls.append("")
                
            st.session_state['custom_clauses'] = initial_clauses
            st.session_state['diff_htmls'] = diff_htmls
            
        edited_clauses = []
        clause_targets = []
        diff_list = st.session_state.get('diff_htmls', [])
        
        # Initialize targets in session state
        if 'clause_targets' not in st.session_state or len(st.session_state['clause_targets']) != len(st.session_state['custom_clauses']):
            # Default to CERTI (1) if there's text, otherwise None
            st.session_state['clause_targets'] = ["CERTI (1)" if c.strip() else "선택 안 함" for c in st.session_state['custom_clauses']]
            
        target_options = [
            "선택 안 함", 
            "CERTI (1)", "CERTI (2)", "CERTI (3)", "CERTI (4)", "CERTI (5)", 
            "CERTI (6)", "CERTI (7)", "CERTI (8)", "CERTI (9)",
            "SA보험", 
            "E-MAIL (1)", "E-MAIL (2)", 
            "DHL (1)", "DHL (2)", 
            "FAX (1)", "FAX (2)",
            "B/L", "CI", "PL", "선사써티", "STUFFING LIST"
        ]
        
        for i in range(len(st.session_state['custom_clauses'])):
            st.markdown("---")
            if i < len(diff_list) and diff_list[i]:
                st.markdown(f"**[조항 {i+1} 변환 내역]**")
                st.markdown(diff_list[i], unsafe_allow_html=True)
                
            col1, col2 = st.columns([1, 5])
            with col1:
                current_target = st.session_state['clause_targets'][i]
                if current_target not in target_options:
                    target_options.append(current_target)
                target_idx = target_options.index(current_target) if current_target in target_options else 0
                
                selected_target = st.selectbox(f"적용 시트 (조항 {i+1})", options=target_options, index=target_idx, key=f"target_select_{i}")
                clause_targets.append(selected_target)
                
            with col2:
                val = st.text_area(f"조항 {i+1}", value=st.session_state['custom_clauses'][i], height=100, key=f"clause_input_{i}", label_visibility="collapsed")
                edited_clauses.append(val)
            
        if st.button("➕ 조항 추가하기"):
            if len(st.session_state['custom_clauses']) < 30:
                st.session_state['custom_clauses'].append("")
                st.session_state['clause_targets'].append("선택 안 함")
                st.rerun()
            else:
                st.warning("최대 30개까지만 추가할 수 있습니다.")
                
        # Update session state with edited values to preserve them on rerun
        st.session_state['custom_clauses'] = edited_clauses
        st.session_state['clause_targets'] = clause_targets
            
        st.subheader("5. 결과물 생성")
        
        if not os.path.exists(TEMPLATE_PATH):
            st.error(f"템플릿 파일을 찾을 수 없습니다: {TEMPLATE_PATH}\n\n경로를 확인해주세요.")
            return

        if st.button("최종 엑셀 생성 및 저장", type="primary"):
            try:
                with st.spinner("엑셀 파일 생성 중 (xlwings 백그라운드 작업)..."):
                    # Extract final values back into dictionary
                    final_fields = {}
                    
                    for _, row in edited_fields_df.iterrows():
                        final_fields[row["항목 ID"]] = row["최종 입력 값"]
                        
                    # Add custom clauses (still map to INPUT B30~B59 as a fallback/record)
                    for i, clause_val in enumerate(edited_clauses):
                        final_fields[f"certi_clause_{i+1}"] = clause_val
                        
                    # 바탕화면 작업 폴더가 아닌, 프로그램이 실행된 폴더 하위에 '결과물' 폴더 생성
                    output_dir = os.path.join(BASE_DIR, "결과물")
                    os.makedirs(output_dir, exist_ok=True)
                    
                    # Output path
                    safe_lc_no = str(final_fields.get('lc_no', 'LC')).strip().replace('\n', '').replace('\r', '')
                    output_filename = f"결과물_{safe_lc_no}.xls"
                    output_path = os.path.join(output_dir, output_filename)
                    
                    # Write Excel
                    writer = ExcelWriter(CONFIG_DIR, TEMPLATE_PATH)
                    writer.write_output(
                        output_path, 
                        final_fields, 
                        edited_clauses, 
                        clause_targets=clause_targets,
                        master_input_data=None, 
                        print_control_data=None, 
                        sap_input_data=None
                    )
                    
                    st.success(f"🎉 파일이 성공적으로 생성되었습니다!\n\n저장 위치: **{output_path}**\n\n(바탕화면의 '방글라데시 LC자동화\결과물' 폴더를 확인해 주세요.)")
                        
            except Exception as e:
                st.error(f"결과물 생성 중 오류 발생: {e}")
                st.code(traceback.format_exc())

if __name__ == "__main__":
    main()
