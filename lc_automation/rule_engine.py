import re
import yaml
import os

class RuleEngine:
    def __init__(self, config_dir):
        self.config_dir = config_dir
        self.field_definitions = self._load_yaml("field_definitions.yaml")
        self.clause_patterns = self._load_yaml("clause_patterns.yaml")

    def _load_yaml(self, filename):
        path = os.path.join(self.config_dir, filename)
        with open(path, 'r', encoding='utf-8') as f:
            return yaml.safe_load(f)

    def extract_fields(self, swift_data):
        """
        Extracts fields based on field_definitions.yaml.
        """
        extracted = {}
        
        for category, fields in self.field_definitions.items():
            if not isinstance(fields, dict):
                continue
                
            for field_key, field_info in fields.items():
                source_tags = field_info.get("source_tag")
                if not isinstance(source_tags, list):
                    source_tags = [source_tags]
                
                # Check for multiple possible tags like "42a / 42A"
                resolved_tags = []
                for st in source_tags:
                    if " / " in st:
                        resolved_tags.extend([t.strip().upper() for t in st.split("/")])
                    else:
                        resolved_tags.append(st.strip().upper())
                
                # Extract value
                value = None
                for tag in resolved_tags:
                    if tag in swift_data:
                        val = swift_data[tag]
                        # If list of values, join them
                        if isinstance(val, list):
                            val_str = "\n".join(val)
                        else:
                            val_str = str(val)
                            
                        # Special split logic for 50 and 59
                        if tag in ["50", "59"]:
                            lines = [line.strip() for line in val_str.split("\n") if line.strip()]
                            if lines:
                                if field_key in ["applicant_name", "beneficiary_name"]:
                                    value = lines[0]
                                elif field_key in ["applicant_address", "beneficiary_address"]:
                                    value = "\n".join(lines[1:])
                                else:
                                    value = val_str
                        else:
                            value = val_str
                        break # Stop after finding the first matching tag
                
                extracted[field_key] = value
                
        return extracted

    def detect_clauses(self, swift_data):
        """
        Detects specific Bangladesh clauses in text fields (like 45A, 46A, 47A) 
        using regex patterns defined in clause_patterns.yaml.
        """
        # Combine text from typical descriptive fields
        text_to_search = ""
        for tag in ["45A", "46A", "47A"]:
            if tag in swift_data:
                val = swift_data[tag]
                if isinstance(val, list):
                    text_to_search += "\n" + "\n".join(val)
                else:
                    text_to_search += "\n" + val
                    
        detected_clauses = []
        patterns = self.clause_patterns.get("patterns", [])
        
        for pattern_info in patterns:
            regex_str = pattern_info.get("regex")
            if not regex_str:
                continue
                
            match = re.search(regex_str, text_to_search)
            if match:
                # Capture the extracted values if any (e.g., HS code, TIN number)
                extracted_values = match.groups()
                detected_clauses.append({
                    "clause_type": pattern_info.get("clause_type"),
                    "risk_level": pattern_info.get("risk_level"),
                    "recommended_wording": pattern_info.get("recommended_wording"),
                    "matched_text": match.group(0),
                    "extracted_values": extracted_values
                })
                
        return detected_clauses

    def smart_transform_clause(self, raw_text):
        """
        Transforms a raw LC clause into a 'WE CERTIFY THAT ...' format
        by stripping document demands and tweaking verbs.
        """
        # Clean up newlines and extra spaces
        text = " ".join([line.strip() for line in raw_text.split("\n") if line.strip()])
        if not text:
            return ""
            
        # 1. Strip leading numbering like "01.", "a)", "-", "1)"
        text = re.sub(r'^[0-9a-zA-Z]{1,2}[\.\)]\s*', '', text).strip()
        text = re.sub(r'^-\s*', '', text).strip()
        
        # 2. Look for transition keywords
        transitions = [
            r'CERTIFYING THAT\s+', r'CERTIFYING\s+', 
            r'STATING THAT\s+', r'STATING\s+', 
            r'SHOWING THAT\s+', r'SHOWING\s+', 
            r'EVIDENCING THAT\s+', r'EVIDENCING\s+',
            r'TO THE EFFECT THAT\s+', r'INDICATING THAT\s+', r'INDICATING\s+'
        ]
        
        extracted_core = text
        for t in transitions:
            match = re.search(t, text, re.IGNORECASE)
            if match:
                # Extract everything after the keyword
                extracted_core = text[match.end():].strip()
                break
                
        # 3. Fix verbs
        # e.g., "PACKING SHOULD BE EXPORT STANDARD" -> "PACKING IS EXPORT STANDARD"
        verb_replacements = {
            r'\bSHOULD BE\b': 'IS',
            r'\bMUST BE\b': 'IS',
            r'\bSHALL BE\b': 'IS',
            r'\bTO BE\b': 'ARE'  # e.g., "MERCHANDISE TO BE OF..." -> "MERCHANDISE ARE OF..."
        }
        
        for k, v in verb_replacements.items():
            extracted_core = re.sub(k, v, extracted_core, flags=re.IGNORECASE)
            
        # 4. Prepend "WE CERTIFY THAT "
        # Ensure the first letter is capitalized
        if extracted_core:
            extracted_core = extracted_core[0].upper() + extracted_core[1:]
        
        final_clause = f"WE CERTIFY THAT {extracted_core}"
        
        # Strip trailing dot if present and add one
        if final_clause.endswith('.'):
            final_clause = final_clause[:-1]
        final_clause += "."
        
        return final_clause
        
    def generate_html_diff(self, old_text, new_text):
        """
        Generates an HTML diff highlighting additions and deletions using difflib.
        """
        import difflib
        
        # Clean up old_text to be single-line for better diffing visually
        old_text_clean = " ".join([line.strip() for line in old_text.split("\n") if line.strip()])
        
        # We compare word by word for better readability
        # Split by spaces, but keep spaces attached to words
        old_words = re.split(r'(\s+)', old_text_clean)
        new_words = re.split(r'(\s+)', new_text)
        
        matcher = difflib.SequenceMatcher(None, old_words, new_words)
        
        html_parts = []
        for tag, i1, i2, j1, j2 in matcher.get_opcodes():
            if tag == 'equal':
                html_parts.append("".join(old_words[i1:i2]))
            elif tag == 'delete':
                deleted = "".join(old_words[i1:i2])
                html_parts.append(f'<del style="color: gray; text-decoration: line-through;">{deleted}</del>')
            elif tag == 'insert':
                inserted = "".join(new_words[j1:j2])
                html_parts.append(f'<ins style="color: red; background-color: yellow; font-weight: bold; text-decoration: none;">{inserted}</ins>')
            elif tag == 'replace':
                deleted = "".join(old_words[i1:i2])
                inserted = "".join(new_words[j1:j2])
                html_parts.append(f'<del style="color: gray; text-decoration: line-through;">{deleted}</del>')
                html_parts.append(f'<ins style="color: red; background-color: yellow; font-weight: bold; text-decoration: none;">{inserted}</ins>')
                
        html_result = "".join(html_parts)
        return f'<div style="background-color: #f8f9fa; padding: 10px; border-radius: 5px; border: 1px solid #ddd; margin-bottom: 5px; font-family: monospace; font-size: 0.9em; line-height: 1.5; white-space: pre-wrap; word-wrap: break-word;">{html_result}</div>'
