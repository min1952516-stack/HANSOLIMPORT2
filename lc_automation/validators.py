class Validator:
    def __init__(self, field_definitions):
        self.field_definitions = field_definitions

    def validate_extracted_fields(self, extracted_fields):
        """
        Validates extracted fields against field_definitions.
        Returns a list of missing required fields and any warnings.
        """
        missing_required = []
        warnings = []

        for category, fields in self.field_definitions.items():
            if not isinstance(fields, dict):
                continue
            
            for field_key, field_info in fields.items():
                is_required = field_info.get("required", False)
                description = field_info.get("description", field_key)
                
                value = extracted_fields.get(field_key)
                
                if is_required and not value:
                    missing_required.append(f"Missing required field: {description} ({field_key})")
                elif not value:
                    warnings.append(f"Missing optional field: {description} ({field_key})")
                    
        return {
            "is_valid": len(missing_required) == 0,
            "errors": missing_required,
            "warnings": warnings
        }

    def assess_risk(self, detected_clauses):
        """
        Calculates an overall risk score based on detected clauses.
        """
        risk_score = 0
        high_risk_clauses = []
        
        for clause in detected_clauses:
            level = clause.get("risk_level", "low").lower()
            if level == "high":
                risk_score += 3
                high_risk_clauses.append(clause.get("clause_type"))
            elif level == "medium":
                risk_score += 2
            elif level == "low":
                risk_score += 1
                
        return {
            "score": risk_score,
            "high_risk_detected": len(high_risk_clauses) > 0,
            "high_risk_details": high_risk_clauses
        }
