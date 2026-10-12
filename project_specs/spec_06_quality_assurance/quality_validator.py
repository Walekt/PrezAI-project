# -*- coding: utf-8 -*-
"""Compatibility shim.

v4.4 replaces the previous QA validator with qa_validator_v2.
This module keeps the old import path used by prezAI.py.
"""

from project_specs.spec_06_quality_assurance.qa_validator_v2 import validate_pptx, print_validation_report
