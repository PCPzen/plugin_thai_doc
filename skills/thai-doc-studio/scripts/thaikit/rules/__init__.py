"""Rule engine package for Thai Doc Studio v2.1."""
from .registry import Finding, RuleDef, RULES, generate_rules_catalog_md, run_all_xml_rules

__all__ = ["Finding", "RuleDef", "RULES", "generate_rules_catalog_md", "run_all_xml_rules"]
