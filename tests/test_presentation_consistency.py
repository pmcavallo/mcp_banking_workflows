"""
Test script for check_presentation_consistency tool.

This test verifies the new tool correctly identifies the INTENTIONAL
inconsistencies we built into the CRE_PD_Validation_Presentation.pptx:

1. Slide 3 & 6: Shows 3 property segments (v4.2 code has 4)
2. Slide 5: Shows DSCR threshold 1.20 (v4.2 code uses 1.25)

Run with: py tests/test_presentation_consistency.py
"""

import sys
import asyncio
from pathlib import Path

# Add servers directory to path
sys.path.insert(0, str(Path(__file__).parent.parent / "servers"))

from banking_filesystem_server import check_presentation_consistency
import json


async def test_presentation_consistency():
    """Test the check_presentation_consistency tool."""
    
    print("=" * 70)
    print("TESTING: check_presentation_consistency tool")
    print("=" * 70)
    print()
    
    # Test 1: Check the presentation against v4.2 SAS code
    print("Test 1: Checking CRE_PD_Validation_Presentation.pptx against CRE_PD_v4.2.sas")
    print("-" * 70)
    
    result = await check_presentation_consistency(
        pptx_filename="CRE_PD_Validation_Presentation.pptx",
        sas_filename="CRE_PD_v4.2.sas"
    )
    
    result_dict = json.loads(result)
    
    # Print source of truth
    print("\nSource of Truth (from SAS code):")
    source = result_dict.get("source_of_truth", {})
    print(f"  DSCR Threshold: {source.get('dscr_threshold')}")
    print(f"  Segment Count:  {source.get('segment_count')}")
    print(f"  Property Types: {source.get('property_types')}")
    
    # Print analysis
    print("\nAnalysis Result:")
    analysis = result_dict.get("analysis", {})
    print(f"  Status:  {analysis.get('status')}")
    print(f"  Message: {analysis.get('message')}")
    print(f"  Total Slides: {analysis.get('total_slides')}")
    print(f"  Slides with Issues: {analysis.get('slides_with_issues')}")
    
    # Print inconsistencies
    inconsistencies = result_dict.get("inconsistencies", [])
    print(f"\nInconsistencies Found: {len(inconsistencies)}")
    for inc in inconsistencies:
        print(f"  - Slide {inc['slide']}: {inc['type']}")
        print(f"    Parameter: {inc['parameter']}")
        print(f"    Presentation: {inc['presentation_value']} vs Code: {inc['code_value']}")
        print(f"    Severity: {inc['severity']}")
        print(f"    Action: {inc['recommendation']}")
        print()
    
    # Print warnings
    warnings = result_dict.get("warnings", [])
    print(f"Warnings Found: {len(warnings)}")
    for warn in warnings:
        print(f"  - Slide {warn['slide']}: {warn['type']}")
        print(f"    {warn.get('recommendation', '')}")
        print()
    
    # Verify expected issues were found
    print("-" * 70)
    print("VERIFICATION:")
    
    # Check for DSCR threshold mismatch (1.20 vs 1.25)
    dscr_found = any(
        inc.get("parameter") in ["DSCR", "DSCR (table)"] and 
        inc.get("presentation_value") == 1.2 and 
        inc.get("code_value") == 1.25
        for inc in inconsistencies
    )
    
    # Check for segment count mismatch (3 vs 4)
    segment_found = any(
        inc.get("type") == "SEGMENT_COUNT_MISMATCH" and
        inc.get("presentation_value") == 3 and
        inc.get("code_value") == 4
        for inc in inconsistencies
    )
    
    print(f"  DSCR threshold mismatch detected:  {'PASS' if dscr_found else 'FAIL'}")
    print(f"  Segment count mismatch detected:   {'PASS' if segment_found else 'FAIL'}")
    
    if dscr_found and segment_found:
        print("\n  ALL INTENTIONAL INCONSISTENCIES DETECTED!")
        test_passed = True
    else:
        print("\n  WARNING: Not all intentional inconsistencies were detected")
        test_passed = False
    
    print("=" * 70)
    
    # Test 2: Check file not found handling
    print("\nTest 2: Error handling - non-existent file")
    print("-" * 70)
    
    error_result = await check_presentation_consistency(
        pptx_filename="NonExistent.pptx",
        sas_filename="CRE_PD_v4.2.sas"
    )
    error_dict = json.loads(error_result)
    
    if "error" in error_dict:
        print(f"  Error handling works correctly: {error_dict['error'][:50]}...")
        print("  PASS")
    else:
        print("  FAIL - Expected error for non-existent file")
        test_passed = False
    
    print("=" * 70)
    
    return test_passed


if __name__ == "__main__":
    result = asyncio.run(test_presentation_consistency())
    
    print()
    if result:
        print("ALL TESTS PASSED")
        sys.exit(0)
    else:
        print("SOME TESTS FAILED")
        sys.exit(1)
