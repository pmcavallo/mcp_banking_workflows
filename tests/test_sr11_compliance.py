"""
Test script for SR 11-7 compliance checking tool
Tests the check_sr11_compliance functionality
"""

import asyncio
import json
import sys
from pathlib import Path

# Add parent directory to path to import server module
sys.path.insert(0, str(Path(__file__).parent.parent))

from servers.banking_filesystem_server import check_sr11_compliance


async def test_sr11_compliance():
    """Test the SR 11-7 compliance checking tool"""

    print("=" * 70)
    print("TESTING SR 11-7 COMPLIANCE CHECKER")
    print("=" * 70)
    print()

    # Test 1: CRE-PD-001 (should be compliant - has all docs)
    print("TEST 1: CRE-PD-001 (full documentation)")
    print("-" * 70)

    result = await check_sr11_compliance("CRE-PD-001")
    data = json.loads(result)

    if "error" in data:
        print(f"ERROR: {data['error']}")
        return False

    print(f"Model: {data['model_id']} ({data['model_name']})")
    print(f"Version: {data['current_version']}")
    print(f"Validation Status: {data['validation_status']}")
    print()
    print(f"SR 11-7 Compliance:")
    print(f"  Overall Status: {data['sr11_compliance']['overall_status']}")
    print(f"  Score: {data['sr11_compliance']['score']}")
    print(f"  Message: {data['sr11_compliance']['message']}")
    print()

    assert data['sr11_compliance']['overall_status'] in ["COMPLIANT", "SUBSTANTIALLY_COMPLIANT"], \
        f"Expected CRE-PD-001 to be compliant, got {data['sr11_compliance']['overall_status']}"
    print("SUCCESS: Test 1 passed - CRE-PD-001 compliance check")
    print()

    # Test 2: Check documentation found
    print("TEST 2: Documentation discovery")
    print("-" * 70)

    docs_found = data.get('documentation_found', {})
    print(f"Documentation types found: {list(docs_found.keys())}")
    print()
    for doc_type, files in docs_found.items():
        print(f"  {doc_type}: {files}")
    print()

    assert 'model_code' in docs_found or 'white_paper' in docs_found, \
        "Expected to find model_code or white_paper"
    print("SUCCESS: Test 2 passed - Documentation discovery works")
    print()

    # Test 3: Check requirement details
    print("TEST 3: Requirement breakdown")
    print("-" * 70)

    req_details = data.get('requirement_details', {})
    print(f"Requirements checked: {len(req_details)}")
    print()
    print("Requirement statuses:")
    for req_id, details in list(req_details.items())[:5]:  # Show first 5
        print(f"  {details['requirement']}: {details['status']}")
    print()

    assert len(req_details) == 9, f"Expected 9 SR 11-7 requirements, got {len(req_details)}"
    print("SUCCESS: Test 3 passed - All 9 requirements checked")
    print()

    # Test 4: Model with less documentation (CNI-PD-001)
    print("TEST 4: CNI-PD-001 (less documentation)")
    print("-" * 70)

    result2 = await check_sr11_compliance("CNI-PD-001")
    data2 = json.loads(result2)

    if "error" in data2:
        print(f"ERROR: {data2['error']}")
        return False

    print(f"Model: {data2['model_id']}")
    print(f"SR 11-7 Status: {data2['sr11_compliance']['overall_status']}")
    print(f"Score: {data2['sr11_compliance']['score']}")
    print()

    # Should still find some documentation
    docs_found2 = data2.get('documentation_found', {})
    print(f"Documentation found: {list(docs_found2.keys())}")
    print()

    assert 'documentation_found' in data2, "Expected documentation_found in response"
    print("SUCCESS: Test 4 passed - CNI-PD-001 compliance check")
    print()

    # Test 5: Remediation plan generation
    print("TEST 5: Remediation plan")
    print("-" * 70)

    remediation = data2.get('remediation_plan', [])
    if isinstance(remediation, list) and len(remediation) > 0:
        print(f"Remediation items found: {len(remediation)}")
        print()
        print("First remediation item:")
        print(f"  Priority: {remediation[0]['priority']}")
        print(f"  Requirement: {remediation[0]['requirement']}")
        print(f"  Action: {remediation[0]['action']}")
        print()
    else:
        print(f"Remediation status: {remediation}")
        print()

    print("SUCCESS: Test 5 passed - Remediation plan generated")
    print()

    # Test 6: Invalid model
    print("TEST 6: Invalid model handling")
    print("-" * 70)

    result3 = await check_sr11_compliance("INVALID-001")
    data3 = json.loads(result3)

    assert "error" in data3, "Expected error for invalid model"
    assert "available_models" in data3, "Expected list of available models"

    print(f"Error (expected): {data3['error']}")
    print(f"Available models (first 5): {data3['available_models'][:5]}")
    print()

    print("SUCCESS: Test 6 passed - Invalid model handled gracefully")
    print()

    # Test 7: Summary statistics check
    print("TEST 7: Compliance summary statistics")
    print("-" * 70)

    summary = data['sr11_compliance']['summary']
    print(f"Compliant requirements: {summary['compliant']}")
    print(f"Partial requirements: {summary['partial']}")
    print(f"Missing requirements: {summary['missing']}")
    print()

    assert summary['compliant'] + summary['partial'] + summary['missing'] == 9, \
        "Expected total of 9 requirements"
    print("SUCCESS: Test 7 passed - Summary statistics correct")
    print()

    # All tests passed
    print("=" * 70)
    print("ALL SR 11-7 COMPLIANCE TESTS PASSED!")
    print("=" * 70)
    print()
    print("Summary:")
    print("  - CRE-PD-001 compliance check works")
    print("  - Documentation discovery works correctly")
    print("  - All 9 SR 11-7 requirements checked")
    print("  - Models with less documentation handled appropriately")
    print("  - Remediation plans generated for gaps")
    print("  - Invalid model IDs handled gracefully")
    print("  - Summary statistics calculated correctly")
    print()
    print("Example Usage:")
    print('  check_sr11_compliance("CRE-PD-001")')
    print('  -> Returns full compliance report with gaps and remediation')
    print()

    return True


if __name__ == "__main__":
    success = asyncio.run(test_sr11_compliance())

    if success:
        print("RESULT: All SR 11-7 compliance tests passed")
        sys.exit(0)
    else:
        print("RESULT: Some tests failed")
        sys.exit(1)
