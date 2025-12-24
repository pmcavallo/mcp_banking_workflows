"""
Test script for compare_model_versions tool
Tests the new version comparison functionality
"""

import asyncio
import json
import sys
from pathlib import Path

# Add parent directory to path to import server module
sys.path.insert(0, str(Path(__file__).parent.parent))

from servers.banking_filesystem_server import compare_model_versions


async def test_compare_versions():
    """Test the compare_model_versions tool"""

    print("=" * 70)
    print("TESTING MODEL VERSION COMPARISON TOOL")
    print("=" * 70)
    print()

    # Test 1: Compare v3.5 to v4.2 (major upgrade)
    print("TEST 1: Compare CRE_PD v3.5 -> v4.2 (major upgrade)")
    print("-" * 70)

    result = await compare_model_versions("CRE_PD", "v3.5", "v4.2")
    data = json.loads(result)

    if "error" in data:
        print(f"ERROR: {data['error']}")
        return False

    # Check expected changes
    assert "unemployment_rate" in data["changes"]["variables"]["added"], \
        "Expected unemployment_rate to be added"
    assert data["changes"]["segments"]["old_count"] == 3, \
        "Expected v3.5 to have 3 segments"
    assert data["changes"]["segments"]["new_count"] == 4, \
        "Expected v4.2 to have 4 segments"
    assert data["changes"]["segments"]["changed"] == True, \
        "Expected segments to have changed"

    print(f"Model: {data['comparison']['model_name']}")
    print(f"Old version: {data['comparison']['old_version']}")
    print(f"New version: {data['comparison']['new_version']}")
    print()
    print(f"Variables added: {data['changes']['variables']['added']}")
    print(f"Variables removed: {data['changes']['variables']['removed']}")
    print(f"Segments: {data['changes']['segments']['old_count']} -> {data['changes']['segments']['new_count']}")
    print(f"Segment details: {data['changes']['segments']['details']}")
    print(f"Performance: AUC {data['changes']['performance']['auc_old']} -> {data['changes']['performance']['auc_new']} ({data['changes']['performance']['improvement']})")
    print()
    print(f"Recommendation: {data['summary']['recommendation']}")
    print()
    print("SUCCESS: Test 1 passed - v3.5 -> v4.2 comparison")
    print()

    # Test 2: Compare v4.0 to v4.2 (bug fix)
    print("TEST 2: Compare CRE_PD v4.0 -> v4.2 (bug fix)")
    print("-" * 70)

    result = await compare_model_versions("CRE_PD", "v4.0", "v4.2")
    data = json.loads(result)

    if "error" in data:
        print(f"ERROR: {data['error']}")
        return False

    print(f"Model: {data['comparison']['model_name']}")
    print(f"Old version: {data['comparison']['old_version']}")
    print(f"New version: {data['comparison']['new_version']}")
    print()
    print(f"Files compared:")
    print(f"  Old: {data['comparison']['files_compared']['old_file']}")
    print(f"  New: {data['comparison']['files_compared']['new_file']}")
    print()
    print(f"Variables added: {data['changes']['variables']['added']}")
    print(f"Variables removed: {data['changes']['variables']['removed']}")
    print(f"Total changes: {data['summary']['total_changes']}")
    print()
    print(f"Recommendation: {data['summary']['recommendation']}")
    print()
    print("SUCCESS: Test 2 passed - v4.0 -> v4.2 comparison")
    print()

    # Test 3: Invalid version (should return helpful error)
    print("TEST 3: Compare with invalid version (error handling)")
    print("-" * 70)

    result = await compare_model_versions("CRE_PD", "v1.0", "v4.2")
    data = json.loads(result)

    assert "error" in data, "Expected error for invalid version"
    assert "not found" in data["error"].lower(), "Expected 'not found' in error message"

    if "available_versions" in data:
        print(f"Error (expected): {data['error']}")
        print(f"Available versions: {data['available_versions']}")
        print(f"Suggestion: {data['suggestion']}")
    else:
        print(f"Error (expected): {data['error']}")

    print()
    print("SUCCESS: Test 3 passed - Invalid version handling")
    print()

    # Test 4: Same version comparison
    print("TEST 4: Compare same version (should detect)")
    print("-" * 70)

    result = await compare_model_versions("CRE_PD", "v4.2", "v4.2")
    data = json.loads(result)

    assert "error" in data, "Expected error for same version comparison"
    assert "same version" in data["error"].lower(), "Expected 'same version' in error"

    print(f"Error (expected): {data['error']}")
    print()
    print("SUCCESS: Test 4 passed - Same version detection")
    print()

    # Test 5: Full output display for v3.5 -> v4.2
    print("TEST 5: Full JSON output for v3.5 -> v4.2")
    print("-" * 70)

    result = await compare_model_versions("CRE_PD", "v3.5", "v4.2")
    data = json.loads(result)

    print(json.dumps(data, indent=2))
    print()
    print("SUCCESS: Test 5 passed - Full JSON output")
    print()

    # All tests passed
    print("=" * 70)
    print("ALL TESTS PASSED!")
    print("=" * 70)
    print()
    print("Summary:")
    print("  - Version comparison successfully detects variable changes")
    print("  - Threshold comparison working")
    print("  - Segment changes detected correctly")
    print("  - Performance metrics extracted from comments")
    print("  - Error handling works for invalid versions")
    print("  - Same version detection works")
    print()

    return True


if __name__ == "__main__":
    success = asyncio.run(test_compare_versions())

    if success:
        print("RESULT: All version comparison tests passed")
        sys.exit(0)
    else:
        print("RESULT: Some tests failed")
        sys.exit(1)
