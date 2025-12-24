"""
Test script for map_model_dependencies tool
Tests dependency analysis functionality
"""

import asyncio
import json
import sys
from pathlib import Path

# Add parent directory to path to import server module
sys.path.insert(0, str(Path(__file__).parent.parent))

from servers.banking_filesystem_server import map_model_dependencies


async def test_dependency_mapping():
    """Test the map_model_dependencies tool"""

    print("=" * 70)
    print("TESTING MODEL DEPENDENCY MAPPING TOOL")
    print("=" * 70)
    print()

    # Test 1: Full graph summary
    print("TEST 1: Full dependency graph summary")
    print("-" * 70)

    result = await map_model_dependencies()
    data = json.loads(result)

    if "error" in data:
        print(f"ERROR: {data['error']}")
        return False

    assert data["total_models"] == 16, f"Expected 16 models, got {data['total_models']}"
    assert data["source_models"]["count"] >= 7, "Expected at least 7 source models"

    print(f"Total models: {data['total_models']}")
    print(f"Source models (no dependencies): {data['source_models']['count']}")
    print(f"  Models: {', '.join(data['source_models']['models'][:5])}...")
    print(f"Dependent models: {data['dependent_models']['count']}")
    print()
    print(f"Most impactful models (most downstream consumers):")
    for model in data['most_impactful_models'][:3]:
        print(f"  {model['model_id']}: {model['downstream_count']} consumers")
    print()

    print("SUCCESS: Test 1 passed - Full graph summary generated")
    print()

    # Test 2: CRE-PD downstream analysis
    print("TEST 2: CRE-PD-001 downstream analysis")
    print("-" * 70)

    result = await map_model_dependencies("CRE-PD-001", analysis_type="downstream")
    data = json.loads(result)

    if "error" in data:
        print(f"ERROR: {data['error']}")
        return False

    assert "downstream_dependencies" in data, "Expected downstream_dependencies in response"
    assert "CECL-CRE-001" in data["downstream_dependencies"]["direct"]["models"], \
        "Expected CECL-CRE-001 to consume CRE-PD"

    print(f"Model: {data['model_id']} ({data['model_name']})")
    print(f"Validation Status: {data['validation_status']}")
    print()
    print(f"Direct downstream consumers: {data['downstream_dependencies']['direct']['count']}")
    print(f"  Models: {', '.join(data['downstream_dependencies']['direct']['models'])}")
    print(f"Indirect downstream consumers: {data['downstream_dependencies']['indirect']['count']}")
    if data['downstream_dependencies']['indirect']['count'] > 0:
        print(f"  Models: {', '.join(data['downstream_dependencies']['indirect']['models'])}")
    print(f"Total downstream: {data['downstream_dependencies']['total_downstream']}")
    print()

    print("SUCCESS: Test 2 passed - CRE-PD downstream analysis complete")
    print()

    # Test 3: STRESS-TEST upstream analysis
    print("TEST 3: STRESS-TEST-001 upstream analysis")
    print("-" * 70)

    result = await map_model_dependencies("STRESS-TEST-001", analysis_type="upstream")
    data = json.loads(result)

    if "error" in data:
        print(f"ERROR: {data['error']}")
        return False

    assert "upstream_dependencies" in data, "Expected upstream_dependencies in response"
    assert data["upstream_dependencies"]["total_upstream"] >= 7, \
        f"Expected at least 7 upstream dependencies, got {data['upstream_dependencies']['total_upstream']}"

    print(f"Model: {data['model_id']} ({data['model_name']})")
    print()
    print(f"Direct upstream dependencies: {data['upstream_dependencies']['direct']['count']}")
    print(f"  Models: {', '.join(data['upstream_dependencies']['direct']['models'][:5])}...")
    print(f"Total upstream: {data['upstream_dependencies']['total_upstream']}")
    print()

    print("SUCCESS: Test 3 passed - STRESS-TEST upstream analysis complete")
    print()

    # Test 4: Unemployment rate data source impact
    print("TEST 4: Unemployment rate data source impact analysis")
    print("-" * 70)

    result = await map_model_dependencies(data_source="unemployment_rate", analysis_type="impact")
    data = json.loads(result)

    if "error" in data:
        print(f"ERROR: {data['error']}")
        return False

    assert data["directly_affected"]["count"] >= 3, \
        f"Expected at least 3 directly affected models, got {data['directly_affected']['count']}"

    print(f"Data source: {data['data_source']}")
    print()
    print(f"Directly affected models: {data['directly_affected']['count']}")
    print(f"  Models: {', '.join(data['directly_affected']['models'])}")
    print(f"  Action: {data['directly_affected']['action_required']}")
    print()
    print(f"Indirectly affected models: {data['indirectly_affected']['count']}")
    if data['indirectly_affected']['count'] > 0:
        print(f"  Models: {', '.join(data['indirectly_affected']['models'][:5])}...")
    print(f"  Action: {data['indirectly_affected']['action_required']}")
    print()
    print(f"Total impact: {data['total_impact']['models_affected']} models ({data['total_impact']['percentage_of_portfolio']})")
    print()
    print(f"Estimated effort:")
    print(f"  Direct revalidation: {data['estimated_effort']['direct_revalidation']}")
    print(f"  Impact assessments: {data['estimated_effort']['impact_assessments']}")
    print(f"  Total: {data['estimated_effort']['total_range']}")
    print()
    print(f"Recommendation: {data['recommendation']}")
    print()

    print("SUCCESS: Test 4 passed - Unemployment rate impact analysis complete")
    print()

    # Test 5: Full impact assessment for a model
    print("TEST 5: CRE-PD-001 full impact assessment")
    print("-" * 70)

    result = await map_model_dependencies("CRE-PD-001", analysis_type="impact")
    data = json.loads(result)

    if "error" in data:
        print(f"ERROR: {data['error']}")
        return False

    assert "change_impact_assessment" in data, "Expected change_impact_assessment in response"
    assert "estimated_effort" in data["change_impact_assessment"], \
        "Expected estimated_effort in impact assessment"

    print(f"Model: {data['model_id']}")
    print()
    print(f"Change Impact Assessment:")
    print(f"  Models requiring revalidation: {len(data['change_impact_assessment']['models_requiring_revalidation'])}")
    if data['change_impact_assessment']['models_requiring_revalidation']:
        print(f"    {', '.join(data['change_impact_assessment']['models_requiring_revalidation'])}")
    print(f"  Models requiring assessment: {len(data['change_impact_assessment']['models_requiring_assessment'])}")
    if data['change_impact_assessment']['models_requiring_assessment']:
        print(f"    {', '.join(data['change_impact_assessment']['models_requiring_assessment'][:3])}...")
    print(f"  Total affected: {data['change_impact_assessment']['total_models_affected']} ({data['change_impact_assessment']['percentage_of_portfolio']})")
    print(f"  Risk rating: {data['change_impact_assessment']['risk_rating']}")
    print()
    print(f"Estimated effort:")
    print(f"  Direct: {data['change_impact_assessment']['estimated_effort']['direct_revalidation']}")
    print(f"  Indirect: {data['change_impact_assessment']['estimated_effort']['impact_assessments']}")
    print()

    print("SUCCESS: Test 5 passed - Full impact assessment complete")
    print()

    # Test 6: Invalid model ID
    print("TEST 6: Handle invalid model ID gracefully")
    print("-" * 70)

    result = await map_model_dependencies("INVALID-001")
    data = json.loads(result)

    assert "error" in data, "Expected error for invalid model ID"
    assert "available_models" in data, "Expected list of available models"

    print(f"Error (expected): {data['error']}")
    print(f"Available models (first 5): {', '.join(data['available_models'][:5])}...")
    print()

    print("SUCCESS: Test 6 passed - Invalid model ID handled gracefully")
    print()

    # Test 7: Full dependency analysis (both upstream and downstream)
    print("TEST 7: ECON-CAPITAL-001 full dependency analysis")
    print("-" * 70)

    result = await map_model_dependencies("ECON-CAPITAL-001", analysis_type="full")
    data = json.loads(result)

    if "error" in data:
        print(f"ERROR: {data['error']}")
        return False

    assert "upstream_dependencies" in data, "Expected upstream in full analysis"
    assert "downstream_dependencies" in data, "Expected downstream in full analysis"

    print(f"Model: {data['model_id']} ({data['model_name']})")
    print()
    print(f"Upstream dependencies (what this model depends on):")
    print(f"  Direct: {data['upstream_dependencies']['direct']['count']}")
    print(f"  Total: {data['upstream_dependencies']['total_upstream']}")
    print()
    print(f"Downstream dependencies (what depends on this model):")
    print(f"  Direct: {data['downstream_dependencies']['direct']['count']}")
    print(f"  Total: {data['downstream_dependencies']['total_downstream']}")
    print()

    print("SUCCESS: Test 7 passed - Full dependency analysis complete")
    print()

    # All tests passed
    print("=" * 70)
    print("ALL DEPENDENCY MAPPING TESTS PASSED!")
    print("=" * 70)
    print()
    print("Summary:")
    print("  - Full dependency graph summary works")
    print("  - Downstream analysis identifies consumers correctly")
    print("  - Upstream analysis identifies dependencies correctly")
    print("  - Data source impact analysis works")
    print("  - Full impact assessments include effort estimates")
    print("  - Error handling works for invalid models")
    print("  - Full analysis (upstream + downstream) works")
    print()

    return True


if __name__ == "__main__":
    success = asyncio.run(test_dependency_mapping())

    if success:
        print("RESULT: All dependency mapping tests passed")
        sys.exit(0)
    else:
        print("RESULT: Some tests failed")
        sys.exit(1)
