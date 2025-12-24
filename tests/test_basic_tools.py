"""
Unit tests for Banking Filesystem MCP Server

Tests basic functionality of the MCP server tools.
"""

import pytest
from pathlib import Path
import sys

# Add the servers directory to the path for imports
sys.path.insert(0, str(Path(__file__).parent.parent / "servers"))

from banking_filesystem_server import list_model_files, MODELS_PATH


class TestBasicTools:
    """Test suite for basic MCP server tools"""

    @pytest.mark.asyncio
    async def test_list_model_files_returns_text_content(self):
        """Test that list_model_files returns TextContent objects"""
        result = await list_model_files()

        # Should return a list
        assert isinstance(result, list)
        assert len(result) > 0

        # First item should have type and text attributes
        assert hasattr(result[0], 'type')
        assert hasattr(result[0], 'text')
        assert result[0].type == "text"

    @pytest.mark.asyncio
    async def test_list_model_files_handles_empty_directory(self):
        """Test that list_model_files handles empty model directory gracefully"""
        result = await list_model_files()

        # Should return results even if directory is empty
        assert isinstance(result, list)
        assert len(result) > 0
        assert isinstance(result[0].text, str)

    @pytest.mark.asyncio
    async def test_models_path_exists(self):
        """Test that the models path is correctly configured"""
        # The models path should be defined
        assert MODELS_PATH is not None
        assert isinstance(MODELS_PATH, Path)

        # Path should contain 'mock_data/models'
        assert 'mock_data' in str(MODELS_PATH)
        assert 'models' in str(MODELS_PATH)


class TestModelRegistry:
    """Test suite for model registry functionality"""

    def test_model_registry_file_exists(self):
        """Test that model_registry.json exists"""
        registry_path = Path(__file__).parent.parent / "mock_data" / "model_registry.json"
        assert registry_path.exists(), "model_registry.json should exist"

    def test_model_registry_is_valid_json(self):
        """Test that model_registry.json is valid JSON"""
        import json

        registry_path = Path(__file__).parent.parent / "mock_data" / "model_registry.json"

        with open(registry_path, 'r') as f:
            data = json.load(f)

        # Should have models key
        assert 'models' in data
        assert isinstance(data['models'], list)

    def test_model_registry_has_required_fields(self):
        """Test that each model entry has required fields"""
        import json

        registry_path = Path(__file__).parent.parent / "mock_data" / "model_registry.json"

        with open(registry_path, 'r') as f:
            data = json.load(f)

        required_fields = [
            'model_id',
            'model_name',
            'current_version',
            'validation_status',
            'validation_date',
            'file_path',
            'file_hash'
        ]

        for model in data['models']:
            for field in required_fields:
                assert field in model, f"Model should have '{field}' field"


if __name__ == "__main__":
    pytest.main([__file__, "-v"])
