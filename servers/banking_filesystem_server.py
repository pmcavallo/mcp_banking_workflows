"""
Banking Filesystem MCP Server

A Model Context Protocol server for managing banking model risk workflows.
Provides tools for accessing model files, registries, and documentation.
"""

import os
import re
import json
from pathlib import Path
from typing import List, Dict, Any, Optional

# Third-party imports
from openpyxl import load_workbook
from docx import Document as DocxDocument
from pptx import Presentation as PptxPresentation

# MCP Framework Imports
from mcp.server import Server
from mcp.types import Tool, TextContent, Prompt, PromptMessage, PromptArgument, GetPromptResult

# ============================================================================
# SERVER INITIALIZATION
# ============================================================================

# Initialize the MCP server instance
server = Server("banking-filesystem-server")

# Define the base path for mock data
# This points to the mock_data directory relative to the server location
BASE_PATH = Path(__file__).parent.parent / "mock_data"
MODELS_PATH = BASE_PATH / "models"
EXCEL_PATH = BASE_PATH / "excel"
WORD_PATH = BASE_PATH / "word"
PRESENTATIONS_PATH = BASE_PATH / "presentations"


# ============================================================================
# TOOL DEFINITIONS
# ============================================================================

@server.list_tools()
async def list_tools() -> List[Tool]:
    """
    Register available tools with the MCP server.

    This function is called by the MCP framework to discover what tools
    this server provides to clients.

    Returns:
        List[Tool]: List of available tool definitions
    """
    return [
        Tool(
            name="list_model_files",
            description="List all model files in the models directory. Returns filenames of SAS model files (.sas extension) available in the mock_data/models/ folder.",
            inputSchema={
                "type": "object",
                "properties": {},
                "required": []
            }
        ),
        Tool(
            name="extract_sas_parameters",
            description="Extract key parameters from a SAS model file using regex patterns. Finds DSCR/LTV thresholds, property type segments, and model variables from PROC LOGISTIC.",
            inputSchema={
                "type": "object",
                "properties": {
                    "sas_filename": {
                        "type": "string",
                        "description": "Name of the SAS file to analyze (e.g., 'CRE_PD_v4.2.sas')"
                    }
                },
                "required": ["sas_filename"]
            }
        ),
        Tool(
            name="read_excel_dictionary",
            description="Read variable definitions from an Excel data dictionary. Extracts variable metadata including business rules and parses threshold values.",
            inputSchema={
                "type": "object",
                "properties": {
                    "excel_filename": {
                        "type": "string",
                        "description": "Name of the Excel file (e.g., 'CRE_PD_data_dictionary.xlsx')"
                    }
                },
                "required": ["excel_filename"]
            }
        ),
        Tool(
            name="check_cross_file_consistency",
            description="Compare SAS model parameters against Excel data dictionary. Performs validation by comparing DSCR/LTV thresholds, property segments, and model variables. Returns a formatted report showing matches and mismatches.",
            inputSchema={
                "type": "object",
                "properties": {
                    "sas_filename": {
                        "type": "string",
                        "description": "Name of the SAS file (e.g., 'CRE_PD_v4.2.sas')"
                    },
                    "excel_filename": {
                        "type": "string",
                        "description": "Name of the Excel file (e.g., 'CRE_PD_data_dictionary.xlsx')"
                    }
                },
                "required": ["sas_filename", "excel_filename"]
            }
        ),
        Tool(
            name="compare_model_versions",
            description="Compare two versions of a model to identify changes in variables, thresholds, segments, and performance. Analyzes differences between model versions and provides a detailed comparison report showing what changed.",
            inputSchema={
                "type": "object",
                "properties": {
                    "model_name": {
                        "type": "string",
                        "description": "Base model name (e.g., 'CRE_PD')"
                    },
                    "version_old": {
                        "type": "string",
                        "description": "Old version number (e.g., 'v3.5')"
                    },
                    "version_new": {
                        "type": "string",
                        "description": "New version number (e.g., 'v4.2')"
                    }
                },
                "required": ["model_name", "version_old", "version_new"]
            }
        ),
        Tool(
            name="list_word_documents",
            description="List all available Word documents (.docx) in the project. Returns metadata about white papers, meeting minutes, and other documentation.",
            inputSchema={
                "type": "object",
                "properties": {},
                "required": []
            }
        ),
        Tool(
            name="extract_word_content",
            description="Extract text content from Word documents to enable queries about model documentation, white papers, and meeting minutes. Can extract full document or specific sections like limitations, methodology, performance, etc.",
            inputSchema={
                "type": "object",
                "properties": {
                    "filename": {
                        "type": "string",
                        "description": "Name of the Word document (e.g., 'CRE_PD_Model_Documentation_v4.2.docx')"
                    },
                    "section": {
                        "type": "string",
                        "description": "Optional section to extract. Options: 'summary', 'purpose', 'methodology', 'data', 'variables', 'performance', 'limitations', 'governance', 'monitoring', 'changes', or 'all' for full document. If omitted, returns document structure."
                    }
                },
                "required": ["filename"]
            }
        ),
        Tool(
            name="map_model_dependencies",
            description="Analyze model dependencies to understand change impact. Shows upstream dependencies (what a model depends on) and downstream consumers (what depends on this model). Can analyze data source impacts (e.g., unemployment_rate). Provides effort estimates for revalidation.",
            inputSchema={
                "type": "object",
                "properties": {
                    "model_id": {
                        "type": "string",
                        "description": "Model to analyze (e.g., 'CRE-PD-001'). If omitted, shows full dependency graph summary."
                    },
                    "data_source": {
                        "type": "string",
                        "description": "External data source to analyze (e.g., 'unemployment_rate', 'credit_bureau'). Finds all models affected by this data source."
                    },
                    "analysis_type": {
                        "type": "string",
                        "description": "Type of analysis: 'downstream' (what consumes this), 'upstream' (what this depends on), 'full' (both), or 'impact' (full assessment with effort estimates). Default: 'downstream'."
                    }
                },
                "required": []
            }
        ),
        Tool(
            name="check_sr11_compliance",
            description="Check if a model meets SR 11-7 documentation requirements. SR 11-7 is the Federal Reserve's guidance on Model Risk Management. Returns compliance status, checklist of required elements, found documentation files, gaps, and remediation recommendations.",
            inputSchema={
                "type": "object",
                "properties": {
                    "model_id": {
                        "type": "string",
                        "description": "Model ID to check compliance for (e.g., 'CRE-PD-001')"
                    }
                },
                "required": ["model_id"]
            }
        ),
        Tool(
            name="check_presentation_consistency",
            description="Check if a PowerPoint presentation is consistent with the current model implementation. Compares slides against SAS code and Excel data dictionary to find outdated thresholds, missing variables, or incorrect segment counts. Returns slide-by-slide analysis with specific mismatches identified.",
            inputSchema={
                "type": "object",
                "properties": {
                    "pptx_filename": {
                        "type": "string",
                        "description": "Name of the PowerPoint file (e.g., 'CRE_PD_Validation_Presentation.pptx')"
                    },
                    "sas_filename": {
                        "type": "string",
                        "description": "Name of the SAS file to compare against (e.g., 'CRE_PD_v4.2.sas')"
                    },
                    "excel_filename": {
                        "type": "string",
                        "description": "Optional: Name of the Excel data dictionary (e.g., 'CRE_PD_data_dictionary.xlsx')"
                    }
                },
                "required": ["pptx_filename", "sas_filename"]
            }
        )
    ]


# ============================================================================
# PROMPT DEFINITIONS
# ============================================================================

@server.list_prompts()
async def list_prompts() -> List[Prompt]:
    """
    Register available prompt templates with the MCP server.
    
    Prompts are reusable templates that provide rich, structured context
    to the LLM for domain-specific analysis tasks.
    """
    return [
        Prompt(
            name="new_analyst_onboarding",
            description="Generate a comprehensive onboarding brief for a new analyst taking over a model. Compresses months of institutional knowledge into a structured briefing.",
            arguments=[
                PromptArgument(
                    name="model_id",
                    description="The model ID to generate onboarding materials for (e.g., 'CRE-PD-001')",
                    required=True
                )
            ]
        ),
        Prompt(
            name="model_change_impact_assessment",
            description="Assess the impact of model changes between versions. Compares code, documentation, performance metrics, and identifies downstream effects.",
            arguments=[
                PromptArgument(
                    name="model_name",
                    description="Base model name (e.g., 'CRE_PD')",
                    required=True
                ),
                PromptArgument(
                    name="version_old",
                    description="Previous version number (e.g., 'v3.5')",
                    required=True
                ),
                PromptArgument(
                    name="version_new",
                    description="New version number (e.g., 'v4.2')",
                    required=True
                )
            ]
        )
    ]


@server.get_prompt()
async def get_prompt(name: str, arguments: Dict[str, Any] | None) -> GetPromptResult:
    """
    Handle prompt template requests from MCP clients.
    
    Gathers relevant context and returns a rich, structured prompt
    that the LLM will use for analysis.
    """
    
    if name == "new_analyst_onboarding":
        model_id = arguments.get("model_id") if arguments else None
        
        if not model_id:
            raise ValueError("model_id is required for new_analyst_onboarding prompt")
        
        # Gather all context for this model
        context = await gather_model_context(model_id)
        
        # Build the rich prompt
        prompt_text = build_onboarding_prompt(model_id, context)
        
        return GetPromptResult(
            description=f"Onboarding brief for {model_id}",
            messages=[
                PromptMessage(
                    role="user",
                    content=TextContent(
                        type="text",
                        text=prompt_text
                    )
                )
            ]
        )
    
    if name == "model_change_impact_assessment":
        model_name = arguments.get("model_name") if arguments else None
        version_old = arguments.get("version_old") if arguments else None
        version_new = arguments.get("version_new") if arguments else None
        
        if not all([model_name, version_old, version_new]):
            raise ValueError("model_name, version_old, and version_new are required for model_change_impact_assessment prompt")
        
        # Gather context comparing both versions
        context = await gather_change_impact_context(model_name, version_old, version_new)
        
        # Build the rich prompt
        prompt_text = build_change_impact_prompt(model_name, version_old, version_new, context)
        
        return GetPromptResult(
            description=f"Change impact assessment for {model_name} ({version_old} -> {version_new})",
            messages=[
                PromptMessage(
                    role="user",
                    content=TextContent(
                        type="text",
                        text=prompt_text
                    )
                )
            ]
        )
    
    raise ValueError(f"Unknown prompt: {name}")


@server.call_tool()
async def call_tool(name: str, arguments: Dict[str, Any]) -> List[TextContent]:
    """
    Handle tool execution requests from MCP clients.

    This function is called when a client wants to execute one of the
    registered tools. It dispatches to the appropriate handler based
    on the tool name.

    Args:
        name: The name of the tool to execute
        arguments: Dictionary of arguments passed to the tool

    Returns:
        List[TextContent]: Results of the tool execution

    Raises:
        ValueError: If the tool name is not recognized
    """

    if name == "list_model_files":
        return await list_model_files()

    elif name == "extract_sas_parameters":
        sas_filename = arguments.get("sas_filename")
        result = await extract_sas_parameters(sas_filename)

        # Format the result as TextContent
        return [TextContent(
            type="text",
            text=json.dumps(result, indent=2)
        )]

    elif name == "read_excel_dictionary":
        excel_filename = arguments.get("excel_filename")
        result = await read_excel_dictionary(excel_filename)

        # Format the result as TextContent
        return [TextContent(
            type="text",
            text=json.dumps(result, indent=2)
        )]

    elif name == "check_cross_file_consistency":
        sas_filename = arguments.get("sas_filename")
        excel_filename = arguments.get("excel_filename")
        return await check_cross_file_consistency(sas_filename, excel_filename)

    elif name == "compare_model_versions":
        model_name = arguments.get("model_name")
        version_old = arguments.get("version_old")
        version_new = arguments.get("version_new")
        result = await compare_model_versions(model_name, version_old, version_new)

        return [TextContent(
            type="text",
            text=result
        )]

    elif name == "list_word_documents":
        result = await list_word_documents()
        return [TextContent(
            type="text",
            text=result
        )]

    elif name == "extract_word_content":
        filename = arguments.get("filename")
        section = arguments.get("section")
        result = await extract_word_content(filename, section)
        return [TextContent(
            type="text",
            text=result
        )]

    elif name == "map_model_dependencies":
        model_id = arguments.get("model_id")
        data_source = arguments.get("data_source")
        analysis_type = arguments.get("analysis_type", "downstream")
        result = await map_model_dependencies(model_id, data_source, analysis_type)
        return [TextContent(
            type="text",
            text=result
        )]

    elif name == "check_sr11_compliance":
        model_id = arguments.get("model_id")
        result = await check_sr11_compliance(model_id)
        return [TextContent(
            type="text",
            text=result
        )]

    elif name == "check_presentation_consistency":
        pptx_filename = arguments.get("pptx_filename")
        sas_filename = arguments.get("sas_filename")
        excel_filename = arguments.get("excel_filename")
        result = await check_presentation_consistency(pptx_filename, sas_filename, excel_filename)
        return [TextContent(
            type="text",
            text=result
        )]

    else:
        raise ValueError(f"Unknown tool: {name}")


# ============================================================================
# TOOL IMPLEMENTATIONS
# ============================================================================

async def list_model_files() -> List[TextContent]:
    """
    List all model files in the mock_data/models/ directory.

    Scans the models directory and returns a list of all files found,
    particularly focusing on SAS model files (.sas extension).

    Returns:
        List[TextContent]: Formatted list of model files with metadata
    """
    try:
        # Ensure the models directory exists
        if not MODELS_PATH.exists():
            return [TextContent(
                type="text",
                text=f"Models directory not found: {MODELS_PATH}"
            )]

        # Get all files in the models directory
        model_files = []
        for file_path in MODELS_PATH.iterdir():
            if file_path.is_file():
                file_info = {
                    "filename": file_path.name,
                    "extension": file_path.suffix,
                    "size_bytes": file_path.stat().st_size
                }
                model_files.append(file_info)

        # Format the response
        if not model_files:
            response = "No model files found in the models directory."
        else:
            response = f"Found {len(model_files)} model file(s):\n\n"
            for file_info in model_files:
                response += f"- {file_info['filename']} ({file_info['extension']}, {file_info['size_bytes']} bytes)\n"

        return [TextContent(type="text", text=response)]

    except Exception as e:
        return [TextContent(
            type="text",
            text=f"Error listing model files: {str(e)}"
        )]


async def extract_sas_parameters(sas_filename: str) -> Dict[str, Any]:
    """
    Extract key parameters from a SAS model file using regex patterns.

    Searches for:
    - DSCR thresholds (e.g., "DSCR threshold = 1.25")
    - LTV thresholds (e.g., "LTV threshold = 0.80")
    - Property type segments (if property_type = 'X' then segment = N)
    - Variables used in PROC LOGISTIC model statement

    Args:
        sas_filename: Name of the SAS file to analyze (e.g., "CRE_PD_v4.2.sas")

    Returns:
        Dict containing extracted parameters:
        {
            "file": filename,
            "dscr_threshold": value or None,
            "ltv_threshold": value or None,
            "property_segments": list of dicts with property type and segment,
            "model_variables": list of variable names
        }
    """
    try:
        file_path = MODELS_PATH / sas_filename

        if not file_path.exists():
            return {
                "error": f"File not found: {sas_filename}",
                "file": sas_filename
            }

        with open(file_path, 'r', encoding='utf-8') as f:
            content = f.read()

        # Extract DSCR threshold
        dscr_threshold = None
        dscr_patterns = [
            r'DSCR.*threshold.*?(\d+\.?\d*)',
            r'DSCR.*[>=<]+\s*(\d+\.?\d*)',
        ]
        for pattern in dscr_patterns:
            match = re.search(pattern, content, re.IGNORECASE)
            if match:
                dscr_threshold = float(match.group(1))
                break

        # Extract LTV threshold
        ltv_threshold = None
        ltv_patterns = [
            r'LTV.*threshold.*?(\d+\.?\d*)',
            r'LTV.*[>=<]+\s*(\d+\.?\d*)',
        ]
        for pattern in ltv_patterns:
            match = re.search(pattern, content, re.IGNORECASE)
            if match:
                ltv_threshold = float(match.group(1))
                break

        # Extract property type segments
        property_segments = []
        segment_pattern = r"if\s+upcase\(property_type\)\s*=\s*'([^']+)'\s+then\s+segment\s*=\s*(\d+)"
        for match in re.finditer(segment_pattern, content, re.IGNORECASE):
            property_segments.append({
                "property_type": match.group(1),
                "segment": int(match.group(2))
            })

        # Also catch the "in ('X', 'Y')" pattern for combined segments
        combined_pattern = r"if\s+upcase\(property_type\)\s+in\s+\(([^)]+)\)\s+then\s+segment\s*=\s*(\d+)"
        for match in re.finditer(combined_pattern, content, re.IGNORECASE):
            property_types = re.findall(r"'([^']+)'", match.group(1))
            segment_num = int(match.group(2))
            for prop_type in property_types:
                property_segments.append({
                    "property_type": prop_type,
                    "segment": segment_num
                })

        # Extract model variables from PROC LOGISTIC
        model_variables = []
        logistic_pattern = r'model\s+\w+\s*=\s*([^/;]+)'
        match = re.search(logistic_pattern, content, re.IGNORECASE)
        if match:
            vars_string = match.group(1)
            model_variables = [v.strip() for v in vars_string.split() if v.strip()]

        return {
            "file": sas_filename,
            "dscr_threshold": dscr_threshold,
            "ltv_threshold": ltv_threshold,
            "property_segments": property_segments,
            "model_variables": model_variables
        }

    except Exception as e:
        return {
            "error": f"Error extracting SAS parameters: {str(e)}",
            "file": sas_filename
        }


async def read_excel_dictionary(excel_filename: str) -> List[Dict[str, Any]]:
    """
    Read variable definitions from an Excel data dictionary.

    Extracts variable metadata including business rules and parses
    threshold values from the Business_Rule field.

    Args:
        excel_filename: Name of the Excel file (e.g., "CRE_PD_data_dictionary.xlsx")

    Returns:
        List of dictionaries, one per variable, containing:
        {
            "variable_name": str,
            "data_type": str,
            "business_rule": str,
            "threshold": float or None (parsed from business rule)
        }
    """
    try:
        file_path = EXCEL_PATH / excel_filename

        if not file_path.exists():
            return [{
                "error": f"File not found: {excel_filename}"
            }]

        # Load the workbook
        wb = load_workbook(file_path)
        ws = wb.active

        # Get header row to find column indices
        headers = {}
        for idx, cell in enumerate(ws[1], start=1):
            if cell.value:
                headers[cell.value] = idx

        # Extract variable data
        variables = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row[headers.get("Variable_Name", 1) - 1]:
                continue

            variable_name = row[headers.get("Variable_Name", 1) - 1]
            data_type = row[headers.get("Data_Type", 2) - 1]
            business_rule = row[headers.get("Business_Rule", 6) - 1] or ""

            # Parse threshold from business rule
            threshold = None
            threshold_patterns = [
                r'threshold.*?(\d+\.?\d+)',
                r'minimum.*?(\d+\.?\d+)',
                r'maximum.*?(\d+\.?\d+)',
            ]
            for pattern in threshold_patterns:
                match = re.search(pattern, business_rule, re.IGNORECASE)
                if match:
                    threshold = float(match.group(1))
                    break

            variables.append({
                "variable_name": variable_name,
                "data_type": data_type,
                "business_rule": business_rule,
                "threshold": threshold
            })

        return variables

    except Exception as e:
        return [{
            "error": f"Error reading Excel dictionary: {str(e)}"
        }]


async def check_cross_file_consistency(
    sas_filename: str,
    excel_filename: str
) -> List[TextContent]:
    """
    Compare SAS model parameters against Excel data dictionary.

    Performs cross-file validation by comparing:
    - DSCR thresholds
    - LTV thresholds
    - Property type segments
    - Model variables

    Args:
        sas_filename: Name of SAS file (e.g., "CRE_PD_v4.2.sas")
        excel_filename: Name of Excel file (e.g., "CRE_PD_data_dictionary.xlsx")

    Returns:
        List[TextContent]: Formatted consistency report showing matches and mismatches
    """
    try:
        # Step 1: Extract SAS parameters
        sas_params = await extract_sas_parameters(sas_filename)

        if "error" in sas_params:
            return [TextContent(
                type="text",
                text=f"Error: {sas_params['error']}"
            )]

        # Step 2: Read Excel dictionary
        excel_vars = await read_excel_dictionary(excel_filename)

        if excel_vars and "error" in excel_vars[0]:
            return [TextContent(
                type="text",
                text=f"Error: {excel_vars[0]['error']}"
            )]

        # Create lookup dictionary for Excel variables
        excel_lookup = {v["variable_name"]: v for v in excel_vars}

        # Step 3: Compare parameters
        report_lines = []
        report_lines.append("=" * 70)
        report_lines.append("CROSS-FILE CONSISTENCY CHECK")
        report_lines.append("=" * 70)
        report_lines.append(f"SAS File:   {sas_filename}")
        report_lines.append(f"Excel File: {excel_filename}")
        report_lines.append("=" * 70)
        report_lines.append("")

        checks_passed = 0
        total_checks = 0

        # Check DSCR threshold
        report_lines.append("1. DSCR THRESHOLD COMPARISON")
        report_lines.append("-" * 70)
        total_checks += 1

        sas_dscr = sas_params.get("dscr_threshold")
        excel_dscr = excel_lookup.get("DSCR", {}).get("threshold")

        report_lines.append(f"   SAS Code:         {sas_dscr if sas_dscr else 'Not found'}")
        report_lines.append(f"   Excel Dictionary: {excel_dscr if excel_dscr else 'Not found'}")

        if sas_dscr and excel_dscr:
            if abs(sas_dscr - excel_dscr) < 0.001:  # Float comparison with tolerance
                report_lines.append(f"   Status: CONSISTENT")
                checks_passed += 1
            else:
                report_lines.append(f"   Status: MISMATCH - Difference of {abs(sas_dscr - excel_dscr):.2f}")
        else:
            report_lines.append(f"   Status: INCOMPLETE - Missing threshold in one or both files")

        report_lines.append("")

        # Check LTV threshold
        report_lines.append("2. LTV THRESHOLD COMPARISON")
        report_lines.append("-" * 70)
        total_checks += 1

        sas_ltv = sas_params.get("ltv_threshold")
        excel_ltv = excel_lookup.get("LTV", {}).get("threshold")

        report_lines.append(f"   SAS Code:         {sas_ltv if sas_ltv else 'Not found'}")
        report_lines.append(f"   Excel Dictionary: {excel_ltv if excel_ltv else 'Not found'}")

        if sas_ltv and excel_ltv:
            if abs(sas_ltv - excel_ltv) < 0.001:
                report_lines.append(f"   Status: CONSISTENT")
                checks_passed += 1
            else:
                report_lines.append(f"   Status: MISMATCH - Difference of {abs(sas_ltv - excel_ltv):.2f}")
        else:
            report_lines.append(f"   Status: INCOMPLETE - Missing threshold in one or both files")

        report_lines.append("")

        # Check property segments
        report_lines.append("3. PROPERTY TYPE SEGMENTATION")
        report_lines.append("-" * 70)
        total_checks += 1

        property_segments = sas_params.get("property_segments", [])
        excel_property = excel_lookup.get("property_type", {})
        excel_valid_range = excel_property.get("business_rule", "")

        report_lines.append(f"   SAS segments found: {len(property_segments)}")
        for seg in property_segments:
            report_lines.append(f"      - {seg['property_type']} -> segment {seg['segment']}")

        report_lines.append(f"   Excel valid values: {excel_valid_range[:100]}")

        # Simple check: count unique segments
        unique_segments = len(set(s['segment'] for s in property_segments))
        if unique_segments >= 4:
            report_lines.append(f"   Status: CONSISTENT - {unique_segments} property segments defined")
            checks_passed += 1
        elif unique_segments == 3:
            report_lines.append(f"   Status: WARNING - Only 3 segments (may be old version)")
        else:
            report_lines.append(f"   Status: INCOMPLETE - Insufficient segmentation")

        report_lines.append("")

        # Check model variables
        report_lines.append("4. MODEL VARIABLES")
        report_lines.append("-" * 70)
        total_checks += 1

        model_vars = sas_params.get("model_variables", [])
        excel_var_names = set(excel_lookup.keys())

        report_lines.append(f"   Variables in SAS model: {', '.join(model_vars)}")
        report_lines.append(f"   Variables documented in Excel: {len(excel_var_names)}")

        # Check if all model variables are documented
        undocumented = [v for v in model_vars if v not in excel_var_names]

        if not undocumented:
            report_lines.append(f"   Status: CONSISTENT - All model variables documented")
            checks_passed += 1
        else:
            report_lines.append(f"   Status: WARNING - Undocumented variables: {', '.join(undocumented)}")

        report_lines.append("")

        # Summary
        report_lines.append("=" * 70)
        report_lines.append(f"SUMMARY: {checks_passed} of {total_checks} checks passed")

        if checks_passed == total_checks:
            report_lines.append("Result: ALL CHECKS PASSED")
        elif checks_passed >= total_checks * 0.75:
            report_lines.append("Result: MOSTLY CONSISTENT - Review warnings")
        else:
            report_lines.append("Result: INCONSISTENCIES DETECTED - Action required")

        report_lines.append("=" * 70)

        return [TextContent(type="text", text="\n".join(report_lines))]

    except Exception as e:
        return [TextContent(
            type="text",
            text=f"Error performing consistency check: {str(e)}"
        )]


def get_available_model_versions(model_name: str) -> List[str]:
    """
    Get all available versions for a model.

    Scans the models directory for files matching the pattern:
    {model_name}_v{version}.sas or {model_name}_v{version}_*.sas

    Args:
        model_name: Base model name (e.g., "CRE_PD")

    Returns:
        List of version strings found (e.g., ["v3.5", "v4.0", "v4.2"])
    """
    try:
        if not MODELS_PATH.exists():
            return []

        versions = []
        # Pattern: CRE_PD_v4.2.sas or CRE_PD_v4.0_OLD.sas
        pattern = re.compile(rf"{model_name}_(v\d+\.\d+).*\.sas")

        for file_path in MODELS_PATH.iterdir():
            if file_path.is_file():
                match = pattern.match(file_path.name)
                if match:
                    versions.append(match.group(1))

        return sorted(set(versions))

    except Exception:
        return []


async def compare_model_versions(
    model_name: str,
    version_old: str,
    version_new: str
) -> str:
    """
    Compare two versions of a model to identify changes.

    Analyzes differences in variables, thresholds, segments, and performance
    between two model versions.

    Args:
        model_name: Base model name (e.g., "CRE_PD")
        version_old: Old version number (e.g., "v3.5")
        version_new: New version number (e.g., "v4.2")

    Returns:
        JSON string with detailed comparison
    """
    try:
        # Step 1: Construct file paths
        # Handle special case: v4.0 has "_OLD" suffix
        if version_old == "v4.0":
            old_filename = f"{model_name}_{version_old}_OLD.sas"
        else:
            old_filename = f"{model_name}_{version_old}.sas"

        if version_new == "v4.0":
            new_filename = f"{model_name}_{version_new}_OLD.sas"
        else:
            new_filename = f"{model_name}_{version_new}.sas"

        # Check if same version
        if version_old == version_new:
            return json.dumps({
                "error": "No differences - comparing same version",
                "version": version_old
            }, indent=2)

        # Step 2: Check if files exist
        old_path = MODELS_PATH / old_filename
        new_path = MODELS_PATH / new_filename

        if not old_path.exists():
            available = get_available_model_versions(model_name)
            return json.dumps({
                "error": f"Old version file not found: {old_filename}",
                "available_versions": available,
                "suggestion": f"Available versions for {model_name}: {', '.join(available) if available else 'none found'}"
            }, indent=2)

        if not new_path.exists():
            available = get_available_model_versions(model_name)
            return json.dumps({
                "error": f"New version file not found: {new_filename}",
                "available_versions": available,
                "suggestion": f"Available versions for {model_name}: {', '.join(available) if available else 'none found'}"
            }, indent=2)

        # Step 3: Extract parameters from both versions
        old_params = await extract_sas_parameters(old_filename)
        new_params = await extract_sas_parameters(new_filename)

        if "error" in old_params:
            return json.dumps({
                "error": f"Failed to extract old version parameters: {old_params['error']}"
            }, indent=2)

        if "error" in new_params:
            return json.dumps({
                "error": f"Failed to extract new version parameters: {new_params['error']}"
            }, indent=2)

        # Step 4: Compare variables
        old_vars = set(old_params.get("model_variables", []))
        new_vars = set(new_params.get("model_variables", []))

        vars_added = sorted(list(new_vars - old_vars))
        vars_removed = sorted(list(old_vars - new_vars))
        vars_unchanged = sorted(list(old_vars & new_vars))

        # Step 5: Compare thresholds
        old_dscr = old_params.get("dscr_threshold")
        new_dscr = new_params.get("dscr_threshold")
        dscr_changed = old_dscr != new_dscr if (old_dscr and new_dscr) else False

        old_ltv = old_params.get("ltv_threshold")
        new_ltv = new_params.get("ltv_threshold")
        ltv_changed = old_ltv != new_ltv if (old_ltv and new_ltv) else False

        # Step 6: Compare segments
        old_segments = old_params.get("property_segments", [])
        new_segments = new_params.get("property_segments", [])

        old_seg_count = len(set(s['segment'] for s in old_segments))
        new_seg_count = len(set(s['segment'] for s in new_segments))
        segments_changed = old_seg_count != new_seg_count

        # Determine segment details
        segment_details = ""
        if segments_changed:
            old_types = set(s['property_type'] for s in old_segments)
            new_types = set(s['property_type'] for s in new_segments)
            added_types = new_types - old_types
            removed_types = old_types - new_types

            if added_types:
                segment_details = f"Added property types: {', '.join(added_types)}"
            elif removed_types:
                segment_details = f"Removed property types: {', '.join(removed_types)}"
            elif old_seg_count < new_seg_count:
                segment_details = f"Expanded segmentation from {old_seg_count} to {new_seg_count} segments"
            else:
                segment_details = f"Changed from {old_seg_count} to {new_seg_count} segments"

        # Step 7: Extract performance metrics from file comments
        old_auc = None
        new_auc = None

        # Read files to extract performance comments
        with open(old_path, 'r', encoding='utf-8') as f:
            old_content = f.read()
            auc_match = re.search(r'AUC.*?(\d+\.\d+)', old_content, re.IGNORECASE)
            if auc_match:
                old_auc = float(auc_match.group(1))

        with open(new_path, 'r', encoding='utf-8') as f:
            new_content = f.read()
            auc_match = re.search(r'AUC.*?(\d+\.\d+)', new_content, re.IGNORECASE)
            if auc_match:
                new_auc = float(auc_match.group(1))

        # Calculate improvement
        auc_improvement = None
        if old_auc and new_auc:
            improvement_pct = ((new_auc - old_auc) / old_auc) * 100
            auc_improvement = f"{improvement_pct:+.1f}%"

        # Step 8: Build summary
        total_changes = 0
        enhancements = []

        if vars_added:
            total_changes += len(vars_added)
            for var in vars_added:
                enhancements.append(f"Added {var} variable")

        if vars_removed:
            total_changes += len(vars_removed)

        if dscr_changed:
            total_changes += 1
            enhancements.append(f"DSCR threshold changed from {old_dscr} to {new_dscr}")

        if ltv_changed:
            total_changes += 1
            enhancements.append(f"LTV threshold changed from {old_ltv} to {new_ltv}")

        if segments_changed:
            total_changes += 1
            enhancements.append(segment_details)

        if old_auc and new_auc and new_auc > old_auc:
            enhancements.append(f"Improved AUC by {auc_improvement}")

        # Determine recommendation
        recommendation = ""
        if total_changes == 0:
            recommendation = f"{version_new} appears identical to {version_old}"
        elif len(vars_added) > 0 and old_auc and new_auc and new_auc > old_auc:
            recommendation = f"{version_new} is a significant enhancement over {version_old} with improved discrimination and new variables"
        elif len(vars_removed) > 0 or (old_auc and new_auc and new_auc < old_auc):
            recommendation = f"{version_new} may be a downgrade from {version_old} - review carefully"
        else:
            recommendation = f"{version_new} contains modifications to {version_old}"

        # Step 9: Build result
        result = {
            "comparison": {
                "model_name": model_name,
                "old_version": version_old,
                "new_version": version_new,
                "files_compared": {
                    "old_file": old_filename,
                    "new_file": new_filename
                }
            },
            "changes": {
                "variables": {
                    "added": vars_added,
                    "removed": vars_removed,
                    "unchanged": vars_unchanged
                },
                "thresholds": {
                    "dscr": {
                        "old": old_dscr,
                        "new": new_dscr,
                        "changed": dscr_changed
                    },
                    "ltv": {
                        "old": old_ltv,
                        "new": new_ltv,
                        "changed": ltv_changed
                    }
                },
                "segments": {
                    "old_count": old_seg_count,
                    "new_count": new_seg_count,
                    "changed": segments_changed,
                    "details": segment_details if segment_details else "No changes"
                },
                "performance": {
                    "auc_old": old_auc,
                    "auc_new": new_auc,
                    "improvement": auc_improvement if auc_improvement else "N/A"
                }
            },
            "summary": {
                "total_changes": total_changes,
                "breaking_changes": len(vars_removed),
                "enhancements": enhancements,
                "recommendation": recommendation
            }
        }

        return json.dumps(result, indent=2)

    except Exception as e:
        return json.dumps({
            "error": f"Error comparing model versions: {str(e)}"
        }, indent=2)


async def list_word_documents() -> str:
    """
    List all available Word documents in the project.

    Scans the Word documents directory and returns metadata about
    available white papers, meeting minutes, and other documentation.

    Returns:
        JSON string with list of documents and their descriptions
    """
    try:
        documents = []

        if WORD_PATH.exists():
            for file_path in WORD_PATH.iterdir():
                if file_path.suffix == '.docx' and not file_path.name.startswith('~'):
                    file_size = file_path.stat().st_size

                    # Determine document type
                    doc_type = "Unknown"
                    if "documentation" in file_path.name.lower():
                        doc_type = "White Paper"
                    elif "minutes" in file_path.name.lower():
                        doc_type = "Meeting Minutes"

                    # Extract version if present
                    version = "N/A"
                    if "_v" in file_path.name:
                        version_part = file_path.name.split("_v")[-1].replace(".docx", "")
                        version = version_part.split("_")[0] if "_" in version_part else version_part

                    documents.append({
                        "filename": file_path.name,
                        "type": doc_type,
                        "version": version,
                        "size_kb": round(file_size / 1024, 1)
                    })

        return json.dumps({
            "total_documents": len(documents),
            "documents": sorted(documents, key=lambda x: x["filename"]),
            "location": str(WORD_PATH)
        }, indent=2)

    except Exception as e:
        return json.dumps({
            "error": f"Error listing Word documents: {str(e)}"
        }, indent=2)


async def extract_word_content(filename: str, section: Optional[str] = None) -> str:
    """
    Extract content from a Word document.

    Enables natural language queries about model documentation by extracting
    text content from Word documents with optional section filtering.

    Args:
        filename: Name of the Word document (e.g., "CRE_PD_Model_Documentation_v4.2.docx")
        section: Optional section to extract (e.g., "limitations", "methodology")

    Returns:
        JSON string with document content
    """
    try:
        # Check if file exists in Word path
        file_path = WORD_PATH / filename

        if not file_path.exists():
            # List available Word documents
            word_files = []
            if WORD_PATH.exists():
                word_files = [f.name for f in WORD_PATH.iterdir() if f.suffix == '.docx' and not f.name.startswith('~')]

            return json.dumps({
                "error": f"Document not found: {filename}",
                "available_documents": word_files,
                "hint": "Try one of the available documents listed above"
            }, indent=2)

        # Load the Word document
        doc = DocxDocument(str(file_path))

        # Extract all text with structure
        content = {
            "filename": filename,
            "file_path": str(file_path),
            "sections": {}
        }

        current_section = "header"
        current_text = []

        for para in doc.paragraphs:
            text = para.text.strip()
            if not text:
                continue

            # Detect section headings
            is_heading = (
                para.style.name.startswith('Heading') or
                (text.isupper() and len(text) < 100) or
                (text.endswith(':') and len(text) < 50) or
                any(keyword in text.lower() for keyword in [
                    'executive summary', 'purpose', 'scope', 'methodology',
                    'data source', 'variable', 'parameter', 'performance',
                    'limitation', 'governance', 'monitoring', 'change log',
                    'attendees', 'agenda', 'minutes', 'action items', 'recommendation',
                    'meeting details', 'decision'
                ])
            )

            if is_heading:
                # Save previous section
                if current_text:
                    content["sections"][current_section] = "\n".join(current_text)

                # Start new section
                current_section = text.lower().replace(" ", "_").replace(":", "").replace("-", "_")
                current_text = []
            else:
                current_text.append(text)

        # Save last section
        if current_text:
            content["sections"][current_section] = "\n".join(current_text)

        # Handle section parameter
        if section:
            section_lower = section.lower().replace(" ", "_")

            # Handle aliases
            aliases = {
                "summary": ["executive_summary", "summary", "header"],
                "limitations": ["limitation", "limitations", "model_limitations"],
                "methodology": ["methodology", "model_methodology"],
                "performance": ["performance", "model_performance", "performance_metrics", "performance_comparison"],
                "data": ["data_sources", "data", "data_source"],
                "variables": ["variables", "parameters", "key_variables", "model_variables", "key_parameters_and_thresholds"],
                "governance": ["governance", "model_governance"],
                "monitoring": ["monitoring", "ongoing_monitoring", "ongoing_monitoring_plan"],
                "changes": ["change_log", "changes", "version_history", "change_log_from"],
                "purpose": ["purpose", "model_purpose_and_scope", "purpose_and_scope"],
                "recommendation": ["recommendation", "recommendations"],
                "decision": ["decision", "motion", "vote"]
            }

            # Find matching section
            matched_section = None

            # Try aliases first
            for alias_key, alias_values in aliases.items():
                if section_lower in alias_values or section_lower == alias_key:
                    for alias in alias_values:
                        for sec_key in content["sections"]:
                            if alias in sec_key:
                                matched_section = sec_key
                                break
                        if matched_section:
                            break
                if matched_section:
                    break

            # Try direct match if no alias found
            if not matched_section:
                for sec_key in content["sections"]:
                    if section_lower in sec_key:
                        matched_section = sec_key
                        break

            # Handle "all" request
            if section_lower == "all":
                full_text = []
                for sec_name, sec_content in content["sections"].items():
                    full_text.append(f"=== {sec_name.upper().replace('_', ' ')} ===")
                    full_text.append(sec_content)
                    full_text.append("")
                return json.dumps({
                    "filename": filename,
                    "section_requested": "all",
                    "full_content": "\n".join(full_text)
                }, indent=2)

            # Return matched section
            if matched_section:
                return json.dumps({
                    "filename": filename,
                    "section_requested": section,
                    "section_found": matched_section,
                    "content": content["sections"][matched_section]
                }, indent=2)
            else:
                return json.dumps({
                    "filename": filename,
                    "error": f"Section '{section}' not found",
                    "available_sections": list(content["sections"].keys()),
                    "hint": "Try one of the available sections or use 'all' for full document"
                }, indent=2)

        # No section specified - return summary
        section_summaries = {}
        for sec_name, sec_content in content["sections"].items():
            # First 200 chars as preview
            preview = sec_content[:200] + "..." if len(sec_content) > 200 else sec_content
            section_summaries[sec_name] = {
                "preview": preview,
                "length": len(sec_content)
            }

        return json.dumps({
            "filename": filename,
            "total_sections": len(content["sections"]),
            "sections": section_summaries,
            "hint": "Use section parameter to get full content of a specific section"
        }, indent=2)

    except Exception as e:
        return json.dumps({
            "error": f"Error reading document: {str(e)}",
            "filename": filename
        }, indent=2)


async def map_model_dependencies(
    model_id: Optional[str] = None,
    data_source: Optional[str] = None,
    analysis_type: str = "downstream"
) -> str:
    """
    Analyze model dependencies to understand change impact.

    Maps the dependency graph from the model registry to show which models
    depend on others, enabling impact analysis for model changes or data
    source updates.

    Args:
        model_id: Model to analyze (e.g., "CRE-PD-001")
        data_source: External data source to analyze (e.g., "unemployment_rate")
        analysis_type: Type of analysis ("downstream", "upstream", "full", "impact")

    Returns:
        JSON string with dependency analysis
    """
    try:
        # Load model registry
        registry_path = BASE_PATH / "model_registry.json"

        if not registry_path.exists():
            return json.dumps({
                "error": "Model registry not found",
                "expected_path": str(registry_path)
            }, indent=2)

        with open(registry_path, 'r', encoding='utf-8') as f:
            registry = json.load(f)

        models = registry.get("models", [])

        # Build dependency maps
        downstream_map = {}  # model_id -> list of models that depend on it
        upstream_map = {}    # model_id -> list of models it depends on

        for model in models:
            mid = model.get("model_id", "")
            deps = model.get("dependencies", [])

            upstream_map[mid] = deps

            for dep in deps:
                if dep not in downstream_map:
                    downstream_map[dep] = []
                downstream_map[dep].append(mid)

        # If no model_id specified, return full graph summary
        if not model_id and not data_source:
            # Count models by layer
            layer_1 = [m["model_id"] for m in models if not m.get("dependencies")]
            layer_2_plus = [m["model_id"] for m in models if m.get("dependencies")]

            # Find most connected models
            most_downstream = sorted(downstream_map.items(), key=lambda x: len(x[1]), reverse=True)[:5]
            most_upstream = sorted([(m["model_id"], len(m.get("dependencies", []))) for m in models],
                                  key=lambda x: x[1], reverse=True)[:5]

            return json.dumps({
                "summary": "Full Model Dependency Graph",
                "total_models": len(models),
                "source_models": {
                    "count": len(layer_1),
                    "models": layer_1,
                    "description": "Models with no dependencies (data sources)"
                },
                "dependent_models": {
                    "count": len(layer_2_plus),
                    "models": layer_2_plus,
                    "description": "Models that consume other models"
                },
                "most_impactful_models": [
                    {"model_id": mid, "downstream_count": len(deps)}
                    for mid, deps in most_downstream if deps
                ],
                "most_dependent_models": [
                    {"model_id": mid, "upstream_count": count}
                    for mid, count in most_upstream if count > 0
                ],
                "hint": "Use model_id parameter to analyze specific model dependencies"
            }, indent=2)

        # Analyze specific data source
        if data_source:
            data_source_lower = data_source.lower()

            # Find models that use this data source
            affected_models = []
            for model in models:
                key_vars = model.get("key_variables", [])
                notes = model.get("notes", "").lower()
                data_sources = model.get("data_sources", [])

                # Check if data source is in variables, notes, or data_sources list
                if (any(data_source_lower in var.lower() for var in key_vars) or
                    data_source_lower in notes or
                    any(data_source_lower in ds.lower() for ds in data_sources)):
                    affected_models.append(model["model_id"])

            # Find indirect impacts (downstream of affected models)
            indirect_impacts = set()
            for mid in affected_models:
                if mid in downstream_map:
                    for downstream_mid in downstream_map[mid]:
                        indirect_impacts.add(downstream_mid)
                        # Second level
                        if downstream_mid in downstream_map:
                            for second_level in downstream_map[downstream_mid]:
                                indirect_impacts.add(second_level)

            indirect_impacts -= set(affected_models)

            return json.dumps({
                "analysis": f"Impact of changing '{data_source}' data source",
                "data_source": data_source,
                "directly_affected": {
                    "count": len(affected_models),
                    "models": affected_models,
                    "action_required": "Revalidation required"
                },
                "indirectly_affected": {
                    "count": len(indirect_impacts),
                    "models": sorted(list(indirect_impacts)),
                    "action_required": "Impact assessment required"
                },
                "total_impact": {
                    "models_affected": len(affected_models) + len(indirect_impacts),
                    "percentage_of_portfolio": f"{((len(affected_models) + len(indirect_impacts)) / len(models)) * 100:.1f}%"
                },
                "estimated_effort": {
                    "direct_revalidation": f"{len(affected_models) * 80}-{len(affected_models) * 120} hours",
                    "impact_assessments": f"{len(indirect_impacts) * 20}-{len(indirect_impacts) * 40} hours",
                    "total_range": f"{len(affected_models) * 80 + len(indirect_impacts) * 20}-{len(affected_models) * 120 + len(indirect_impacts) * 40} hours"
                },
                "recommendation": f"Coordinate with {len(affected_models)} model owners for revalidation before implementing data source change"
            }, indent=2)

        # Analyze specific model
        target_model = None
        for model in models:
            if model.get("model_id") == model_id:
                target_model = model
                break

        if not target_model:
            available_ids = [m["model_id"] for m in models]
            return json.dumps({
                "error": f"Model '{model_id}' not found in registry",
                "available_models": available_ids
            }, indent=2)

        # Get direct dependencies
        direct_upstream = upstream_map.get(model_id, [])
        direct_downstream = downstream_map.get(model_id, [])

        # Get indirect dependencies (transitive)
        def get_all_downstream(mid, visited=None):
            if visited is None:
                visited = set()
            if mid in visited:
                return set()
            visited.add(mid)
            result = set()
            for downstream in downstream_map.get(mid, []):
                result.add(downstream)
                result.update(get_all_downstream(downstream, visited))
            return result

        def get_all_upstream(mid, visited=None):
            if visited is None:
                visited = set()
            if mid in visited:
                return set()
            visited.add(mid)
            result = set()
            for upstream in upstream_map.get(mid, []):
                result.add(upstream)
                result.update(get_all_upstream(upstream, visited))
            return result

        all_downstream = get_all_downstream(model_id)
        all_upstream = get_all_upstream(model_id)

        indirect_downstream = all_downstream - set(direct_downstream)
        indirect_upstream = all_upstream - set(direct_upstream)

        result = {
            "model_id": model_id,
            "model_name": target_model.get("model_name", ""),
            "validation_status": target_model.get("validation_status", ""),
            "analysis_type": analysis_type
        }

        if analysis_type in ["upstream", "full"]:
            result["upstream_dependencies"] = {
                "direct": {
                    "count": len(direct_upstream),
                    "models": direct_upstream
                },
                "indirect": {
                    "count": len(indirect_upstream),
                    "models": sorted(list(indirect_upstream))
                },
                "total_upstream": len(all_upstream)
            }

        if analysis_type in ["downstream", "full", "impact"]:
            result["downstream_dependencies"] = {
                "direct": {
                    "count": len(direct_downstream),
                    "models": direct_downstream,
                    "impact": "Require revalidation if this model changes"
                },
                "indirect": {
                    "count": len(indirect_downstream),
                    "models": sorted(list(indirect_downstream)),
                    "impact": "Require impact assessment if this model changes"
                },
                "total_downstream": len(all_downstream)
            }

        if analysis_type == "impact":
            result["change_impact_assessment"] = {
                "models_requiring_revalidation": direct_downstream,
                "models_requiring_assessment": sorted(list(indirect_downstream)),
                "total_models_affected": len(all_downstream),
                "percentage_of_portfolio": f"{(len(all_downstream) / len(models)) * 100:.1f}%",
                "estimated_effort": {
                    "direct_revalidation": f"{len(direct_downstream) * 80}-{len(direct_downstream) * 120} hours",
                    "impact_assessments": f"{len(indirect_downstream) * 20}-{len(indirect_downstream) * 40} hours"
                },
                "risk_rating": "HIGH" if len(all_downstream) > 3 else "MEDIUM" if len(all_downstream) > 0 else "LOW"
            }

        return json.dumps(result, indent=2)

    except Exception as e:
        return json.dumps({
            "error": f"Error analyzing dependencies: {str(e)}"
        }, indent=2)


async def check_sr11_compliance(model_id: str) -> str:
    """
    Check if a model meets SR 11-7 documentation requirements.

    SR 11-7 requires models to have:
    1. Model purpose and scope documentation
    2. Data sources and quality assessment
    3. Methodology/theoretical basis
    4. Variable definitions (data dictionary)
    5. Performance metrics and validation results
    6. Limitations and assumptions
    7. Governance and approval documentation
    8. Ongoing monitoring plan
    9. Change log/version history

    Args:
        model_id: The model ID to check (e.g., "CRE-PD-001")

    Returns:
        JSON compliance report with:
        - Overall compliance status (COMPLIANT, PARTIAL, NON-COMPLIANT)
        - Checklist of required elements (present/missing)
        - List of found documentation files
        - Specific gaps identified
        - Remediation recommendations
    """
    try:
        # SR 11-7 required documentation elements
        sr11_requirements = {
            "purpose_scope": {
                "name": "Purpose and Scope",
                "description": "Clear statement of model purpose, intended use, and scope",
                "required": True,
                "sources": ["white_paper", "registry"]
            },
            "data_sources": {
                "name": "Data Sources",
                "description": "Documentation of input data, sources, and quality assessment",
                "required": True,
                "sources": ["white_paper", "data_dictionary"]
            },
            "methodology": {
                "name": "Methodology/Theoretical Basis",
                "description": "Technical approach, algorithms, and theoretical foundation",
                "required": True,
                "sources": ["white_paper", "model_code"]
            },
            "variable_definitions": {
                "name": "Variable Definitions",
                "description": "Complete data dictionary with all model variables",
                "required": True,
                "sources": ["data_dictionary"]
            },
            "performance_metrics": {
                "name": "Performance Metrics",
                "description": "Validation results, accuracy metrics, backtesting",
                "required": True,
                "sources": ["white_paper", "validation_report"]
            },
            "limitations": {
                "name": "Limitations and Assumptions",
                "description": "Known constraints, assumptions, and conditions for use",
                "required": True,
                "sources": ["white_paper"]
            },
            "governance": {
                "name": "Governance and Approval",
                "description": "Approval documentation, validator sign-off, committee review",
                "required": True,
                "sources": ["white_paper", "meeting_minutes"]
            },
            "monitoring_plan": {
                "name": "Ongoing Monitoring Plan",
                "description": "Plan for ongoing performance monitoring and triggers",
                "required": True,
                "sources": ["white_paper"]
            },
            "change_log": {
                "name": "Change Log/Version History",
                "description": "Record of model changes and version history",
                "required": True,
                "sources": ["white_paper", "registry"]
            }
        }

        # Load model registry
        registry_path = BASE_PATH / "model_registry.json"
        if not registry_path.exists():
            return json.dumps({"error": "Model registry not found"}, indent=2)

        with open(registry_path, 'r') as f:
            registry = json.load(f)

        # Find the model
        target_model = None
        for model in registry.get("models", []):
            if model.get("model_id") == model_id:
                target_model = model
                break

        if not target_model:
            available_ids = [m["model_id"] for m in registry.get("models", [])]
            return json.dumps({
                "error": f"Model '{model_id}' not found",
                "available_models": available_ids
            }, indent=2)

        # Extract model name pattern for file searching
        model_name = target_model.get("model_name", "").replace(" ", "_").replace("-", "_")
        model_type = model_id.split("-")[0] + "_" + model_id.split("-")[1]  # e.g., "CRE_PD"
        current_version = target_model.get("current_version", "")

        # Check what files exist for this model
        found_files = {
            "model_code": [],
            "data_dictionary": [],
            "white_paper": [],
            "meeting_minutes": [],
            "presentation": [],
            "validation_report": []
        }

        # Search for model code files
        models_dir = BASE_PATH / "models"
        if models_dir.exists():
            for ext in ["*.sas", "*.py"]:
                for f in models_dir.glob(ext):
                    if model_type.lower() in f.name.lower() or model_type.replace("_", "-").lower() in f.name.lower():
                        found_files["model_code"].append(f.name)

        # Search for Excel data dictionaries
        excel_dir = BASE_PATH / "excel"
        if excel_dir.exists():
            for f in excel_dir.glob("*.xlsx"):
                if model_type.lower() in f.name.lower() or "dictionary" in f.name.lower():
                    if model_type.lower() in f.name.lower():
                        found_files["data_dictionary"].append(f.name)

        # Search for Word documents
        word_dir = BASE_PATH / "word"
        if word_dir.exists():
            for f in word_dir.glob("*.docx"):
                fname_lower = f.name.lower()
                if model_type.lower() in fname_lower:
                    if "documentation" in fname_lower or "white" in fname_lower:
                        found_files["white_paper"].append(f.name)
                    elif "minutes" in fname_lower or "committee" in fname_lower:
                        found_files["meeting_minutes"].append(f.name)
                    elif "validation" in fname_lower:
                        found_files["validation_report"].append(f.name)

            # Also check for general meeting minutes
            for f in word_dir.glob("*.docx"):
                if "minutes" in f.name.lower() or "committee" in f.name.lower():
                    if f.name not in found_files["meeting_minutes"]:
                        found_files["meeting_minutes"].append(f.name)

        # Search for presentations
        presentations_dir = BASE_PATH / "presentations"
        if presentations_dir.exists():
            for f in presentations_dir.glob("*.pptx"):
                if model_type.lower() in f.name.lower():
                    found_files["presentation"].append(f.name)

        # Evaluate compliance for each requirement
        compliance_results = {}
        compliant_count = 0
        partial_count = 0
        missing_count = 0

        for req_id, req_info in sr11_requirements.items():
            # Check if required sources exist
            sources_found = []
            sources_missing = []

            for source_type in req_info["sources"]:
                if source_type == "registry":
                    # Check registry fields
                    if req_id == "purpose_scope" and target_model.get("model_type"):
                        sources_found.append("registry (model_type present)")
                    elif req_id == "change_log" and target_model.get("current_version"):
                        sources_found.append("registry (version tracked)")
                    else:
                        sources_found.append("registry")
                elif source_type == "model_code" and found_files["model_code"]:
                    sources_found.append(f"model_code ({', '.join(found_files['model_code'])})")
                elif source_type == "data_dictionary" and found_files["data_dictionary"]:
                    sources_found.append(f"data_dictionary ({', '.join(found_files['data_dictionary'])})")
                elif source_type == "white_paper" and found_files["white_paper"]:
                    sources_found.append(f"white_paper ({', '.join(found_files['white_paper'])})")
                elif source_type == "meeting_minutes" and found_files["meeting_minutes"]:
                    sources_found.append(f"meeting_minutes ({', '.join(found_files['meeting_minutes'])})")
                elif source_type == "validation_report" and found_files["validation_report"]:
                    sources_found.append(f"validation_report ({', '.join(found_files['validation_report'])})")
                else:
                    sources_missing.append(source_type)

            # Determine status
            if sources_found and not sources_missing:
                status = "COMPLIANT"
                compliant_count += 1
            elif sources_found:
                status = "PARTIAL"
                partial_count += 1
            else:
                status = "MISSING"
                missing_count += 1

            compliance_results[req_id] = {
                "requirement": req_info["name"],
                "description": req_info["description"],
                "status": status,
                "sources_found": sources_found,
                "sources_missing": sources_missing
            }

        # Calculate overall status
        total_requirements = len(sr11_requirements)
        if missing_count == 0 and partial_count == 0:
            overall_status = "COMPLIANT"
            overall_message = "Model meets all SR 11-7 documentation requirements"
        elif missing_count == 0:
            overall_status = "SUBSTANTIALLY_COMPLIANT"
            overall_message = f"Model has all required documentation but {partial_count} element(s) have incomplete sources"
        elif compliant_count + partial_count >= total_requirements * 0.7:
            overall_status = "PARTIAL"
            overall_message = f"Model has significant documentation gaps - {missing_count} required element(s) missing"
        else:
            overall_status = "NON_COMPLIANT"
            overall_message = f"Model lacks critical SR 11-7 documentation - {missing_count} required element(s) missing"

        # Generate remediation recommendations
        remediation = []
        for req_id, result in compliance_results.items():
            if result["status"] == "MISSING":
                remediation.append({
                    "priority": "HIGH",
                    "requirement": result["requirement"],
                    "action": f"Create documentation for: {result['description']}",
                    "suggested_sources": sr11_requirements[req_id]["sources"]
                })
            elif result["status"] == "PARTIAL":
                remediation.append({
                    "priority": "MEDIUM",
                    "requirement": result["requirement"],
                    "action": f"Complete documentation - missing: {', '.join(result['sources_missing'])}",
                    "suggested_sources": result["sources_missing"]
                })

        return json.dumps({
            "model_id": model_id,
            "model_name": target_model.get("model_name", ""),
            "current_version": current_version,
            "validation_status": target_model.get("validation_status", ""),
            "sr11_compliance": {
                "overall_status": overall_status,
                "message": overall_message,
                "score": f"{compliant_count}/{total_requirements} requirements fully met",
                "summary": {
                    "compliant": compliant_count,
                    "partial": partial_count,
                    "missing": missing_count
                }
            },
            "documentation_found": {
                doc_type: files for doc_type, files in found_files.items() if files
            },
            "requirement_details": compliance_results,
            "remediation_plan": remediation if remediation else "No remediation needed - model is compliant"
        }, indent=2)

    except Exception as e:
        return json.dumps({
            "error": f"Error checking SR 11-7 compliance: {str(e)}"
        }, indent=2)


async def check_presentation_consistency(
    pptx_filename: str,
    sas_filename: str,
    excel_filename: Optional[str] = None
) -> str:
    """
    Check if a PowerPoint presentation is consistent with model implementation.

    Compares presentation content against SAS code and Excel data dictionary
    to identify outdated or incorrect information in slides.

    Args:
        pptx_filename: Name of the PowerPoint file
        sas_filename: Name of the SAS file to compare against
        excel_filename: Optional Excel data dictionary for additional validation

    Returns:
        JSON string with slide-by-slide consistency analysis
    """
    try:
        # Step 1: Validate files exist
        pptx_path = PRESENTATIONS_PATH / pptx_filename
        if not pptx_path.exists():
            available_pptx = []
            if PRESENTATIONS_PATH.exists():
                available_pptx = [f.name for f in PRESENTATIONS_PATH.iterdir() 
                                  if f.suffix == '.pptx' and not f.name.startswith('~')]
            return json.dumps({
                "error": f"Presentation not found: {pptx_filename}",
                "available_presentations": available_pptx,
                "location": str(PRESENTATIONS_PATH)
            }, indent=2)

        # Step 2: Extract SAS parameters for comparison
        sas_params = await extract_sas_parameters(sas_filename)
        if "error" in sas_params:
            return json.dumps({
                "error": f"Cannot load SAS file: {sas_params['error']}"
            }, indent=2)

        # Step 3: Load Excel dictionary if provided
        excel_data = None
        if excel_filename:
            excel_data = await read_excel_dictionary(excel_filename)
            if excel_data and "error" in excel_data[0]:
                excel_data = None  # Proceed without Excel if error

        # Step 4: Extract presentation content
        prs = PptxPresentation(str(pptx_path))
        
        slides_content = []
        for slide_idx, slide in enumerate(prs.slides, start=1):
            slide_text = []
            tables_data = []
            
            for shape in slide.shapes:
                # Extract text from text frames
                if shape.has_text_frame:
                    for para in shape.text_frame.paragraphs:
                        text = para.text.strip()
                        if text:
                            slide_text.append(text)
                
                # Extract text from tables
                if shape.has_table:
                    table = shape.table
                    table_content = []
                    for row in table.rows:
                        row_data = []
                        for cell in row.cells:
                            cell_text = cell.text.strip()
                            row_data.append(cell_text)
                        table_content.append(row_data)
                    tables_data.append(table_content)
            
            slides_content.append({
                "slide_number": slide_idx,
                "text": slide_text,
                "tables": tables_data,
                "full_text": " ".join(slide_text)  # For searching
            })

        # Step 5: Analyze for inconsistencies
        inconsistencies = []
        warnings = []
        
        # Get source of truth from SAS
        sas_dscr = sas_params.get("dscr_threshold")
        sas_ltv = sas_params.get("ltv_threshold")
        sas_segments = sas_params.get("property_segments", [])
        sas_variables = sas_params.get("model_variables", [])
        sas_segment_count = len(set(s['segment'] for s in sas_segments))
        sas_property_types = set(s['property_type'] for s in sas_segments)

        # Check each slide for parameter references
        for slide in slides_content:
            slide_num = slide["slide_number"]
            full_text = slide["full_text"].lower()
            tables = slide["tables"]
            
            # Check DSCR threshold
            if sas_dscr:
                # Look for DSCR values in text
                dscr_patterns = [
                    r'dscr[^0-9]*([>=<]+)?\s*(\d+\.?\d*)',
                    r'debt\s*service\s*coverage[^0-9]*(\d+\.?\d*)',
                ]
                for pattern in dscr_patterns:
                    matches = re.findall(pattern, full_text, re.IGNORECASE)
                    for match in matches:
                        if isinstance(match, tuple):
                            value = match[-1] if match[-1] else match[0]
                        else:
                            value = match
                        try:
                            pptx_dscr = float(value)
                            if abs(pptx_dscr - sas_dscr) > 0.001 and pptx_dscr < 10:  # Sanity check
                                inconsistencies.append({
                                    "slide": slide_num,
                                    "type": "THRESHOLD_MISMATCH",
                                    "parameter": "DSCR",
                                    "presentation_value": pptx_dscr,
                                    "code_value": sas_dscr,
                                    "severity": "HIGH",
                                    "recommendation": f"Update DSCR threshold from {pptx_dscr} to {sas_dscr}"
                                })
                        except (ValueError, IndexError):
                            pass
                
                # Also check tables for DSCR
                for table in tables:
                    for row in table:
                        row_text = " ".join(str(cell).lower() for cell in row)
                        if 'dscr' in row_text:
                            for cell in row:
                                try:
                                    val = float(str(cell).replace('>=', '').replace('>', '').replace('<', '').strip())
                                    if abs(val - sas_dscr) > 0.001 and 0 < val < 10:
                                        inconsistencies.append({
                                            "slide": slide_num,
                                            "type": "THRESHOLD_MISMATCH",
                                            "parameter": "DSCR (table)",
                                            "presentation_value": val,
                                            "code_value": sas_dscr,
                                            "severity": "HIGH",
                                            "recommendation": f"Update DSCR in table from {val} to {sas_dscr}"
                                        })
                                except ValueError:
                                    pass

            # Check segment count
            if sas_segment_count:
                # Look for segment counts in text
                segment_patterns = [
                    r'(\d+)\s*(?:property\s*)?segment',
                    r'segment.*?(\d+)',
                ]
                for pattern in segment_patterns:
                    matches = re.findall(pattern, full_text, re.IGNORECASE)
                    for match in matches:
                        try:
                            pptx_seg_count = int(match)
                            if pptx_seg_count != sas_segment_count and 1 <= pptx_seg_count <= 10:
                                inconsistencies.append({
                                    "slide": slide_num,
                                    "type": "SEGMENT_COUNT_MISMATCH",
                                    "parameter": "Property Segments",
                                    "presentation_value": pptx_seg_count,
                                    "code_value": sas_segment_count,
                                    "severity": "MEDIUM",
                                    "recommendation": f"Update segment count from {pptx_seg_count} to {sas_segment_count}"
                                })
                        except ValueError:
                            pass
                
                # Check tables for segment counts
                for table in tables:
                    for row in table:
                        row_text = " ".join(str(cell).lower() for cell in row)
                        if 'segment' in row_text:
                            for cell in row:
                                try:
                                    val = int(str(cell).strip())
                                    if val != sas_segment_count and 1 <= val <= 10:
                                        # Only flag if it looks like a count, not a segment number
                                        if 'property' in row_text or 'total' in row_text or 'count' in row_text:
                                            inconsistencies.append({
                                                "slide": slide_num,
                                                "type": "SEGMENT_COUNT_MISMATCH",
                                                "parameter": "Property Segments (table)",
                                                "presentation_value": val,
                                                "code_value": sas_segment_count,
                                                "severity": "MEDIUM",
                                                "recommendation": f"Update segment count in table from {val} to {sas_segment_count}"
                                            })
                                except ValueError:
                                    pass

            # Check for missing property types (if slide discusses segmentation)
            if 'segment' in full_text and ('property' in full_text or 'multifamily' in full_text or 'office' in full_text):
                mentioned_types = set()
                type_keywords = ['multifamily', 'office', 'retail', 'industrial', 'warehouse', 'mixed']
                for kw in type_keywords:
                    if kw in full_text:
                        mentioned_types.add(kw.upper())
                
                # Check if INDUSTRIAL is in SAS but not mentioned (common miss)
                if 'INDUSTRIAL' in sas_property_types and 'industrial' not in full_text:
                    if 'retail' in full_text or 'other' in full_text:  # Slide discusses property types
                        warnings.append({
                            "slide": slide_num,
                            "type": "MISSING_PROPERTY_TYPE",
                            "parameter": "Property Segmentation",
                            "missing": "INDUSTRIAL",
                            "severity": "MEDIUM",
                            "recommendation": "INDUSTRIAL is now a separate segment in the model - update slide to reflect new segmentation"
                        })

            # Check model variables (if slide discusses variables)
            if 'variable' in full_text or 'parameter' in full_text:
                # Check for unemployment_rate (common new variable)
                if 'unemployment_rate' in [v.lower() for v in sas_variables]:
                    if 'unemployment' not in full_text and 'macro' not in full_text:
                        warnings.append({
                            "slide": slide_num,
                            "type": "MISSING_VARIABLE",
                            "parameter": "Model Variables",
                            "missing": "unemployment_rate",
                            "severity": "LOW",
                            "recommendation": "unemployment_rate is now a model variable - consider adding to variable list"
                        })

        # Step 6: Generate summary report
        total_issues = len(inconsistencies) + len(warnings)
        
        if total_issues == 0:
            status = "CONSISTENT"
            message = "Presentation is consistent with current model implementation"
        elif len(inconsistencies) == 0:
            status = "MOSTLY_CONSISTENT"
            message = f"Presentation has {len(warnings)} warning(s) but no critical mismatches"
        elif len(inconsistencies) <= 2:
            status = "NEEDS_UPDATE"
            message = f"Presentation has {len(inconsistencies)} inconsistency(ies) that should be corrected"
        else:
            status = "OUTDATED"
            message = f"Presentation has {len(inconsistencies)} inconsistencies - significant update required"

        # Deduplicate issues (same type on same slide)
        seen = set()
        unique_inconsistencies = []
        for item in inconsistencies:
            key = (item["slide"], item["type"], item["parameter"])
            if key not in seen:
                seen.add(key)
                unique_inconsistencies.append(item)
        
        unique_warnings = []
        seen = set()
        for item in warnings:
            key = (item["slide"], item["type"], item.get("missing", ""))
            if key not in seen:
                seen.add(key)
                unique_warnings.append(item)

        return json.dumps({
            "presentation": pptx_filename,
            "compared_against": {
                "sas_file": sas_filename,
                "excel_file": excel_filename if excel_filename else "Not provided"
            },
            "source_of_truth": {
                "dscr_threshold": sas_dscr,
                "ltv_threshold": sas_ltv,
                "segment_count": sas_segment_count,
                "property_types": sorted(list(sas_property_types)),
                "model_variables": sas_variables
            },
            "analysis": {
                "status": status,
                "message": message,
                "total_slides": len(slides_content),
                "slides_with_issues": len(set([i["slide"] for i in unique_inconsistencies + unique_warnings]))
            },
            "inconsistencies": unique_inconsistencies,
            "warnings": unique_warnings,
            "recommendation": "Update the slides listed above before presenting to Model Validation Committee" if total_issues > 0 else "Presentation is ready for committee review"
        }, indent=2)

    except Exception as e:
        return json.dumps({
            "error": f"Error checking presentation consistency: {str(e)}",
            "presentation": pptx_filename
        }, indent=2)


# ============================================================================
# PROMPT HELPER FUNCTIONS
# ============================================================================

async def gather_model_context(model_id: str) -> Dict[str, Any]:
    """
    Gather comprehensive context about a model from all available sources.
    
    Calls multiple tools to build a complete picture for prompt templates.
    """
    context = {
        "model_id": model_id,
        "compliance": None,
        "dependencies": None,
        "registry_info": None,
        "parameters": None,
        "documentation": None
    }
    
    # Get SR 11-7 compliance status
    try:
        compliance_result = await check_sr11_compliance(model_id)
        context["compliance"] = json.loads(compliance_result)
    except Exception as e:
        context["compliance"] = {"error": str(e)}
    
    # Get dependency information
    try:
        deps_result = await map_model_dependencies(model_id=model_id, analysis_type="full")
        context["dependencies"] = json.loads(deps_result)
    except Exception as e:
        context["dependencies"] = {"error": str(e)}
    
    # Get model registry info
    try:
        registry_path = BASE_PATH / "model_registry.json"
        if registry_path.exists():
            with open(registry_path, 'r') as f:
                registry = json.load(f)
            for model in registry.get("models", []):
                if model.get("model_id") == model_id:
                    context["registry_info"] = model
                    break
    except Exception as e:
        context["registry_info"] = {"error": str(e)}
    
    # Get SAS parameters if model code exists
    try:
        model_type = model_id.replace("-", "_").rsplit("_", 1)[0]  # CRE-PD-001 -> CRE_PD
        if MODELS_PATH.exists():
            for f in MODELS_PATH.iterdir():
                if model_type.lower().replace("-", "_") in f.name.lower().replace("-", "_") and f.suffix == '.sas':
                    params = await extract_sas_parameters(f.name)
                    if "error" not in params:
                        context["parameters"] = params
                    break
    except Exception as e:
        context["parameters"] = {"error": str(e)}
    
    # List available documentation
    try:
        docs_result = await list_word_documents()
        all_docs = json.loads(docs_result)
        model_docs = []
        model_type = model_id.replace("-", "_").rsplit("_", 1)[0]
        for doc in all_docs.get("documents", []):
            if model_type.lower().replace("-", "_") in doc["filename"].lower().replace("-", "_"):
                model_docs.append(doc)
        context["documentation"] = model_docs
    except Exception as e:
        context["documentation"] = {"error": str(e)}
    
    return context


def build_onboarding_prompt(model_id: str, context: Dict[str, Any]) -> str:
    """
    Build a rich, structured prompt for new analyst onboarding.
    
    This encodes institutional knowledge about what a new analyst needs
    to know when taking over responsibility for a model.
    """
    
    # Extract key information from context
    registry = context.get("registry_info", {}) or {}
    compliance = context.get("compliance", {}) or {}
    dependencies = context.get("dependencies", {}) or {}
    parameters = context.get("parameters", {}) or {}
    documentation = context.get("documentation", []) or []
    
    # Build the structured prompt
    prompt = f"""You are an expert model risk management mentor preparing an onboarding brief for a new analyst.

## TASK
Create a comprehensive onboarding document for a new analyst who is taking over responsibility for model {model_id}. This analyst is new to the team and needs to understand this model quickly.

## MODEL CONTEXT

### Basic Information
- Model ID: {model_id}
- Model Name: {registry.get('model_name', 'Unknown')}
- Model Type: {registry.get('model_type', 'Unknown')}
- Current Version: {registry.get('current_version', 'Unknown')}
- Validation Status: {registry.get('validation_status', 'Unknown')}
- Last Validation: {registry.get('last_validation_date', 'Unknown')}
- Model Owner: {registry.get('model_owner', 'Unknown')}
- Business Unit: {registry.get('business_unit', 'Unknown')}

### Key Parameters (from SAS code)
- DSCR Threshold: {parameters.get('dscr_threshold', 'Not found')}
- LTV Threshold: {parameters.get('ltv_threshold', 'Not found')}
- Property Segments: {len(parameters.get('property_segments', []))} segments defined
- Model Variables: {', '.join(parameters.get('model_variables', [])) or 'Not extracted'}

### Compliance Status
- SR 11-7 Status: {compliance.get('sr11_compliance', {}).get('overall_status', 'Unknown')}
- Compliance Score: {compliance.get('sr11_compliance', {}).get('score', 'Unknown')}
- Key Gaps: {', '.join([r['requirement'] for r in compliance.get('remediation_plan', []) if isinstance(r, dict)]) or 'None identified'}

### Dependencies
- Upstream Models (this model depends on): {', '.join(dependencies.get('upstream_dependencies', {}).get('direct', {}).get('models', [])) or 'None'}
- Downstream Models (depend on this model): {', '.join(dependencies.get('downstream_dependencies', {}).get('direct', {}).get('models', [])) or 'None'}
- Impact if Changed: {dependencies.get('downstream_dependencies', {}).get('direct', {}).get('impact', 'Unknown')}

### Available Documentation
{chr(10).join(['- ' + doc.get('filename', '') + ' (' + doc.get('type', '') + ')' for doc in documentation]) or '- No model-specific documentation found'}

## YOUR OUTPUT

Create an onboarding brief with the following sections:

### 0. Foundational Context (use your general knowledge)
Before diving into model specifics, provide foundational context for someone new to this domain. Based on the model type ({registry.get('model_type', 'Unknown')}) and portfolio ({registry.get('business_unit', 'Unknown')}):
- What is this type of model (PD, LGD, EAD, etc.) and why do banks need it?
- Brief overview of this portfolio/asset class and its unique risk characteristics
- Key concepts the analyst must understand (define terms like DSCR, LTV, Gini, KS, AUC as relevant)
- Regulatory context: What regulations require this model? (SR 11-7, CECL, Basel III, CCAR/DFAST)
- How does this model fit into the broader credit risk framework?

Write this as an approachable introduction that gives a new analyst the "why" before the "what." This section should stand alone as a mini-primer on the domain.

### 1. Executive Summary (2-3 sentences)
What does this model do and why does it matter to the bank?

### 2. Key Things to Know on Day One
The 5 most critical facts the new analyst must understand immediately.

### 3. Important Thresholds and Parameters
Explain the key thresholds (DSCR, LTV, segments) and why they matter. What happens if these are wrong?

### 4. Upstream and Downstream Dependencies
Who feeds data to this model? Who consumes its output? What breaks if this model has issues?

### 5. Compliance Status and Priorities
What's the current SR 11-7 status? What gaps need attention? What's the next validation date?

### 6. Documentation Roadmap
Where to find key documents. What to read first, second, third.

### 7. Key Contacts and Escalation
Based on ownership info, who should the analyst contact for questions?

### 8. Common Pitfalls
Based on the model's complexity and dependencies, what mistakes should the analyst avoid?

### 9. 30-60-90 Day Priorities
What should the analyst focus on in their first month? Second month? Third month?

Write in a professional but approachable tone. This document should make a new analyst feel confident and prepared, not overwhelmed.

## OUTPUT FORMAT
Generate this onboarding brief as a professional Word document (.docx) and provide it as a downloadable file. Use proper formatting with:
- Clear section headers
- Tables for structured data (thresholds, contacts, timelines)
- A quick reference box at the top
- Professional styling appropriate for a regulated financial institution
"""
    
    return prompt


async def gather_change_impact_context(model_name: str, version_old: str, version_new: str) -> Dict[str, Any]:
    """
    Gather comprehensive context comparing two model versions.
    
    Pulls from SAS code, documentation, and dependency maps to build
    a complete picture of what changed and its impact.
    """
    context = {
        "model_name": model_name,
        "version_old": version_old,
        "version_new": version_new,
        "code_comparison": None,
        "doc_old_performance": None,
        "doc_new_performance": None,
        "doc_old_variables": None,
        "doc_new_variables": None,
        "dependencies": None
    }
    
    # Get code-level comparison (variables, thresholds, segments)
    try:
        comparison_result = await compare_model_versions(model_name, version_old, version_new)
        context["code_comparison"] = json.loads(comparison_result)
    except Exception as e:
        context["code_comparison"] = {"error": str(e)}
    
    # Extract performance section from OLD documentation
    try:
        old_doc_name = f"{model_name}_Model_Documentation_{version_old}.docx"
        old_perf = await extract_word_content(old_doc_name, "performance")
        context["doc_old_performance"] = json.loads(old_perf)
    except Exception as e:
        context["doc_old_performance"] = {"error": str(e)}
    
    # Extract performance section from NEW documentation
    try:
        new_doc_name = f"{model_name}_Model_Documentation_{version_new}.docx"
        new_perf = await extract_word_content(new_doc_name, "performance")
        context["doc_new_performance"] = json.loads(new_perf)
    except Exception as e:
        context["doc_new_performance"] = {"error": str(e)}
    
    # Extract variables section from OLD documentation
    try:
        old_doc_name = f"{model_name}_Model_Documentation_{version_old}.docx"
        old_vars = await extract_word_content(old_doc_name, "variables")
        context["doc_old_variables"] = json.loads(old_vars)
    except Exception as e:
        context["doc_old_variables"] = {"error": str(e)}
    
    # Extract variables section from NEW documentation
    try:
        new_doc_name = f"{model_name}_Model_Documentation_{version_new}.docx"
        new_vars = await extract_word_content(new_doc_name, "variables")
        context["doc_new_variables"] = json.loads(new_vars)
    except Exception as e:
        context["doc_new_variables"] = {"error": str(e)}
    
    # Get dependency information to understand downstream impact
    try:
        # Find the model_id from registry that matches this model_name
        registry_path = BASE_PATH / "model_registry.json"
        model_id = None
        if registry_path.exists():
            with open(registry_path, 'r') as f:
                registry = json.load(f)
            for model in registry.get("models", []):
                if model_name.lower().replace("_", "-") in model.get("model_id", "").lower():
                    model_id = model.get("model_id")
                    break
        
        if model_id:
            deps_result = await map_model_dependencies(model_id=model_id, analysis_type="impact")
            context["dependencies"] = json.loads(deps_result)
    except Exception as e:
        context["dependencies"] = {"error": str(e)}
    
    return context


def build_change_impact_prompt(model_name: str, version_old: str, version_new: str, context: Dict[str, Any]) -> str:
    """
    Build a rich, structured prompt for model change impact assessment.
    
    This encodes expertise about what matters when evaluating model changes:
    performance impact, variable changes, downstream effects, and documentation needs.
    """
    
    # Extract context
    code_comparison = context.get("code_comparison", {}) or {}
    old_perf = context.get("doc_old_performance", {}) or {}
    new_perf = context.get("doc_new_performance", {}) or {}
    old_vars = context.get("doc_old_variables", {}) or {}
    new_vars = context.get("doc_new_variables", {}) or {}
    dependencies = context.get("dependencies", {}) or {}
    
    # Format code comparison details
    comparison_details = code_comparison.get("comparison", {})
    variables_added = comparison_details.get("variables", {}).get("added", [])
    variables_removed = comparison_details.get("variables", {}).get("removed", [])
    threshold_changes = comparison_details.get("thresholds", {})
    segment_changes = comparison_details.get("segments", {})
    
    # Format dependency details
    downstream = dependencies.get("downstream_dependencies", {}).get("direct", {})
    downstream_models = downstream.get("models", []) if isinstance(downstream, dict) else []
    effort_estimate = dependencies.get("effort_estimate", {})
    
    prompt = f"""You are a senior model risk management expert assessing the impact of changes between model versions.

## TASK
Create a comprehensive impact assessment for the changes made to {model_name} from {version_old} to {version_new}. This assessment will be used by model developers, validation teams, and business stakeholders to understand the implications of these changes.

## CHANGE CONTEXT

### Code-Level Changes (from SAS comparison)

**Variables Added:** {', '.join(variables_added) if variables_added else 'None'}
**Variables Removed:** {', '.join(variables_removed) if variables_removed else 'None'}

**Threshold Changes:**
- DSCR: {threshold_changes.get('dscr', 'No change detected')}
- LTV: {threshold_changes.get('ltv', 'No change detected')}

**Segment Changes:** {segment_changes.get('summary', 'No changes detected')}

### Performance Metrics - PREVIOUS VERSION ({version_old})
{old_perf.get('content', 'Performance data not available')}

### Performance Metrics - NEW VERSION ({version_new})
{new_perf.get('content', 'Performance data not available')}

### Variable Documentation - PREVIOUS VERSION ({version_old})
{old_vars.get('content', 'Variable documentation not available')}

### Variable Documentation - NEW VERSION ({version_new})
{new_vars.get('content', 'Variable documentation not available')}

### Downstream Dependencies
**Models that consume this model's output:** {', '.join(downstream_models) if downstream_models else 'None identified'}
**Estimated revalidation effort:** {effort_estimate.get('total_hours', 'Unknown')} hours

## YOUR OUTPUT

Create an impact assessment with the following sections:

### 1. Executive Summary (3-4 sentences)
What changed, why it matters, and the bottom-line impact on model performance and loss forecasts.

### 2. Variable Changes Analysis
- What variables were added and why they likely improve the model
- What variables were removed and the rationale (multicollinearity, low predictive power, data availability)
- Net impact on model interpretability and regulatory defensibility

### 3. Threshold and Segment Changes
- What threshold changes were made (DSCR, LTV)
- How segment definitions changed
- Business implications of these changes (e.g., more/fewer loans classified as high-risk)

### 4. Performance Impact
- Compare key metrics between versions (Gini, KS, AUC if available)
- Is the model more or less discriminatory?
- What does this mean for prediction accuracy?

### 5. Loss Forecast Implications
- Based on the changes, will predicted PD/LGD/EAD increase or decrease?
- Estimate directional impact on loss reserves (if possible from the data)
- Highlight any concerns about model conservatism or optimism

### 6. Downstream Impact
- Which downstream models and processes are affected?
- What cascading revalidations will be triggered?
- Timeline and resource implications

### 7. Documentation Updates Required
- List all documents that need to be updated
- Highlight any inconsistencies between code and documentation that must be resolved

### 8. Stakeholder Communication Plan
- Who needs to be informed about these changes?
- What approvals are required?
- Suggested timeline for rollout

### 9. Risk Assessment
- What could go wrong with these changes?
- Are there any concerns about model stability?
- Recommendations for monitoring post-implementation

Write in a professional tone suitable for presentation to senior leadership and regulators. Be specific with numbers where the data supports it, and clearly flag where you are making inferences vs. stating facts from the data.
"""
    
    return prompt


# ============================================================================
# SERVER ENTRY POINT
# ============================================================================

async def main():
    """
    Main entry point for the MCP server.

    Initializes and runs the server using stdio transport for communication
    with MCP clients.
    """
    from mcp.server.stdio import stdio_server

    async with stdio_server() as (read_stream, write_stream):
        await server.run(
            read_stream,
            write_stream,
            server.create_initialization_options()
        )


if __name__ == "__main__":
    import asyncio
    asyncio.run(main())
