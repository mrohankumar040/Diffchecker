# Excel Claim Diff Tool

A Streamlit application that compares "Source" and "Target" claims in an Excel file source, extracts actions, and highlights differences.

## Features
- **Diff Highlighting**: Visualizes additions and deletions between claim text.
- **Action Extraction**: Automatically extracts and numbers actions from claim text based on specific keywords.
- **Excel Processing**: Reads `.xlsx` files and outputs a formatted Excel file with rich text differences.
- **Clean Output**: Removes common patent preamble fragments to focus on the core claim content.
