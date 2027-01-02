Attribute VB_Name = "LCR_Excel_Layout"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: LCR_Excel_Layout
'-------------------------------------------------------------------------------
' PURPOSE
'   Holds the layout of the workbook that the host reads and writes: sheet
'   names, header rows, first rows and columns
'
' WHY THIS EXISTS
'   The sheet route and the commands locate every cell they read or write
'   through these constants, so that a change of layout in
'   tools/build_template.py is made in one place of the VBA too
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Constants only
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   tools/test_build_template.py checks these values against the template
'   it builds. The input sheets are located by the contract's column names
'   in their header row, never by column letter, so that the columns of a
'   sheet may be in any order, as in a CSV file
'
' UPDATED
'   2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PUBLIC CONSTANTS
'-------------------------------------------------------------------------------
    'Sheet names: the input sheets of the sheet route, then the outputs
    Public Const LCR_SHEET_RUN              As String = "Run"           'The record of run.csv
    Public Const LCR_SHEET_ASSETS           As String = "HQLA"          'The records of assets.csv
    Public Const LCR_SHEET_OUTFLOWS         As String = "Outflows"      'The OUTFLOW records of flows.csv
    Public Const LCR_SHEET_INFLOWS          As String = "Inflows"       'The INFLOW records of flows.csv
    Public Const LCR_SHEET_RESULTS          As String = "Results"       'One row per scope
    Public Const LCR_SHEET_LINECALC         As String = "LineCalc"      'One row per input line
    Public Const LCR_SHEET_CHECKS           As String = "Checks"        'Findings and reconciliation

    'Run sheet: one field per row, its name in column C and its value in
    'column E, from the first field row down to the first blank name
    Public Const LCR_RUN_FIRST_ROW          As Long = 6                 'First field row
    Public Const LCR_RUN_NAME_COL           As Long = 3                 'Column C: field name
    Public Const LCR_RUN_VALUE_COL          As Long = 5                 'Column E: field value

    'Input sheets: the column names in the header row from column C, one
    'record per row below it
    Public Const LCR_INPUT_HEADER_ROW       As Long = 4                 'Header row
    Public Const LCR_INPUT_FIRST_ROW        As Long = 5                 'First record row
    Public Const LCR_INPUT_FIRST_COL        As Long = 3                 'Column C: first column

    'Results: the status and summary cells, then one row per scope
    Public Const LCR_RESULTS_STATUS_ROW     As Long = 4                 'Status of the last run
    Public Const LCR_RESULTS_SUMMARY_ROW    As Long = 5                 'Summary of the last run
    Public Const LCR_RESULTS_FIRST_ROW      As Long = 7                 'First scope row
    Public Const LCR_RESULTS_FIRST_COL      As Long = 3                 'Column C
    Public Const LCR_RESULTS_WIDTH          As Long = 21                'Columns C to W hold values

    'LineCalc and Checks: one row per line from their first row
    Public Const LCR_LINECALC_FIRST_ROW     As Long = 6                 'First line row
    Public Const LCR_LINECALC_FIRST_COL     As Long = 3                 'Column C
    Public Const LCR_LINECALC_WIDTH         As Long = 15                'Columns C to Q
    Public Const LCR_CHECKS_FIRST_ROW       As Long = 6                 'First line row
    Public Const LCR_CHECKS_FIRST_COL       As Long = 3                 'Column C
    Public Const LCR_CHECKS_WIDTH           As Long = 6                 'Severity, sheet, row, reference, message, code
