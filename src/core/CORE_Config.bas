Attribute VB_Name = "CORE_Config"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: CORE_Config
'-------------------------------------------------------------------------------
' PURPOSE
'   Holds the constants that the prototype's engine, CORE_Engine, and its
'   unit test, TEST_Engine, still use: the error number of an invalid
'   engine input and the layout of the Results rows the test reads
'
' WHY THIS EXISTS
'   The prototype's calculation read Params and the old input sheets
'   through this module. With the input sheets restructured to the input
'   contract (#259), the commands use LCR_Excel_Layout, and only the
'   constants of the engine and of its test remain until #257 rebuilds
'   the core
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
'   None: every value is a literal
'
' NOTES
'   The error number is written as a literal (vbObjectError = &H80040000)
'   so that the module also compiles in LibreOffice. The values of
'   Results match LCR_Excel_Layout and tools/build_template.py
'
' UPDATED
'   2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PUBLIC CONSTANTS
'-------------------------------------------------------------------------------
    'Results: the sheet, the first scope row, and its first and last columns,
    'C (scope) to Z (formula check)
    Public Const SH_RESULTS         As String = "Results"       'One row per scope
    Public Const RES_FIRST_ROW      As Long = 7                 'First scope row
    Public Const RES_FIRST_COL      As Long = 3                 'Column C: scope
    Public Const RES_LAST_COL       As Long = 26                'Column Z: Check

    'Error numbers, from vbObjectError + 2048 (house style)
    Public Const ERR_ENGINE_INPUT   As Long = &H80040803        'vbObjectError + 2051: invalid engine input
