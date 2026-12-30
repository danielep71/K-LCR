Attribute VB_Name = "LCR_Excel_Files"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: LCR_Excel_Files
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the three files of a run folder, run.csv, assets.csv and
'   flows.csv, as bytes, for the validator of the input contract
'
' WHY THIS EXISTS
'   The architecture keeps every file statement in this host module: the
'   API decodes, parses and validates bytes and never touches a file. The
'   validator must see exactly the bytes the reference validator
'   tools/check_contract.py reads, so the files are read whole and
'   unchanged
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - LCR_Excel_Files_ReadRunFiles: whether each file is in the folder,
'       and its bytes
'
' ERROR POLICY
'   A file that is in the folder but cannot be read raises
'   LCR_EXCEL_ERR_FILE_UNREADABLE: it is a host failure, reported to the
'   user apart from any result, never a finding
'
' DEPENDENCIES
'   VBA library only: Dir$, Open, LOF, Get and Close
'
' NOTES
'   The files are opened for reading only and shared, so another program
'   may keep them open; nothing is written to the folder. FILE_ATTRIBUTES
'   is written as a number because LibreOffice, where the API suites also
'   run, does not accept a constant built from the vb attribute constants
'
' UPDATED
'   2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PUBLIC CONSTANTS
'-------------------------------------------------------------------------------
    'Host errors, from vbObjectError + 2560 (docs/ARCHITECTURE.md, Error categories)
    Public Const LCR_EXCEL_ERR_FILE_UNREADABLE  As Long = &H80040A00  'vbObjectError + 2560: unreadable file

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const FILE_ATTRIBUTES       As Long = 7     'vbReadOnly + vbHidden + vbSystem


'
'-------------------------------------------------------------------------------
'
'                                    READING
'
'-------------------------------------------------------------------------------
'

Public Function LCR_Excel_Files_ReadRunFiles( _
    ByVal Folder As String, _
    ByRef RunPresent As Boolean, _
    ByRef RunData() As Byte, _
    ByRef AssetsPresent As Boolean, _
    ByRef AssetsData() As Byte, _
    ByRef FlowsPresent As Boolean, _
    ByRef FlowsData() As Byte) As Long
'
'-------------------------------------------------------------------------------
'                        READ THE FILES OF A RUN FOLDER
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports whether run.csv, assets.csv and flows.csv are in Folder and
'   returns the bytes of each one that is
'
' WHY THIS EXISTS
'   The validator takes each file as a presence flag and its bytes; a
'   missing file is a finding of the validator, not a host failure
'
' INPUTS
'   Folder
'     The run folder, with or without a final path separator
'
'   RunPresent
'     Output: True when run.csv is a file in Folder
'
'   RunData
'     Output: the bytes of run.csv; erased when it is missing or empty
'
'   AssetsPresent
'     Output: True when assets.csv is a file in Folder
'
'   AssetsData
'     Output: the bytes of assets.csv; erased when it is missing or empty
'
'   FlowsPresent
'     Output: True when flows.csv is a file in Folder
'
'   FlowsData
'     Output: the bytes of flows.csv; erased when it is missing or empty
'
' RETURNS
'   The number of files found, from 0 to 3
'
' BEHAVIOR
'   Looks for each file with Dir$, which lists files and never folders,
'   hidden and read-only files included, then reads each one found whole,
'   whatever its size: the validator reports a file over the contract's
'   limit, and its digest is that of every byte
'
' ERROR POLICY
'   Raises LCR_EXCEL_ERR_FILE_UNREADABLE, naming the file but not the
'   folder, when a file found cannot be opened or read, or is too large
'   for a VBA byte array; the outputs are then undefined
'
' DEPENDENCIES
'   LCR_Excel_Files_ReadFile
'
' NOTES
'   The file names are those of LCR_API_Contract_FileOnDisk; Dir$ compares
'   them as the file system does, without regard to case on Windows, as
'   Python's Path.is_file does there
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_Excel_Files.LCR_Excel_Files_ReadRunFiles"

    Dim Prefix                  As String       'Folder with one final separator
    Dim Found                   As Long         'Files found

'-------------------------------------------------------------------------------
' NORMALIZE INPUTS
'-------------------------------------------------------------------------------
    'End the folder with exactly one separator
        Prefix = Folder
        If Len(Prefix) > 0 Then
            If Right$(Prefix, 1) <> Application.PathSeparator And Right$(Prefix, 1) <> "/" Then
                Prefix = Prefix & Application.PathSeparator
            End If
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Read each file of the contract in its order
        RunPresent = LCR_Excel_Files_ReadFile(Prefix, LCR_API_Contract_FileOnDisk(1), RunData)
        AssetsPresent = LCR_Excel_Files_ReadFile(Prefix, LCR_API_Contract_FileOnDisk(2), AssetsData)
        FlowsPresent = LCR_Excel_Files_ReadFile(Prefix, LCR_API_Contract_FileOnDisk(3), FlowsData)
    'Count the files found
        If RunPresent Then Found = Found + 1
        If AssetsPresent Then Found = Found + 1
        If FlowsPresent Then Found = Found + 1
        LCR_Excel_Files_ReadRunFiles = Found

End Function

Private Function LCR_Excel_Files_ReadFile( _
    ByVal Prefix As String, _
    ByVal FileName As String, _
    ByRef Data() As Byte) As Boolean
'
'-------------------------------------------------------------------------------
'                              READ ONE FILE WHOLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns whether FileName is a file under Prefix and reads its bytes
'
' WHY THIS EXISTS
'   The three files are read in the same way; a failure must close the
'   file and name it without the folder, which may hold personal details
'
' INPUTS
'   Prefix
'     The folder, ending with a separator
'
'   FileName
'     The file to read
'
'   Data
'     Output: the bytes of the file, from index 0; erased when the file is
'     missing or empty
'
' RETURNS
'   True when the file is in the folder
'
' BEHAVIOR
'   Erases Data; returns False when Dir$ does not list the file; otherwise
'   opens it for shared reading, reads LOF bytes with one Get and closes it
'
' ERROR POLICY
'   Raises LCR_EXCEL_ERR_FILE_UNREADABLE when the file cannot be opened or
'   read, or when LOF reports no valid size, after closing it
'
' DEPENDENCIES
'   None
'
' NOTES
'   LOF is a Long, so a file of 2 GiB or more cannot be read; the contract
'   rejects any file over 64 MiB
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_Excel_Files.LCR_Excel_Files_ReadFile"

    Dim FileNumber              As Integer      'Handle of the open file; 0 when none is open
    Dim ByteCount               As Long         'Size of the file
    Dim ErrorDescription        As String       'Description of the failure

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start with no data
        Erase Data
    'Turn a file error into a host failure
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' FIND THE FILE
'-------------------------------------------------------------------------------
    'Report a file that is not in the folder
        If Len(Dir$(Prefix & FileName, FILE_ATTRIBUTES)) = 0 Then
            LCR_Excel_Files_ReadFile = False
            Exit Function
        End If

'-------------------------------------------------------------------------------
' READ THE FILE
'-------------------------------------------------------------------------------
    'Open it for shared reading
        FileNumber = FreeFile
        Open Prefix & FileName For Binary Access Read Shared As #FileNumber
    'Reject a size that a byte array cannot hold
        ByteCount = LOF(FileNumber)
        If ByteCount < 0 Then
            Err.Raise LCR_EXCEL_ERR_FILE_UNREADABLE, PROC_NAME, "the size of the file is not valid"
        End If
    'Read every byte with one Get
        If ByteCount > 0 Then
            ReDim Data(0 To ByteCount - 1)
            Get #FileNumber, 1, Data
        End If
        LCR_Excel_Files_ReadFile = True

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Close the file
        Close #FileNumber
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error description
        ErrorDescription = Err.Description
    'Suppress cleanup errors
        On Error Resume Next
    'Close the file when it was opened
        If FileNumber <> 0 Then Close #FileNumber
    'Restore normal error handling
        On Error GoTo 0
    'Raise a host failure that names the file but not the folder
        Err.Raise LCR_EXCEL_ERR_FILE_UNREADABLE, PROC_NAME, FileName & " cannot be read: " & ErrorDescription

End Function
