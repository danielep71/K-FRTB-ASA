Attribute VB_Name = "TEST_Csv"

Option Explicit

'
'===============================================================================
' MODULE: TEST_Csv
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs the cases of the CSV format through the reader of the workbook and compares
'   what it finds with what the reference reader finds.
'
' WHY THIS EXISTS
'   The format has two readers, one in the repository and one in the workbook; a file
'   must have the same findings and the same values in both.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Test_CsvReader_Silent reads every case of TEST_CsvData as written, with a byte
'   order mark and with CRLF line ends, from an array of bytes and from a file, and
'   checks the values that Excel would convert. It returns the number of files read
'   and raises on the first difference. Test_CsvReader_Report runs it and returns the
'   outcome as one text.
'
' ERROR POLICY
'   A failed assertion raises vbObjectError + ERR_APP; no dialogs are shown.
'
' DEPENDENCIES
'   TEST_CsvData (the cases), CORE_CsvReader, M_Main (ReadCsv_Silent), CORE_Util
'   (ERR_APP).
'
' NOTES
'   Development build only: tools/Build-Workbook.ps1 -Production leaves this
'   module out.
'
'   The module also runs in LibreOffice Calc with VBA support for the automated
'   tests. It needs no references beyond the defaults.
'
'   The files are written to the folder of temporary files and deleted after each
'   read.
'
' PUBLIC SURFACE
'   Test_CsvReader_Silent, Test_CsvReader_Report.
'   TextBytes, TestFilePath, WriteBytes, DeleteFile: the bytes of a test file, its
'   path in the folder of temporary files, its write and its delete, which TEST_Staging
'   uses too.
'
' STATE OWNERSHIP
'   None: no sheet or workbook state is read or changed. The result of the reader is
'   left empty.
'
' UPDATED
'   2026-12-14
'===============================================================================

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const BINARY_COMPARE    As Long = 0                         'vbBinaryCompare
    Private Const FILE_NAME         As String = "frtb-asa-csv-test.csv" 'File the cases are written to

    'Fields of a case of TEST_CsvData.CsvCases, from the lower bound of its Array
    Private Const CASE_NAME         As Long = 0     'Name
    Private Const CASE_KIND         As Long = 1     'Kind of file
    Private Const CASE_MAX_BYTES    As Long = 2     'Limit in bytes, -1 for the limit of the format
    Private Const CASE_MAX_RECORDS  As Long = 3     'Limit in records, -1 for the limit of the format
    Private Const CASE_BYTES        As Long = 4     'Bytes of the file as hexadecimal digits
    Private Const CASE_FIRST_RECORD As Long = 5     'Values of the first record as code units, or an empty text
    Private Const CASE_VARIANTS     As Long = 6     'Array of variants

    'Fields of a variant
    Private Const VARIANT_FORM      As Long = 0     '0 as written, 1 with a byte order mark, 2 with CRLF line ends
    Private Const VARIANT_FINDINGS  As Long = 1     'Findings, one CODE|line|record|column per line
    Private Const VARIANT_ACCEPTED  As Long = 2     'The file has no finding
    Private Const VARIANT_READABLE  As Long = 3     'The file has no structural finding
    Private Const VARIANT_RECORDS   As Long = 4     'Records kept
    Private Const VARIANT_VALUES    As Long = 5     'Checksum of the values and lines of the kept records
    Private Const VARIANT_MESSAGES  As Long = 6     'Checksum of the messages of the findings

    Private Const FORM_MARK         As Long = 1     'With a byte order mark
    Private Const FORM_CRLF         As Long = 2     'With CRLF line ends


'
'-------------------------------------------------------------------------------
'
'                                 PUBLIC MACROS
'
'-------------------------------------------------------------------------------
'

Public Function Test_CsvReader_Silent() As Long

'
'-------------------------------------------------------------------------------
'                             CHECK THE CSV READER
'-------------------------------------------------------------------------------
' PURPOSE
'   Asserts that the reader of the workbook finds in every case what the reference
'   reader finds, and that it returns the values as the file holds them.
'
' WHY THIS EXISTS
'   The import relies on the reader for the same findings as the format and for
'   values that no conversion has touched.
'
' INPUTS
'   None
'
' RETURNS
'   The number of files read from the cases: CSV_CASE_CHECKS when every case ran.
'
' BEHAVIOR
'   For every case and each of its variants, builds the bytes of the file and reads
'   them from the array and from a file; then checks the values that Excel would
'   convert, the characters outside ASCII, and the outcome of a file that cannot be
'   read.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP at the first difference; shows no dialog.
'
' DEPENDENCIES
'   CsvCases, CaseBytes, CheckArrayRead, CheckFileRead, CheckExactValues,
'   CheckFailures, ClearCsvResult.
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_Csv.Test_CsvReader_Silent"

    Dim CsvCase                 As Variant  'Case being read
    Dim Variants                As Variant  'Its variants
    Dim VariantIndex            As Long     'Variant being read
    Dim FileBytes()             As Byte     'Bytes of the file
    Dim ByteCount               As Long     'Number of bytes
    Dim CaseLabel               As String   'Case and variant, for a failure
    Dim Checks                  As Long     'Files read

'-------------------------------------------------------------------------------
' READ THE CASES
'-------------------------------------------------------------------------------
    'Read every variant of every case from an array and from a file
        For Each CsvCase In CsvCases()
            Variants = CsvCase(CASE_VARIANTS)
            For VariantIndex = LBound(Variants) To UBound(Variants)
                CaseLabel = CStr(CsvCase(CASE_NAME)) & ", form " & CStr(Variants(VariantIndex)(VARIANT_FORM))
                ByteCount = CaseBytes(CStr(CsvCase(CASE_BYTES)), CLng(Variants(VariantIndex)(VARIANT_FORM)), FileBytes)
                CheckArrayRead CaseLabel, CsvCase, Variants(VariantIndex), FileBytes, ByteCount
                CheckFileRead CaseLabel, CsvCase, Variants(VariantIndex), FileBytes, ByteCount
                Checks = Checks + 1
            Next VariantIndex
        Next CsvCase
        If Checks <> CSV_CASE_CHECKS Then
            Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                "Read " & CStr(Checks) & " files of the cases, expected " & CStr(CSV_CASE_CHECKS)
        End If

'-------------------------------------------------------------------------------
' CHECK THE VALUES AND THE FAILURES
'-------------------------------------------------------------------------------
    'Check the values Excel would convert and the files that cannot be read
        CheckExactValues
        CheckFailures
        ClearCsvResult

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the number of files read
        Test_CsvReader_Silent = Checks

End Function

Public Function Test_CsvReader_Report() As String

'
'-------------------------------------------------------------------------------
'                      REPORT THE CHECK OF THE CSV READER
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs Test_CsvReader_Silent and returns its outcome as one text.
'
' WHY THIS EXISTS
'   A caller outside VBA, such as the automated tests, reads the first difference
'   from the returned text; an error raised in a macro does not reach it.
'
' INPUTS
'   None
'
' RETURNS
'   PASS: N files, or FAIL: followed by the first difference.
'
' BEHAVIOR
'   Runs the check and turns its error, if any, into the returned text.
'
' ERROR POLICY
'   Does not raise and shows no dialog.
'
' DEPENDENCIES
'   Test_CsvReader_Silent.
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_Csv.Test_CsvReader_Report"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route errors to the handler
        On Error GoTo Failed

'-------------------------------------------------------------------------------
' RUN THE CHECK
'-------------------------------------------------------------------------------
    'Run the check and report the files read
        Test_CsvReader_Report = "PASS: " & CStr(Test_CsvReader_Silent()) & " files"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Return the outcome
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Return the first difference
        Test_CsvReader_Report = "FAIL: " & Err.Description

End Function

'
'-------------------------------------------------------------------------------
'
'                                    CHECKS
'
'-------------------------------------------------------------------------------
'

Private Sub CheckArrayRead( _
    ByVal caseLabel As String, _
    ByVal csvCase As Variant, _
    ByVal expected As Variant, _
    ByRef fileBytes() As Byte, _
    ByVal byteCount As Long)
'
'-------------------------------------------------------------------------------
'                          CHECK A READ FROM AN ARRAY
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the bytes of one file with ReadCsvBytes and asserts the result.
'
' WHY THIS EXISTS
'   Every case must give the findings and the values of the reference reader.
'
' INPUTS
'   caseLabel
'     Case and variant, for a failure
'
'   csvCase
'     Case of TEST_CsvData
'
'   expected
'     Variant of the case
'
'   fileBytes, byteCount
'     Bytes of the file and their number
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads with the limits of the case, checks the returned value against the
'   accepted flag and compares the whole result.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP at the first difference.
'
' DEPENDENCIES
'   ReadCsvBytes, AssertSame, CompareCsvResult.
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_Csv.CheckArrayRead"

    Dim Accepted                As Boolean  'Value ReadCsvBytes returned

'-------------------------------------------------------------------------------
' READ AND COMPARE
'-------------------------------------------------------------------------------
    'Read the bytes with the limits of the case and compare the result
        Accepted = ReadCsvBytes(CStr(csvCase(CASE_KIND)), fileBytes, byteCount, _
            CLng(csvCase(CASE_MAX_BYTES)), CLng(csvCase(CASE_MAX_RECORDS)))
        AssertSame caseLabel & ", array: returned value", CStr(CBool(expected(VARIANT_ACCEPTED))), CStr(Accepted)
        CompareCsvResult caseLabel & ", array", csvCase, expected

End Sub

Private Sub CheckFileRead( _
    ByVal caseLabel As String, _
    ByVal csvCase As Variant, _
    ByVal expected As Variant, _
    ByRef fileBytes() As Byte, _
    ByVal byteCount As Long)
'
'-------------------------------------------------------------------------------
'                           CHECK A READ FROM A FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the bytes of one file to disk, reads the file and asserts the result.
'
' WHY THIS EXISTS
'   The import reads files: the read from disk must give the same result as the
'   bytes, and the silent entry point must tell the outcome.
'
' INPUTS
'   caseLabel
'     Case and variant, for a failure
'
'   csvCase
'     Case of TEST_CsvData
'
'   expected
'     Variant of the case
'
'   fileBytes, byteCount
'     Bytes of the file and their number
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   A case with the limits of the format goes through M_Main.ReadCsv_Silent, whose
'   text is compared; a case with limits of its own goes through ReadCsvFile. The
'   whole result is compared in both, and the file is deleted.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP at the first difference; the file is deleted
'   first.
'
' DEPENDENCIES
'   TestFilePath, WriteBytes, DeleteFile, ReadCsv_Silent, ReadCsvFile, AssertSame,
'   CompareCsvResult.
'
' NOTES
'   A file above a limit of its own is refused by its size, before it is read, and
'   the reference reader gives the same finding for its bytes.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_Csv.CheckFileRead"

    Dim FilePath                As String   'File the bytes are written to
    Dim Findings                As Variant  'Expected findings
    Dim Outcome                 As String   'Text the silent entry point must return
    Dim Returned                As String   'Text it returned
    Dim ErrorNumber             As Long     'Number of the error met
    Dim ErrorSource             As String   'Its source
    Dim ErrorText               As String   'Its message

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route errors to the handler, which deletes the file
        On Error GoTo Failed
        FilePath = TestFilePath()
        WriteBytes FilePath, fileBytes, byteCount

'-------------------------------------------------------------------------------
' READ AND COMPARE
'-------------------------------------------------------------------------------
    'Read through the silent entry point, or with the limits of the case
        If CLng(csvCase(CASE_MAX_BYTES)) < 0 And CLng(csvCase(CASE_MAX_RECORDS)) < 0 Then
            If CBool(expected(VARIANT_ACCEPTED)) Then
                Outcome = "RESULT=ACCEPTED; records=" & CStr(expected(VARIANT_RECORDS))
            Else
                Findings = Split(CStr(expected(VARIANT_FINDINGS)), vbLf)
                Outcome = "RESULT=REJECTED; findings=" & CStr(UBound(Findings) - LBound(Findings) + 1) & _
                    "; first=" & CStr(Findings(LBound(Findings)))
            End If
            Returned = ReadCsv_Silent(CStr(csvCase(CASE_KIND)), FilePath)
            AssertSame caseLabel & ", file: outcome", Outcome, Returned
        Else
            ReadCsvFile CStr(csvCase(CASE_KIND)), FilePath, CLng(csvCase(CASE_MAX_BYTES)), _
                CLng(csvCase(CASE_MAX_RECORDS))
        End If
        CompareCsvResult caseLabel & ", file", csvCase, expected
        DeleteFile FilePath

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Delete the file and pass the error on
        ErrorNumber = Err.Number
        ErrorSource = Err.Source
        ErrorText = Err.Description
        DeleteFile FilePath
        Err.Raise ErrorNumber, ErrorSource, ErrorText 'Keeps the source of the first error; style-ignore: RaiseSource

End Sub

Private Sub CompareCsvResult(ByVal caseLabel As String, ByVal csvCase As Variant, ByVal expected As Variant)

'
'-------------------------------------------------------------------------------
'                         COMPARE THE RESULT OF A READ
'-------------------------------------------------------------------------------
' PURPOSE
'   Asserts that the result the reader holds is the result of the reference reader.
'
' WHY THIS EXISTS
'   The read from an array and the read from a file must give the same result, so
'   both are compared here.
'
' INPUTS
'   caseLabel
'     Case, variant and source of the bytes, for a failure
'
'   csvCase
'     Case of TEST_CsvData
'
'   expected
'     Variant of the case
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Compares the kind, the two flags, the findings as text, the number of kept
'   records, the checksum of their values and lines, the checksum of the messages
'   and, when the case gives them, the values of the first record.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP at the first difference.
'
' DEPENDENCIES
'   The result functions of CORE_CsvReader, AssertSame, FeedNumber, FeedText,
'   UnitsText.
'
' NOTES
'   The checksums are those of tools/build_csv_modules.py.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_Csv.CompareCsvResult"

    Dim Findings                As String   'Findings of the reader, one per line
    Dim FindingIndex            As Long     'Finding being read
    Dim RecordIndex             As Long     'Record being read
    Dim ColumnIndex             As Long     'Column being read
    Dim Checksum                As Long     'Checksum being computed
    Dim FirstRecord             As String   'Values of the first record as code units

'-------------------------------------------------------------------------------
' COMPARE THE FLAGS AND THE FINDINGS
'-------------------------------------------------------------------------------
    'The kind and the two flags
        AssertSame caseLabel & ": kind", CStr(csvCase(CASE_KIND)), CsvKind()
        AssertSame caseLabel & ": accepted", CStr(CBool(expected(VARIANT_ACCEPTED))), CStr(CsvAccepted())
        AssertSame caseLabel & ": readable", CStr(CBool(expected(VARIANT_READABLE))), CStr(CsvReadable())
    'The findings, in the order of the format, and their messages
        Checksum = CSV_HASH_START
        For FindingIndex = 1 To CsvFindingCount()
            If FindingIndex > 1 Then Findings = Findings & vbLf
            Findings = Findings & CsvFindingText(FindingIndex)
            AssertSame caseLabel & ": finding " & CStr(FindingIndex) & " from its parts", CsvFindingText(FindingIndex), _
                CsvFindingCode(FindingIndex) & "|" & CStr(CsvFindingLine(FindingIndex)) & "|" & _
                CStr(CsvFindingRecord(FindingIndex)) & "|" & CsvFindingColumn(FindingIndex)
            Checksum = FeedText(Checksum, CsvFindingMessage(FindingIndex))
        Next FindingIndex
        AssertSame caseLabel & ": findings", CStr(expected(VARIANT_FINDINGS)), Findings
        AssertSame caseLabel & ": checksum of the messages", CStr(expected(VARIANT_MESSAGES)), CStr(Checksum)

'-------------------------------------------------------------------------------
' COMPARE THE RECORDS
'-------------------------------------------------------------------------------
    'The number of kept records, their lines and their values
        AssertSame caseLabel & ": records", CStr(expected(VARIANT_RECORDS)), CStr(CsvRecordCount())
        Checksum = CSV_HASH_START
        For RecordIndex = 1 To CsvRecordCount()
            Checksum = FeedNumber(Checksum, CsvRecordLine(RecordIndex))
            For ColumnIndex = 1 To CsvColumnCount()
                Checksum = FeedText(Checksum, CsvValue(RecordIndex, ColumnIndex))
            Next ColumnIndex
        Next RecordIndex
        AssertSame caseLabel & ": checksum of the values", CStr(expected(VARIANT_VALUES)), CStr(Checksum)
    'The values of the first record, when the case gives them
        If CStr(csvCase(CASE_FIRST_RECORD)) <> vbNullString Then
            For ColumnIndex = 1 To CsvColumnCount()
                If ColumnIndex > 1 Then FirstRecord = FirstRecord & ","
                FirstRecord = FirstRecord & UnitsText(CsvValue(1, ColumnIndex))
            Next ColumnIndex
            AssertSame caseLabel & ": first record", CStr(csvCase(CASE_FIRST_RECORD)), FirstRecord
        End If

End Sub

Private Sub CheckExactValues()

'
'-------------------------------------------------------------------------------
'                     CHECK THE VALUES EXCEL WOULD CONVERT
'-------------------------------------------------------------------------------
' PURPOSE
'   Asserts that the reader returns as text, character by character, the values that
'   Excel changes when it opens a CSV file, and the characters outside ASCII.
'
' WHY THIS EXISTS
'   This is why the workbook reads the bytes itself: 1E5 must not become 100000, a
'   leading zero must stay and a decimal point must not depend on the regional
'   settings.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads a Delta file whose values look like numbers, dates and Booleans, one of them
'   in quotes, and whose comment holds a letter with an accent, the euro sign and a
'   character above U+FFFF; compares each value with the text of the file.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP at the first difference.
'
' DEPENDENCIES
'   TextBytes, ReadCsvBytes, CsvValue, AssertSame, UnitsText.
'
' NOTES
'   The identifier 007 and the bucket 1E5 are texts of the file; the tenor 0.50 and
'   the sensitivity 1E5 are numbers of the format, kept as their text.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_Csv.CheckExactValues"
    Const HEADER_LINE           As String = "ID;RiskClass;Bucket;Qualifier;SubType;Tenor;Sensitivity;Comment"
    'UTF-8 bytes of an e with an acute accent, the euro sign and U+1F601
    Const COMMENT_BYTES         As String = "C3A9E282ACF09F9881"
    'The same characters as UTF-16 code units
    Const COMMENT_UNITS         As String = "00E920ACD83DDE01"

    Dim FileBytes()             As Byte     'Bytes of the file
    Dim ByteCount               As Long     'Number of bytes
    Dim Expected                As Variant  'Values of each record, in the order of the header
    Dim RecordIndex             As Long     'Record being compared
    Dim ColumnIndex             As Long     'Column being compared

'-------------------------------------------------------------------------------
' READ THE FILE
'-------------------------------------------------------------------------------
    'Two records of values that Excel converts, the second with characters outside ASCII
        ByteCount = TextBytes(HEADER_LINE & vbLf & _
            "007;GIRR;1E5;01/02;TRUE;0.50;1E5;1,5" & vbLf & _
            "0012;FX;3-4;""x;""""y"""""";YIELD;10;-0.0;", COMMENT_BYTES, FileBytes)
        Expected = Array( _
            Array("007", "GIRR", "1E5", "01/02", "TRUE", "0.50", "1E5", "1,5"), _
            Array("0012", "FX", "3-4", "x;""y""", "YIELD", "10", "-0.0", vbNullString))
        If Not ReadCsvBytes("Delta", FileBytes, ByteCount) Then
            Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                "The file of exact values is rejected: " & CsvFindingText(1)
        End If

'-------------------------------------------------------------------------------
' COMPARE THE VALUES
'-------------------------------------------------------------------------------
    'Every value is the text of the file
        AssertSame "exact values: records", "2", CStr(CsvRecordCount())
        For RecordIndex = 1 To 2
            For ColumnIndex = 1 To 7
                AssertSame "exact values: record " & CStr(RecordIndex) & ", column " & CStr(ColumnIndex), _
                    CStr(Expected(RecordIndex - 1)(ColumnIndex - 1)), CsvValue(RecordIndex, ColumnIndex)
            Next ColumnIndex
        Next RecordIndex
        AssertSame "exact values: comment of record 1", "1,5", CsvValue(1, 8)
    'The characters outside ASCII are the code units of the same characters
        AssertSame "exact values: comment of record 2", COMMENT_UNITS, UnitsText(CsvValue(2, 8))

End Sub

Private Sub CheckFailures()

'
'-------------------------------------------------------------------------------
'                      CHECK THE FILES THAT CANNOT BE READ
'-------------------------------------------------------------------------------
' PURPOSE
'   Asserts the outcome of the silent entry point for a file that does not exist and
'   for an unknown kind.
'
' WHY THIS EXISTS
'   Neither is a finding of the format; the entry point must tell them without
'   raising.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads a path with no file and a kind the format does not have, and checks that
'   the outcome starts with RESULT=FAILED and that the result of the reader is empty.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP at the first difference.
'
' DEPENDENCIES
'   TestFilePath, DeleteFile, ReadCsv_Silent, AssertSame.
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_Csv.CheckFailures"
    Const FAILED_START          As String = "RESULT=FAILED; error="

    Dim FilePath                As String   'Path with no file
    Dim Returned                As String   'Outcome of the silent entry point

'-------------------------------------------------------------------------------
' CHECK THE OUTCOMES
'-------------------------------------------------------------------------------
    'A file that does not exist
        FilePath = TestFilePath()
        DeleteFile FilePath
        Returned = ReadCsv_Silent("Delta", FilePath)
        AssertSame "missing file: outcome " & Returned, FAILED_START, Left$(Returned, Len(FAILED_START))
        AssertSame "missing file: names the file", CStr(True), _
            CStr(InStr(1, Returned, "Cannot read the file '" & FilePath & "': ", BINARY_COMPARE) > 0)
        AssertSame "missing file: findings", "0", CStr(CsvFindingCount())
    'A kind the format does not have, also when only the case differs
        Returned = ReadCsv_Silent("delta", FilePath)
        AssertSame "unknown kind: outcome " & Returned, FAILED_START, Left$(Returned, Len(FAILED_START))
        AssertSame "unknown kind: names the kind", CStr(True), CStr(InStr(1, Returned, "'delta'", BINARY_COMPARE) > 0)

End Sub

'
'-------------------------------------------------------------------------------
'
'                                    HELPERS
'
'-------------------------------------------------------------------------------
'

Private Sub AssertSame(ByVal what As String, ByVal expected As String, ByVal actual As String)

'
'-------------------------------------------------------------------------------
'                        ASSERT THAT TWO TEXTS ARE EQUAL
'-------------------------------------------------------------------------------
' PURPOSE
'   Raises when a text of the reader is not the expected text.
'
' WHY THIS EXISTS
'   Every comparison of the module fails the same way, with both texts.
'
' INPUTS
'   what
'     What is compared, for the message
'
'   expected
'     Text of the reference reader
'
'   actual
'     Text of the reader of the workbook
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Compares the two texts character by character, by case.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP with both texts when they differ.
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' COMPARE
'-------------------------------------------------------------------------------
    'Raise with both texts when they differ
        If StrComp(expected, actual, BINARY_COMPARE) <> 0 Then
            Err.Raise vbObjectError + ERR_APP, "TEST_Csv", _
                what & ": expected [" & expected & "], found [" & actual & "]"
        End If

End Sub

Private Function CaseBytes(ByVal hexText As String, ByVal form As Long, ByRef fileBytes() As Byte) As Long

'
'-------------------------------------------------------------------------------
'                           BUILD THE BYTES OF A CASE
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds the bytes of a file from the hexadecimal digits of a case, in one of its
'   three forms.
'
' WHY THIS EXISTS
'   A case is kept once; the forms with a byte order mark and with CRLF line ends are
'   made from it, as the reference tests make them.
'
' INPUTS
'   hexText
'     Bytes of the file as written, two hexadecimal digits each
'
'   form
'     0 as written, 1 with a byte order mark before the bytes, 2 with every line
'     feed after a carriage return
'
'   fileBytes
'     Receives the bytes, from 0; one unused byte for an empty file
'
' RETURNS
'   The number of bytes.
'
' BEHAVIOR
'   Sizes the array for the largest form, writes the bytes and returns their number.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_Csv.CaseBytes"
    Const BYTE_LF               As Long = 10    'Line feed
    Const BYTE_CR               As Long = 13    'Carriage return

    Dim SourceCount             As Long     'Bytes of the file as written
    Dim SourceIndex             As Long     'Byte being read
    Dim Current                 As Long     'Its value
    Dim Written                 As Long     'Bytes written

'-------------------------------------------------------------------------------
' WRITE THE BYTES
'-------------------------------------------------------------------------------
    'Size the array for a mark and for a carriage return before every byte
        SourceCount = Len(hexText) \ 2
        ReDim fileBytes(0 To 2 * SourceCount + 3)
    'Start with the mark
        If form = FORM_MARK Then
            fileBytes(0) = &HEF
            fileBytes(1) = &HBB
            fileBytes(2) = &HBF
            Written = 3
        End If
    'Write each byte, after a carriage return for a line feed of the CRLF form
        For SourceIndex = 1 To SourceCount
            Current = CLng("&H" & Mid$(hexText, 2 * SourceIndex - 1, 2))
            If form = FORM_CRLF And Current = BYTE_LF Then
                fileBytes(Written) = BYTE_CR
                Written = Written + 1
            End If
            fileBytes(Written) = Current
            Written = Written + 1
        Next SourceIndex

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the number of bytes
        CaseBytes = Written

End Function

Public Function TextBytes(ByVal asciiText As String, ByVal moreHex As String, ByRef fileBytes() As Byte) As Long

'
'-------------------------------------------------------------------------------
'                           BUILD THE BYTES OF A TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds the bytes of a file from an ASCII text followed by bytes given as
'   hexadecimal digits.
'
' WHY THIS EXISTS
'   The module is ASCII, so a test writes its file as text and adds the bytes of the
'   characters outside ASCII.
'
' INPUTS
'   asciiText
'     Text of the file; every character is below 128
'
'   moreHex
'     Bytes to add after the text, two hexadecimal digits each
'
'   fileBytes
'     Receives the bytes, from 0
'
' RETURNS
'   The number of bytes.
'
' BEHAVIOR
'   Writes one byte per character of the text, then the added bytes.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_Csv.TextBytes"

    Dim CharIndex               As Long     'Character or added byte being written
    Dim Written                 As Long     'Bytes written

'-------------------------------------------------------------------------------
' WRITE THE BYTES
'-------------------------------------------------------------------------------
    'One byte per character, then the added bytes
        ReDim fileBytes(0 To Len(asciiText) + Len(moreHex) \ 2)
        For CharIndex = 1 To Len(asciiText)
            fileBytes(Written) = AscW(Mid$(asciiText, CharIndex, 1))
            Written = Written + 1
        Next CharIndex
        For CharIndex = 1 To Len(moreHex) \ 2
            fileBytes(Written) = CLng("&H" & Mid$(moreHex, 2 * CharIndex - 1, 2))
            Written = Written + 1
        Next CharIndex

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the number of bytes
        TextBytes = Written

End Function

Private Function UnitsText(ByVal value As String) As String

'
'-------------------------------------------------------------------------------
'                        WRITE A TEXT AS ITS CODE UNITS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns a text as its UTF-16 code units, four hexadecimal digits each.
'
' WHY THIS EXISTS
'   The module is ASCII: a value with other characters is compared through its code
'   units.
'
' INPUTS
'   value
'     Text to write
'
' RETURNS
'   The code units, without a separator.
'
' BEHAVIOR
'   Writes each code unit as four digits.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   AscW gives a negative number for a code unit from 8000 in Excel; the mask makes
'   it the code unit again.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_Csv.UnitsText"

    Dim CharIndex               As Long     'Character being written
    Dim Written                 As String   'Code units so far

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Write four digits per code unit
        For CharIndex = 1 To Len(value)
            Written = Written & Right$("000" & Hex$(AscW(Mid$(value, CharIndex, 1)) And &HFFFF&), 4)
        Next CharIndex
        UnitsText = Written

End Function

Private Function FeedNumber(ByVal checksum As Long, ByVal item As Long) As Long

'
'-------------------------------------------------------------------------------
'                          ADD A NUMBER TO A CHECKSUM
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the checksum after one more number.
'
' WHY THIS EXISTS
'   The values and the messages of a case are compared through a checksum, which the
'   generator of TEST_CsvData computes the same way.
'
' INPUTS
'   checksum
'     Checksum so far, below CSV_HASH_MODULUS
'
'   item
'     Number to add, not negative
'
' RETURNS
'   The new checksum.
'
' BEHAVIOR
'   Multiplies the checksum by CSV_HASH_FACTOR, adds the number and takes the
'   remainder by CSV_HASH_MODULUS.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   The product stays below the largest Long.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the checksum with the number
        FeedNumber = (checksum * CSV_HASH_FACTOR + item) Mod CSV_HASH_MODULUS

End Function

Private Function FeedText(ByVal checksum As Long, ByVal value As String) As Long

'
'-------------------------------------------------------------------------------
'                           ADD A TEXT TO A CHECKSUM
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the checksum after one more text.
'
' WHY THIS EXISTS
'   A checksum of texts must change with their lengths as well as their characters.
'
' INPUTS
'   checksum
'     Checksum so far
'
'   value
'     Text to add
'
' RETURNS
'   The new checksum.
'
' BEHAVIOR
'   Adds the number of code units of the text, then each code unit plus one.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   FeedNumber.
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_Csv.FeedText"

    Dim CharIndex               As Long     'Character being added
    Dim Updated                 As Long     'Checksum so far

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Add the length, then every code unit plus one
        Updated = FeedNumber(checksum, Len(value))
        For CharIndex = 1 To Len(value)
            Updated = FeedNumber(Updated, (AscW(Mid$(value, CharIndex, 1)) And &HFFFF&) + 1)
        Next CharIndex
        FeedText = Updated

End Function

Public Function TestFilePath() As String

'
'-------------------------------------------------------------------------------
'                       RETURN THE PATH OF THE TEST FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the path of the file the cases are written to, in the folder of
'   temporary files.
'
' WHY THIS EXISTS
'   The test needs a folder it can write to, in Excel on Windows and in LibreOffice
'   on Linux.
'
' INPUTS
'   None
'
' RETURNS
'   The full path of the file.
'
' BEHAVIOR
'   Takes the folder from the environment: TEMP, then TMPDIR, then /tmp; joins the
'   file name with the separator the folder uses.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_Csv.TestFilePath"

    Dim Folder                  As String   'Folder of temporary files
    Dim Separator               As String   'Separator of its path

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Take the folder of temporary files and join the file name
        Folder = Environ$("TEMP")
        If Folder = vbNullString Then Folder = Environ$("TMPDIR")
        If Folder = vbNullString Then Folder = "/tmp"
        Separator = "/"
        If InStr(1, Folder, "\", BINARY_COMPARE) > 0 Then Separator = "\"
        If Right$(Folder, 1) = Separator Then Separator = vbNullString
        TestFilePath = Folder & Separator & FILE_NAME

End Function

Public Sub WriteBytes(ByVal filePath As String, ByRef fileBytes() As Byte, ByVal byteCount As Long)

'
'-------------------------------------------------------------------------------
'                             WRITE BYTES TO A FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the bytes of a case to a new file.
'
' WHY THIS EXISTS
'   The read from disk needs the exact bytes of the case, also those that are not
'   text.
'
' INPUTS
'   filePath
'     Full path of the file; an existing file is replaced
'
'   fileBytes, byteCount
'     Bytes to write, from the lower bound of the array, and their number
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Deletes the file, copies the bytes into an array of their exact size and writes
'   it; an empty file is created without a byte.
'
' ERROR POLICY
'   An error of the file system is passed on; the file is closed first.
'
' DEPENDENCIES
'   DeleteFile.
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_Csv.WriteBytes"

    Dim FileNumber              As Long     'Number of the open file
    Dim IsOpen                  As Boolean  'The file is open
    Dim Exact()                 As Byte     'The bytes, in an array of their size
    Dim ByteIndex               As Long     'Byte being copied
    Dim ErrorNumber             As Long     'Number of the error met
    Dim ErrorSource             As String   'Its source
    Dim ErrorText               As String   'Its message

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route errors to the handler and start from no file
        On Error GoTo Failed
        DeleteFile filePath

'-------------------------------------------------------------------------------
' WRITE THE FILE
'-------------------------------------------------------------------------------
    'Write the bytes; an empty file is only created
        FileNumber = FreeFile
        Open filePath For Binary Access Write As #FileNumber
        IsOpen = True
        If byteCount > 0 Then
            ReDim Exact(0 To byteCount - 1)
            For ByteIndex = 0 To byteCount - 1
                Exact(ByteIndex) = fileBytes(LBound(fileBytes) + ByteIndex)
            Next ByteIndex
            Put #FileNumber, 1, Exact
        End If
        Close #FileNumber
        IsOpen = False

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Close the file and pass the error on
        ErrorNumber = Err.Number
        ErrorSource = Err.Source
        ErrorText = Err.Description
        On Error Resume Next
        If IsOpen Then Close #FileNumber
        On Error GoTo 0
        Err.Raise ErrorNumber, ErrorSource, ErrorText 'Keeps the source of the first error; style-ignore: RaiseSource

End Sub

Public Sub DeleteFile(ByVal filePath As String)

'
'-------------------------------------------------------------------------------
'                                 DELETE A FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Deletes the test file when it exists.
'
' WHY THIS EXISTS
'   A file written for one case must not be read by the next.
'
' INPUTS
'   filePath
'     Full path of the file
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Deletes the file and ignores the error of a file that is not there.
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DELETE
'-------------------------------------------------------------------------------
    'Delete the file; a missing file is not an error
        On Error Resume Next
        Kill filePath
        On Error GoTo 0

End Sub
