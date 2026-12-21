Attribute VB_Name = "CORE_CsvReader"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: CORE_CsvReader
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads one CSV input file as bytes and returns the text of every record, in the
'   column order of its input sheet, with the physical line of each record and the
'   findings of the file.
'
' WHY THIS EXISTS
'   A file opened by Excel is converted on the way in: 1E5 becomes a number, a leading
'   zero is lost and the decimal separator follows the regional settings. The import
'   needs the values exactly as the file holds them, so the workbook reads the bytes
'   itself and checks them against the format before anything is staged.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   ReadCsvFile refuses a file above the size limit before it reads a byte, then
'   reads the bytes; ReadCsvBytes checks that they are UTF-8, splits them into
'   records with the quoting rules of the format, matches the header by name and
'   checks every field by the type of its column. The module keeps the result of the
'   last read: the records, their lines and the findings, sorted as the format says.
'   CheckStagedFields checks the rows of a staging sheet with the same checks of a
'   field and keeps their findings the same way (#527).
'
' ERROR POLICY
'   A fault of the file is a finding, not an error. An unknown kind and a file that
'   cannot be read raise vbObjectError + ERR_APP. An index outside the result raises
'   error 9.
'
' DEPENDENCIES
'   CORE_CsvSchema (the format), CORE_Util (ERR_APP, KeyExists, AddKey).
'
' NOTES
'   The format is docs/csv/CSV_CONTRACT.md; its reference reader is
'   tools/csv_contract.py, and TEST_Csv runs the same cases through both.
'
'   The module converts nothing: no number, date or Boolean is made of a text, and a
'   number is checked on its characters. It does not reach a worksheet or a workbook.
'
'   The bytes are checked and split as bytes: the delimiter, the quote and the line
'   ends are single bytes that UTF-8 uses for nothing else. Only the fields the
'   result keeps are turned into text.
'
'   FileLen is a 32-bit number: a file of 2 GiB or more is refused by its size, and a
'   file whose end is not where its size says, as for 4 GiB or more, raises.
'
'   The module also runs in LibreOffice Calc with VBA support for the automated
'   tests. It needs no references beyond the defaults.
'
' PUBLIC SURFACE
'   ReadCsvFile, ReadCsvBytes, CheckStagedFields, ClearCsvResult; CsvKind, CsvAccepted,
'   CsvReadable, CsvColumnCount, CsvRecordCount, CsvValue, CsvRecordLine;
'   CsvFindingCount, CsvFindingCode, CsvFindingLine, CsvFindingRecord,
'   CsvFindingColumn, CsvFindingMessage, CsvFindingText.
'
' STATE OWNERSHIP
'   Owns the result of the last read and, during a read, the columns of its kind and
'   the fields of the record being read.
'
' UPDATED
'   2026-12-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const BINARY_COMPARE    As Long = 0         'vbBinaryCompare
    Private Const BYTE_TAB          As Long = 9         'Tab
    Private Const BYTE_LF           As Long = 10        'Line feed
    Private Const BYTE_CR           As Long = 13        'Carriage return
    Private Const BYTE_SPACE        As Long = 32        'Space; a lower character is a control character
    Private Const BYTE_DELETE       As Long = 127       'Delete, the last control character of ASCII
    Private Const FIRST_BLOCK       As Long = 64        'Records, findings or fields the first block holds; each further block doubles it
    Private Const EXPONENT_CAP      As Long = 100000    'An exponent is not read beyond this: the number is out of range long before

    'Type letters of CORE_CsvSchema.CsvColumnTypes
    Private Const TYPE_TEXT         As String = "T"
    Private Const TYPE_NUMBER       As String = "N"

    'Details of the findings CSV-ENCODING and CSV-SYNTAX, as the reference reader words them
    Private Const DETAIL_NOT_UTF8       As String = "The file is not valid UTF-8"
    Private Const DETAIL_SECOND_MARK    As String = "The file starts with a second byte order mark"
    Private Const DETAIL_NUL            As String = "The file holds a NUL character"
    Private Const DETAIL_BARE_CR        As String = "A carriage return without a line feed"
    Private Const DETAIL_AFTER_QUOTE    As String = "Text after the closing quote of a field"
    Private Const DETAIL_QUOTE_INSIDE   As String = "A quote inside a field that does not start with a quote"
    Private Const DETAIL_NOT_CLOSED     As String = "A quoted field is not closed"

'-------------------------------------------------------------------------------
' PRIVATE STATE
'-------------------------------------------------------------------------------
    'Result of the last read
    Private mKind               As String   'Kind of the file
    Private mAccepted           As Boolean  'The file has no finding
    Private mReadable           As Boolean  'The file has no structural finding
    Private mColumnCount        As Long     'Columns of the kind
    Private mRecordCount        As Long     'Records kept
    Private mRecordCapacity     As Long     'Records mValues and mLines have room for
    Private mValues()           As String   'Values of the kept records: (record - 1) * mColumnCount + column
    Private mLines()            As Long     'Physical line of each kept record
    Private mFindingCount       As Long     'Findings kept
    Private mFindingCapacity    As Long     'Findings the five arrays have room for
    Private mStructuralCount    As Long     'Structural findings among them
    Private mFindingCode()      As String   'Code of each finding
    Private mFindingLine()      As Long     'Physical line, 0 for the whole file
    Private mFindingRecord()    As Long     'Record, 0 for the header or the whole file
    Private mFindingColumn()    As String   'Column, empty when the finding is not about one field
    Private mFindingMessage()   As String   'Message

    'Columns of the kind, in the order of the input sheet
    Private mNames()            As String   'Name
    Private mTypes()            As String   'Type letter
    Private mRequired()         As Boolean  'Every record needs a value
    Private mAllowed()          As String   'Values of a code column, between and around separators
    Private mAllowedText()      As String   'The same values as the message lists them

    'Bytes of the format
    Private mDelimiter          As Long     'Delimiter
    Private mQuote              As Long     'Quote

    'Read in progress
    Private mLimitRecords       As Long     'Most records after the header
    Private mParsed             As Long     'Records read so far, the header among them
    Private mHeaderCount        As Long     'Fields of the header
    Private mHeaderStop         As Boolean  'The header has a finding: the records are not checked
    Private mPosition()         As Long     'Field of the header that holds each column
    Private mFieldCount         As Long     'Fields of the record being read
    Private mFieldCapacity      As Long     'Fields the three arrays have room for
    Private mFieldStart()       As Long     'First byte of each field kept
    Private mFieldLength()      As Long     'Bytes of each field kept, without its quotes
    Private mFieldEscaped()     As Boolean  'The field holds a doubled quote
    Private mRecordBlank        As Boolean  'Every field of the record so far is empty
    Private mTextControl        As Boolean  'The last text made by DecodeField holds a control character


'
'-------------------------------------------------------------------------------
'
'                                    READING
'
'-------------------------------------------------------------------------------
'

Public Function ReadCsvFile( _
    ByVal kind As String, _
    ByVal path As String, _
    Optional ByVal maxBytes As Long = -1, _
    Optional ByVal maxRecords As Long = -1) As Boolean
'
'-------------------------------------------------------------------------------
'                                READ A CSV FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads one CSV input file from disk and keeps its records and findings.
'
' WHY THIS EXISTS
'   The import starts from a file; the size limit must hold before the file is in
'   memory.
'
' INPUTS
'   kind
'     Kind of file, one of CSV_KINDS
'
'   path
'     Full path of the file
'
'   maxBytes
'     Size limit in bytes; -1, the default, for the limit of the format
'
'   maxRecords
'     Limit of the records after the header; -1, the default, for the limit of the
'     format
'
' RETURNS
'   True when the file has no finding.
'
' BEHAVIOR
'   Takes the size of the file; above the limit, keeps the finding CSV-TOO-LARGE and
'   reads nothing. Otherwise reads every byte, checks that the file ends where its
'   size says and passes the bytes to ReadCsvBytes.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP for an unknown kind and for a file that cannot be
'   read, naming the path; the file is closed and the result is empty.
'
' DEPENDENCIES
'   ClearCsvResult, LoadColumns, AddFinding, FindingMessage, ReadCsvBytes.
'
' NOTES
'   FileLen gives a negative number for a file from 2 GiB to 4 GiB: the file is
'   refused with its size. From 4 GiB the size wraps around, so the end of the file
'   is checked after the read.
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
    Const PROC_NAME             As String = "CORE_CsvReader.ReadCsvFile"

    Dim FileNumber              As Long     'Number of the open file
    Dim IsOpen                  As Boolean  'The file is open
    Dim FileSize                As Long     'Size of the file in bytes
    Dim SizeText                As String   'The size as the message shows it
    Dim LimitBytes              As Long     'Size limit of this read
    Dim FileBytes()             As Byte     'Bytes of the file
    Dim Probe                   As Byte     'Byte read after the last one
    Dim AtEnd                   As Boolean  'The file ends where its size says
    Dim Loaded                  As Boolean  'The columns of the kind are loaded
    Dim ErrorNumber             As Long     'Number of the error met
    Dim ErrorSource             As String   'Its source
    Dim ErrorText               As String   'Its message

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route errors to the handler
        On Error GoTo Failed
    'Start from an empty result and take the columns of the kind
        ClearCsvResult
        LoadColumns kind
        Loaded = True
        LimitBytes = CSV_MAX_BYTES
        If maxBytes >= 0 Then LimitBytes = maxBytes

'-------------------------------------------------------------------------------
' REFUSE A FILE ABOVE THE LIMIT
'-------------------------------------------------------------------------------
    'Take the size before the file is opened
        FileSize = FileLen(path)
    'Keep the finding and read nothing
        If FileSize < 0 Or FileSize > LimitBytes Then
            SizeText = CStr(FileSize)
            If FileSize < 0 Then SizeText = CStr(4294967296# + FileSize)
            AddFinding "CSV-TOO-LARGE", 0, 0, vbNullString, _
                FindingMessage("CSV-TOO-LARGE", "size", SizeText, "limit", CStr(LimitBytes))
            Exit Function
        End If

'-------------------------------------------------------------------------------
' READ THE BYTES
'-------------------------------------------------------------------------------
    'Read the whole file; an empty file leaves the one byte of the array unused
        FileNumber = FreeFile
        Open path For Binary Access Read As #FileNumber
        IsOpen = True
        If FileSize > 0 Then
            ReDim FileBytes(0 To FileSize - 1)
            Get #FileNumber, 1, FileBytes
        Else
            ReDim FileBytes(0 To 0)
        End If
    'A read after the last byte must meet the end of the file
        Get #FileNumber, FileSize + 1, Probe
        AtEnd = EOF(FileNumber)
        Close #FileNumber
        IsOpen = False
        If Not AtEnd Then
            Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                "the file does not end where its size says: it has 4 GiB or more, or it changed while it was read"
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Check the bytes and return whether the file is accepted
        ReadCsvFile = ReadCsvBytes(kind, FileBytes, FileSize, maxBytes, maxRecords)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Failed:
    'Keep the error, close the file and leave an empty result
        ErrorNumber = Err.Number
        ErrorSource = Err.Source
        ErrorText = Err.Description
        On Error Resume Next
        If IsOpen Then Close #FileNumber
        ClearCsvResult
        On Error GoTo 0
    'Pass on the error of an unknown kind; name the file in an error of the read
        If Loaded Then
            Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                "Cannot read the file '" & path & "': " & ErrorText
        End If
        Err.Raise ErrorNumber, ErrorSource, ErrorText 'Keeps the source of the first error; style-ignore: RaiseSource

End Function

Public Function ReadCsvBytes( _
    ByVal kind As String, _
    ByRef fileBytes() As Byte, _
    ByVal byteCount As Long, _
    Optional ByVal maxBytes As Long = -1, _
    Optional ByVal maxRecords As Long = -1) As Boolean
'
'-------------------------------------------------------------------------------
'                         READ THE BYTES OF A CSV FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks the bytes of one CSV input file against the format and keeps its records
'   and findings.
'
' WHY THIS EXISTS
'   The format is checked on the bytes of the file, whoever read them: a file on
'   disk for the import, an array for the tests.
'
' INPUTS
'   kind
'     Kind of file, one of CSV_KINDS
'
'   fileBytes
'     Bytes of the file, from the lower bound of the array
'
'   byteCount
'     Number of bytes of the file; the array may be longer, and is not read when the
'     count is 0
'
'   maxBytes
'     Size limit in bytes; -1, the default, for the limit of the format
'
'   maxRecords
'     Limit of the records after the header; -1, the default, for the limit of the
'     format
'
' RETURNS
'   True when the file has no finding.
'
' BEHAVIOR
'   Stops at the first of these, which is then the only finding: a file above the
'   size limit; bytes that are not UTF-8, a second byte order mark or a NUL
'   character; a fault of the quoting anywhere in the file; no header line; a header
'   in one field with a comma or a tab; a duplicate, unknown or missing column; more
'   records than the limit. A header finding is kept with the other header findings.
'   Otherwise every record up to the limit is checked, and the result is readable
'   when no finding is structural; the records are kept only then.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP for an unknown kind.
'
' DEPENDENCIES
'   ClearCsvResult, LoadColumns, AddFinding, FindingMessage, EncodingFinding,
'   SplitRecords, DropRecordsAndFindings.
'
' NOTES
'   The order of the stops and of the findings is that of the reference reader.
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
    Const PROC_NAME             As String = "CORE_CsvReader.ReadCsvBytes"

    Dim LimitBytes              As Long     'Size limit of this read
    Dim FirstByte               As Long     'First byte of the text, after a byte order mark
    Dim LastByte                As Long     'Last byte of the text
    Dim HasMark                 As Boolean  'The file starts with a byte order mark
    Dim StopLine                As Long     'Line of the fault that stops the split
    Dim StopDetail              As String   'Its detail

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start from an empty result and take the columns and the limits
        ClearCsvResult
        LoadColumns kind
        LimitBytes = CSV_MAX_BYTES
        If maxBytes >= 0 Then LimitBytes = maxBytes
        mLimitRecords = CSV_MAX_RECORDS
        If maxRecords >= 0 Then mLimitRecords = maxRecords
        mRecordBlank = True

'-------------------------------------------------------------------------------
' CHECK THE FILE
'-------------------------------------------------------------------------------
    'Refuse a file above the size limit
        If byteCount > LimitBytes Then
            AddFinding "CSV-TOO-LARGE", 0, 0, vbNullString, _
                FindingMessage("CSV-TOO-LARGE", "size", CStr(byteCount), "limit", CStr(LimitBytes))
            Exit Function
        End If
    'Find the text: the bytes after a byte order mark
        If byteCount > 0 Then FirstByte = LBound(fileBytes)
        LastByte = FirstByte + byteCount - 1
        If byteCount >= 3 Then
            If fileBytes(FirstByte) = &HEF Then
                If fileBytes(FirstByte + 1) = &HBB Then
                    If fileBytes(FirstByte + 2) = &HBF Then
                        HasMark = True
                        FirstByte = FirstByte + 3
                    End If
                End If
            End If
        End If
    'Stop at bytes that are not the text of the format
        If EncodingFinding(fileBytes, FirstByte, LastByte, HasMark) Then Exit Function
    'Split the records and check them; a fault of the quoting leaves only its finding
        If Not SplitRecords(fileBytes, FirstByte, LastByte, StopLine, StopDetail) Then
            DropRecordsAndFindings
            AddFinding "CSV-SYNTAX", StopLine, 0, vbNullString, _
                FindingMessage("CSV-SYNTAX", "detail", StopDetail, vbNullString, vbNullString)
            Exit Function
        End If
    'A file without a record has no header line
        If mParsed = 0 Then
            AddFinding "CSV-EMPTY", 0, 0, vbNullString, _
                FindingMessage("CSV-EMPTY", vbNullString, vbNullString, vbNullString, vbNullString)
            Exit Function
        End If
    'A header with a finding stops the file
        If mHeaderStop Then Exit Function
    'More records than the limit leave only that finding
        If mParsed - 1 > mLimitRecords Then
            DropRecordsAndFindings
            AddFinding "CSV-TOO-MANY-RECORDS", 0, 0, vbNullString, _
                FindingMessage("CSV-TOO-MANY-RECORDS", "count", CStr(mParsed - 1), "limit", CStr(mLimitRecords))
            Exit Function
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Keep the records only when no finding is structural
        mReadable = (mStructuralCount = 0)
        mAccepted = (mFindingCount = 0)
        If Not mReadable Then
            mRecordCount = 0
            mRecordCapacity = 0
            Erase mValues
            Erase mLines
        End If
    'Return whether the file is accepted
        ReadCsvBytes = mAccepted

End Function

Public Function CheckStagedFields( _
    ByVal kind As String, _
    ByRef rowValues As Variant, _
    ByRef rowLines As Variant, _
    ByVal rowCount As Long, _
    Optional ByVal maxRecords As Long = -1) As Boolean
'
'-------------------------------------------------------------------------------
'                         CHECK STAGED ROWS AS RECORDS
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks the rows of a staging sheet as the records of a file are checked, field by
'   field, and keeps the findings.
'
' WHY THIS EXISTS
'   A staged cell may have been corrected by hand after the load: the validation of
'   the staged rows judges it by the rules of the file it came from (#527).
'
' INPUTS
'   kind
'     Kind of file, one of CSV_KINDS
'
'   rowValues
'     An array of the rows (1 To rowCount, 1 To the columns of the kind), as texts, in
'     the column order of the input sheet
'
'   rowLines
'     An array of the lines (1 To rowCount): the line of each row in its file, 0 for a
'     row added by hand
'
'   rowCount
'     Number of rows, 0 or more
'
'   maxRecords
'     Limit of the rows; -1, the default, for the limit of the format
'
' RETURNS
'   True when the rows have no finding.
'
' BEHAVIOR
'   More rows than the limit is one finding, CSV-TOO-MANY-RECORDS, and nothing else is
'   checked. Otherwise a row of empty values is CSV-BLANK-RECORD, and every value of
'   any other row goes through the checks of a field of a file (CheckField). A finding
'   names the line of its row and, as its record, the place of the row among the
'   rows. The rows are walked in order, so the findings are in the order of a read.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP for an unknown kind.
'
' DEPENDENCIES
'   ClearCsvResult, LoadColumns, AddFinding, FindingMessage, CheckField.
'
' NOTES
'   No record is kept: the rows stay on their sheet, and CsvRecordCount is 0. The
'   result reads as a file that is readable, with the findings of the checks, which
'   the accessors of the findings return.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_CsvReader.CheckStagedFields"

    Dim LimitRows               As Long     'Rows allowed
    Dim RowIndex                As Long     'Row being checked
    Dim ColumnIndex             As Long     'Column being checked
    Dim CharacterIndex          As Long     'Character being tested
    Dim Code                    As Long     'Its UTF-16 code unit
    Dim RowBlank                As Boolean  'Every value of the row is empty
    Dim HasControl              As Boolean  'The value holds a control character
    Dim Value                   As String   'Value being checked

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start from an empty result, take the columns and the limit
        ClearCsvResult
        LoadColumns kind
        mReadable = True
        LimitRows = CSV_MAX_RECORDS
        If maxRecords >= 0 Then LimitRows = maxRecords

'-------------------------------------------------------------------------------
' CHECK THE ROWS
'-------------------------------------------------------------------------------
    'More rows than the limit is one finding
        If rowCount > LimitRows Then
            AddFinding "CSV-TOO-MANY-RECORDS", rowLines(LimitRows + 1), LimitRows + 1, vbNullString, _
                FindingMessage("CSV-TOO-MANY-RECORDS", "count", CStr(rowCount), "limit", CStr(LimitRows))
        Else
    'Check each row: a blank row is one finding, any other row is checked value by value
            For RowIndex = 1 To rowCount
                RowBlank = True
                For ColumnIndex = 1 To mColumnCount
                    If Len(CStr(rowValues(RowIndex, ColumnIndex))) > 0 Then
                        RowBlank = False
                        Exit For
                    End If
                Next ColumnIndex
                If RowBlank Then
                    AddFinding "CSV-BLANK-RECORD", rowLines(RowIndex), RowIndex, vbNullString, _
                        FindingMessage("CSV-BLANK-RECORD", vbNullString, vbNullString, vbNullString, vbNullString)
                Else
                    For ColumnIndex = 1 To mColumnCount
                        Value = CStr(rowValues(RowIndex, ColumnIndex))
                        HasControl = False
                        For CharacterIndex = 1 To Len(Value)
                            Code = AscW(Mid$(Value, CharacterIndex, 1)) And &HFFFF&
                            If Code < BYTE_SPACE Or Code = BYTE_DELETE Then
                                HasControl = True
                                Exit For
                            End If
                        Next CharacterIndex
                        CheckField ColumnIndex, Value, HasControl, rowLines(RowIndex), RowIndex
                    Next ColumnIndex
                End If
            Next RowIndex
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return whether the rows have no finding
        mAccepted = (mFindingCount = 0)
        CheckStagedFields = mAccepted

End Function

Public Sub ClearCsvResult()

'
'-------------------------------------------------------------------------------
'                               CLEAR THE RESULT
'-------------------------------------------------------------------------------
' PURPOSE
'   Empties the result of the last read.
'
' WHY THIS EXISTS
'   Every read starts from an empty result, and a caller can free the memory of a
'   large file when it has taken the records.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Resets the kind, the flags, the records, the findings and the state of the read.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   DropRecordsAndFindings.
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
' RESET
'-------------------------------------------------------------------------------
    'Forget the file and its columns
        mKind = vbNullString
        mAccepted = False
        mReadable = False
        mColumnCount = 0
    'Free the records and the findings
        DropRecordsAndFindings
    'Reset the read in progress
        mParsed = 0
        mHeaderCount = 0
        mHeaderStop = False
        mFieldCount = 0
        mFieldCapacity = 0
        mRecordBlank = True
        mTextControl = False
        Erase mFieldStart
        Erase mFieldLength
        Erase mFieldEscaped

End Sub

'
'-------------------------------------------------------------------------------
'
'                                  THE RESULT
'
'-------------------------------------------------------------------------------
'

Public Function CsvKind() As String

'
'-------------------------------------------------------------------------------
'                          RETURN THE KIND OF THE FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the kind of the file of the last read.
'
' WHY THIS EXISTS
'   The result stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The kind, or an empty text when nothing was read.
'
' BEHAVIOR
'   Returns the module's value.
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
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the kind of the last read
        CsvKind = mKind

End Function

Public Function CsvAccepted() As Boolean

'
'-------------------------------------------------------------------------------
'                       TELL WHETHER THE FILE IS ACCEPTED
'-------------------------------------------------------------------------------
' PURPOSE
'   Tells whether the file of the last read has no finding.
'
' WHY THIS EXISTS
'   The result stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   True when the file has no finding; False otherwise, and when nothing was read.
'
' BEHAVIOR
'   Returns the module's value.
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
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return whether the last file is accepted
        CsvAccepted = mAccepted

End Function

Public Function CsvReadable() As Boolean

'
'-------------------------------------------------------------------------------
'                       TELL WHETHER THE FILE IS READABLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Tells whether the file of the last read has no structural finding, so that its
'   records are kept.
'
' WHY THIS EXISTS
'   A file with findings of single values can still be staged and corrected; a file
'   with a structural finding cannot.
'
' INPUTS
'   None
'
' RETURNS
'   True when the records are kept; False otherwise, and when nothing was read.
'
' BEHAVIOR
'   Returns the module's value.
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
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return whether the records of the last file are kept
        CsvReadable = mReadable

End Function

Public Function CsvColumnCount() As Long

'
'-------------------------------------------------------------------------------
'                         RETURN THE NUMBER OF COLUMNS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of columns of the kind of the last read.
'
' WHY THIS EXISTS
'   The result stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The number of columns, or 0 when nothing was read.
'
' BEHAVIOR
'   Returns the module's value.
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
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the columns of the kind
        CsvColumnCount = mColumnCount

End Function

Public Function CsvRecordCount() As Long

'
'-------------------------------------------------------------------------------
'                         RETURN THE NUMBER OF RECORDS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of records the last read kept.
'
' WHY THIS EXISTS
'   The result stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The number of records, or 0 when the file is not readable.
'
' BEHAVIOR
'   Returns the module's value.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   A blank record is a finding and is not kept, so the count can be lower than the
'   records of the file.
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
    'Return the records kept
        CsvRecordCount = mRecordCount

End Function

Public Function CsvValue(ByVal recordIndex As Long, ByVal columnIndex As Long) As String

'
'-------------------------------------------------------------------------------
'                           RETURN ONE VALUE AS TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the text of one value of a kept record, exactly as the file holds it.
'
' WHY THIS EXISTS
'   The staging writes the values as text; no value is converted on the way.
'
' INPUTS
'   recordIndex
'     Kept record, from 1 to CsvRecordCount
'
'   columnIndex
'     Column in the order of the input sheet, from 1 to CsvColumnCount
'
' RETURNS
'   The text of the value, without the quotes of a quoted field.
'
' BEHAVIOR
'   Returns the value from the module's array.
'
' ERROR POLICY
'   Raises error 9 for an index outside the result.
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
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
    'Reject an index outside the kept records and the columns
        If recordIndex < 1 Or recordIndex > mRecordCount Or columnIndex < 1 Or columnIndex > mColumnCount Then
            Err.Raise 9
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the value
        CsvValue = mValues((recordIndex - 1) * mColumnCount + columnIndex)

End Function

Public Function CsvRecordLine(ByVal recordIndex As Long) As Long

'
'-------------------------------------------------------------------------------
'                          RETURN THE LINE OF A RECORD
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the physical line of the file on which a kept record starts.
'
' WHY THIS EXISTS
'   A finding of a later step names the line of the file, which is not the number of
'   the record when a quoted value holds a line break or a record is not kept.
'
' INPUTS
'   recordIndex
'     Kept record, from 1 to CsvRecordCount
'
' RETURNS
'   The line, counted from 1 for the header.
'
' BEHAVIOR
'   Returns the line from the module's array.
'
' ERROR POLICY
'   Raises error 9 for an index outside the result.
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
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
    'Reject an index outside the kept records
        If recordIndex < 1 Or recordIndex > mRecordCount Then Err.Raise 9

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the line
        CsvRecordLine = mLines(recordIndex)

End Function

Public Function CsvFindingCount() As Long

'
'-------------------------------------------------------------------------------
'                         RETURN THE NUMBER OF FINDINGS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of findings of the last read.
'
' WHY THIS EXISTS
'   The result stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The number of findings; 0 for an accepted file and when nothing was read.
'
' BEHAVIOR
'   Returns the module's value.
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
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the findings kept
        CsvFindingCount = mFindingCount

End Function

Public Function CsvFindingCode(ByVal findingIndex As Long) As String

'
'-------------------------------------------------------------------------------
'                         RETURN THE CODE OF A FINDING
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the code of one finding of the last read.
'
' WHY THIS EXISTS
'   The result stays private to the module; callers read it here.
'
' INPUTS
'   findingIndex
'     Finding, from 1 to CsvFindingCount, in the order of the format
'
' RETURNS
'   The code, such as CSV-NUMBER.
'
' BEHAVIOR
'   Returns the code from the module's array.
'
' ERROR POLICY
'   Raises error 9 for an index outside the findings.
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
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
    'Reject an index outside the findings
        If findingIndex < 1 Or findingIndex > mFindingCount Then Err.Raise 9

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the code
        CsvFindingCode = mFindingCode(findingIndex)

End Function

Public Function CsvFindingLine(ByVal findingIndex As Long) As Long

'
'-------------------------------------------------------------------------------
'                         RETURN THE LINE OF A FINDING
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the physical line of the file that one finding is about.
'
' WHY THIS EXISTS
'   The result stays private to the module; callers read it here.
'
' INPUTS
'   findingIndex
'     Finding, from 1 to CsvFindingCount
'
' RETURNS
'   The line, or 0 for a finding about the whole file.
'
' BEHAVIOR
'   Returns the line from the module's array.
'
' ERROR POLICY
'   Raises error 9 for an index outside the findings.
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
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
    'Reject an index outside the findings
        If findingIndex < 1 Or findingIndex > mFindingCount Then Err.Raise 9

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the line
        CsvFindingLine = mFindingLine(findingIndex)

End Function

Public Function CsvFindingRecord(ByVal findingIndex As Long) As Long

'
'-------------------------------------------------------------------------------
'                        RETURN THE RECORD OF A FINDING
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the record of the file that one finding is about.
'
' WHY THIS EXISTS
'   The result stays private to the module; callers read it here.
'
' INPUTS
'   findingIndex
'     Finding, from 1 to CsvFindingCount
'
' RETURNS
'   The record, counted from 1 after the header, or 0 for a finding about the header
'   or the whole file.
'
' BEHAVIOR
'   Returns the record from the module's array.
'
' ERROR POLICY
'   Raises error 9 for an index outside the findings.
'
' DEPENDENCIES
'   None
'
' NOTES
'   The record counts every record of the file, also those not kept.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
    'Reject an index outside the findings
        If findingIndex < 1 Or findingIndex > mFindingCount Then Err.Raise 9

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the record
        CsvFindingRecord = mFindingRecord(findingIndex)

End Function

Public Function CsvFindingColumn(ByVal findingIndex As Long) As String

'
'-------------------------------------------------------------------------------
'                        RETURN THE COLUMN OF A FINDING
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the column that one finding is about.
'
' WHY THIS EXISTS
'   The result stays private to the module; callers read it here.
'
' INPUTS
'   findingIndex
'     Finding, from 1 to CsvFindingCount
'
' RETURNS
'   The name of the column, or an empty text when the finding is not about one field
'   of a column of the kind.
'
' BEHAVIOR
'   Returns the column from the module's array.
'
' ERROR POLICY
'   Raises error 9 for an index outside the findings.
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
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
    'Reject an index outside the findings
        If findingIndex < 1 Or findingIndex > mFindingCount Then Err.Raise 9

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the column
        CsvFindingColumn = mFindingColumn(findingIndex)

End Function

Public Function CsvFindingMessage(ByVal findingIndex As Long) As String

'
'-------------------------------------------------------------------------------
'                        RETURN THE MESSAGE OF A FINDING
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the message of one finding of the last read.
'
' WHY THIS EXISTS
'   The result stays private to the module; callers read it here.
'
' INPUTS
'   findingIndex
'     Finding, from 1 to CsvFindingCount
'
' RETURNS
'   The message of the format, with its values filled in.
'
' BEHAVIOR
'   Returns the message from the module's array.
'
' ERROR POLICY
'   Raises error 9 for an index outside the findings.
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
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
    'Reject an index outside the findings
        If findingIndex < 1 Or findingIndex > mFindingCount Then Err.Raise 9

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the message
        CsvFindingMessage = mFindingMessage(findingIndex)

End Function

Public Function CsvFindingText(ByVal findingIndex As Long) As String

'
'-------------------------------------------------------------------------------
'                         RETURN A FINDING AS ONE TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns one finding as CODE|line|record|column.
'
' WHY THIS EXISTS
'   The silent entry point and the tests name a finding in one text, the form the
'   reference reader gives.
'
' INPUTS
'   findingIndex
'     Finding, from 1 to CsvFindingCount
'
' RETURNS
'   The code, the line, the record and the column, separated by |.
'
' BEHAVIOR
'   Joins the four fields of the finding.
'
' ERROR POLICY
'   Raises error 9 for an index outside the findings.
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
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
    'Reject an index outside the findings
        If findingIndex < 1 Or findingIndex > mFindingCount Then Err.Raise 9

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Join the code, the line, the record and the column
        CsvFindingText = mFindingCode(findingIndex) & "|" & CStr(mFindingLine(findingIndex)) & "|" & _
            CStr(mFindingRecord(findingIndex)) & "|" & mFindingColumn(findingIndex)

End Function

'
'-------------------------------------------------------------------------------
'
'                             COLUMNS AND FINDINGS
'
'-------------------------------------------------------------------------------
'

Private Sub LoadColumns(ByVal kind As String)

'
'-------------------------------------------------------------------------------
'                         LOAD THE COLUMNS OF THE KIND
'-------------------------------------------------------------------------------
' PURPOSE
'   Takes the columns of a kind from the format: name, type, whether a value is
'   required and the values of a code.
'
' WHY THIS EXISTS
'   The checks of a read look the columns up for every field, so they are held in
'   arrays for the read.
'
' INPUTS
'   kind
'     Kind of file, one of CSV_KINDS
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Splits the lists of CORE_CsvSchema into the module's arrays, indexed from 1, and
'   takes the bytes of the delimiter and of the quote.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP for a kind the format does not have.
'
' DEPENDENCIES
'   CsvColumnNames, CsvColumnTypes, CsvColumnRequired, CsvAllowedValues.
'
' NOTES
'   The values of a code are held between separators, |A|B|, so that one search finds
'   a whole value; no value of the format holds the separator.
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
    Const PROC_NAME             As String = "CORE_CsvReader.LoadColumns"

    Dim NameList                As String   'Names of the columns as one list
    Dim Parts                   As Variant  'The names
    Dim TypeLetters             As String   'One type letter per column
    Dim RequiredLetters         As String   'One Y or N per column
    Dim ColumnIndex             As Long     'Column being loaded
    Dim AllowedList             As String   'Values of a code column as one list

'-------------------------------------------------------------------------------
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
    'Reject a kind the format does not have
        NameList = CsvColumnNames(kind)
        If NameList = vbNullString Then
            Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                "Unknown kind of CSV file '" & kind & "': the kinds are " & Replace(CSV_KINDS, CSV_LIST_SEPARATOR, ", ")
        End If

'-------------------------------------------------------------------------------
' LOAD THE COLUMNS
'-------------------------------------------------------------------------------
    'Size the arrays to the columns of the kind
        Parts = Split(NameList, CSV_LIST_SEPARATOR)
        TypeLetters = CsvColumnTypes(kind)
        RequiredLetters = CsvColumnRequired(kind)
        mKind = kind
        mColumnCount = UBound(Parts) - LBound(Parts) + 1
        ReDim mNames(1 To mColumnCount)
        ReDim mTypes(1 To mColumnCount)
        ReDim mRequired(1 To mColumnCount)
        ReDim mAllowed(1 To mColumnCount)
        ReDim mAllowedText(1 To mColumnCount)
        ReDim mPosition(1 To mColumnCount)
    'Take the name, the type, the requirement and the values of each column
        For ColumnIndex = 1 To mColumnCount
            mNames(ColumnIndex) = CStr(Parts(LBound(Parts) + ColumnIndex - 1))
            mTypes(ColumnIndex) = Mid$(TypeLetters, ColumnIndex, 1)
            mRequired(ColumnIndex) = (Mid$(RequiredLetters, ColumnIndex, 1) = "Y")
            AllowedList = CsvAllowedValues(kind, mNames(ColumnIndex))
            mAllowed(ColumnIndex) = CSV_LIST_SEPARATOR & AllowedList & CSV_LIST_SEPARATOR
            mAllowedText(ColumnIndex) = Replace(AllowedList, CSV_LIST_SEPARATOR, ", ")
        Next ColumnIndex
    'Take the bytes of the delimiter and of the quote
        mDelimiter = AscW(CSV_DELIMITER)
        mQuote = AscW(CSV_QUOTE)

End Sub

Private Sub AddFinding( _
    ByVal code As String, _
    ByVal lineNumber As Long, _
    ByVal recordNumber As Long, _
    ByVal columnName As String, _
    ByVal message As String)
'
'-------------------------------------------------------------------------------
'                                 ADD A FINDING
'-------------------------------------------------------------------------------
' PURPOSE
'   Keeps one finding of the read.
'
' WHY THIS EXISTS
'   Every check adds its findings the same way, and the count of the structural ones
'   decides whether the records are kept.
'
' INPUTS
'   code
'     Code of the finding
'
'   lineNumber
'     Physical line, 0 for the whole file
'
'   recordNumber
'     Record, 0 for the header or the whole file
'
'   columnName
'     Column, empty when the finding is not about one field of a column of the kind
'
'   message
'     Message with its values filled in
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Appends the finding to the module's arrays, which double when they are full.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   CsvErrorIsStructural.
'
' NOTES
'   The callers add the findings in the order of the format, so they are not sorted
'   afterwards.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' MAKE ROOM
'-------------------------------------------------------------------------------
    'Size the arrays for the first block, then double them
        If mFindingCount = mFindingCapacity Then
            If mFindingCapacity = 0 Then
                mFindingCapacity = FIRST_BLOCK
                ReDim mFindingCode(1 To mFindingCapacity)
                ReDim mFindingLine(1 To mFindingCapacity)
                ReDim mFindingRecord(1 To mFindingCapacity)
                ReDim mFindingColumn(1 To mFindingCapacity)
                ReDim mFindingMessage(1 To mFindingCapacity)
            Else
                mFindingCapacity = 2 * mFindingCapacity
                ReDim Preserve mFindingCode(1 To mFindingCapacity)
                ReDim Preserve mFindingLine(1 To mFindingCapacity)
                ReDim Preserve mFindingRecord(1 To mFindingCapacity)
                ReDim Preserve mFindingColumn(1 To mFindingCapacity)
                ReDim Preserve mFindingMessage(1 To mFindingCapacity)
            End If
        End If

'-------------------------------------------------------------------------------
' KEEP THE FINDING
'-------------------------------------------------------------------------------
    'Append the finding and count a structural one
        mFindingCount = mFindingCount + 1
        mFindingCode(mFindingCount) = code
        mFindingLine(mFindingCount) = lineNumber
        mFindingRecord(mFindingCount) = recordNumber
        mFindingColumn(mFindingCount) = columnName
        mFindingMessage(mFindingCount) = message
        If CsvErrorIsStructural(code) Then mStructuralCount = mStructuralCount + 1

End Sub

Private Sub DropRecordsAndFindings()

'
'-------------------------------------------------------------------------------
'                       DROP THE RECORDS AND THE FINDINGS
'-------------------------------------------------------------------------------
' PURPOSE
'   Empties the records and the findings kept so far.
'
' WHY THIS EXISTS
'   A fault of the quoting and a file with too many records are found after records
'   were checked; the format then gives that finding alone.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Resets the counts and frees the arrays.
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
' RESET
'-------------------------------------------------------------------------------
    'Free the records
        mRecordCount = 0
        mRecordCapacity = 0
        Erase mValues
        Erase mLines
    'Free the findings
        mFindingCount = 0
        mFindingCapacity = 0
        mStructuralCount = 0
        Erase mFindingCode
        Erase mFindingLine
        Erase mFindingRecord
        Erase mFindingColumn
        Erase mFindingMessage

End Sub

Private Function FindingMessage( _
    ByVal code As String, _
    ByVal firstName As String, _
    ByVal firstValue As String, _
    ByVal secondName As String, _
    ByVal secondValue As String) As String
'
'-------------------------------------------------------------------------------
'                         FILL THE MESSAGE OF A FINDING
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the message of a finding with its values in place of the names in braces.
'
' WHY THIS EXISTS
'   The messages are written once, in the format; the reader fills in the values of
'   the finding.
'
' INPUTS
'   code
'     Code of the finding
'
'   firstName, firstValue
'     Name in braces and the text to put in its place; an empty name for none
'
'   secondName, secondValue
'     A second name and its text; an empty name for none
'
' RETURNS
'   The message.
'
' BEHAVIOR
'   Reads the message once from left to right and replaces each name in braces. A
'   value is never read again, so a value that holds braces stays as it is.
'
' ERROR POLICY
'   None: a name that is not given stays in the message with its braces.
'
' DEPENDENCIES
'   CsvErrorMessage.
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
    Const PROC_NAME             As String = "CORE_CsvReader.FindingMessage"

    Dim Template                As String   'Message of the format
    Dim Filled                  As String   'Message with the values
    Dim ReadFrom                As Long     'First character not yet copied
    Dim OpenAt                  As Long     'Position of the opening brace
    Dim CloseAt                 As Long     'Position of the closing brace
    Dim FieldName               As String   'Name between the braces

'-------------------------------------------------------------------------------
' FILL THE MESSAGE
'-------------------------------------------------------------------------------
    'Copy the message and replace each name in braces by its value
        Template = CsvErrorMessage(code)
        ReadFrom = 1
        Do
            OpenAt = InStr(ReadFrom, Template, "{", BINARY_COMPARE)
            If OpenAt = 0 Then Exit Do
            CloseAt = InStr(OpenAt, Template, "}", BINARY_COMPARE)
            If CloseAt = 0 Then Exit Do
            FieldName = Mid$(Template, OpenAt + 1, CloseAt - OpenAt - 1)
            Filled = Filled & Mid$(Template, ReadFrom, OpenAt - ReadFrom)
            If FieldName = firstName Then
                Filled = Filled & firstValue
            ElseIf FieldName = secondName Then
                Filled = Filled & secondValue
            Else
                Filled = Filled & Mid$(Template, OpenAt, CloseAt - OpenAt + 1)
            End If
            ReadFrom = CloseAt + 1
        Loop

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the message with the rest of its text
        FindingMessage = Filled & Mid$(Template, ReadFrom)

End Function

'
'-------------------------------------------------------------------------------
'
'                             ENCODING AND RECORDS
'
'-------------------------------------------------------------------------------
'

Private Function EncodingFinding( _
    ByRef fileBytes() As Byte, _
    ByVal firstByte As Long, _
    ByVal lastByte As Long, _
    ByVal hasMark As Boolean) As Boolean
'
'-------------------------------------------------------------------------------
'                              CHECK THE ENCODING
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks that the bytes are UTF-8 text of the format and keeps the finding
'   CSV-ENCODING when they are not.
'
' WHY THIS EXISTS
'   The split reads bytes, so every byte must be part of a character before a
'   delimiter or a line end is looked for.
'
' INPUTS
'   fileBytes
'     Bytes of the file
'
'   firstByte, lastByte
'     Bounds of the text, after a byte order mark
'
'   hasMark
'     The file starts with a byte order mark
'
' RETURNS
'   True when the finding was kept; False when the bytes are text of the format.
'
' BEHAVIOR
'   Reads every character strictly: no byte outside a character, no character
'   written longer than it needs, no surrogate, nothing above U+10FFFF and no
'   character cut short. Then, in this order: bytes that are not UTF-8 are a
'   finding at the line of the first one; a second byte order mark is a finding at
'   line 1; a NUL character is a finding at its line.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   AddFinding, FindingMessage.
'
' NOTES
'   The lines are counted from the text, so a byte order mark does not count.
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
    Const PROC_NAME             As String = "CORE_CsvReader.EncodingFinding"

    Dim Position                As Long     'Byte being read
    Dim Current                 As Long     'Its value
    Dim Following               As Long     'Value of a later byte of the character
    Dim Trailing                As Long     'Bytes that follow the first one of the character
    Dim LowBound                As Long     'Lowest second byte the first one admits
    Dim HighBound               As Long     'Highest second byte the first one admits
    Dim TrailIndex              As Long     'Later byte being checked
    Dim LineNumber              As Long     'Physical line of the byte
    Dim NulLine                 As Long     'Line of the first NUL character, 0 for none
    Dim IsValid                 As Boolean  'Every byte so far is part of a character
    Dim Detail                  As String   'Detail of the finding
    Dim FindingLine             As Long     'Its line

'-------------------------------------------------------------------------------
' READ THE CHARACTERS
'-------------------------------------------------------------------------------
    'Read one character at a time and stop at the first byte that is not part of one
        LineNumber = 1
        IsValid = True
        Position = firstByte
        Do While Position <= lastByte
            Current = fileBytes(Position)
            If Current < &H80 Then
                'One byte: count the lines and remember the first NUL
                If Current = BYTE_LF Then
                    LineNumber = LineNumber + 1
                ElseIf Current = 0 Then
                    If NulLine = 0 Then NulLine = LineNumber
                End If
                Position = Position + 1
            Else
                'Several bytes: take their number and the bounds of the second one
                LowBound = &H80
                HighBound = &HBF
                If Current < &HC2 Then
                    IsValid = False
                ElseIf Current < &HE0 Then
                    Trailing = 1
                ElseIf Current < &HF0 Then
                    Trailing = 2
                    If Current = &HE0 Then LowBound = &HA0
                    If Current = &HED Then HighBound = &H9F
                ElseIf Current < &HF5 Then
                    Trailing = 3
                    If Current = &HF0 Then LowBound = &H90
                    If Current = &HF4 Then HighBound = &H8F
                Else
                    IsValid = False
                End If
                If IsValid Then
                    If Position + Trailing > lastByte Then IsValid = False
                End If
                If IsValid Then
                    Following = fileBytes(Position + 1)
                    If Following < LowBound Or Following > HighBound Then IsValid = False
                End If
                If IsValid Then
                    For TrailIndex = 2 To Trailing
                        Following = fileBytes(Position + TrailIndex)
                        If Following < &H80 Or Following > &HBF Then IsValid = False
                    Next TrailIndex
                End If
                If Not IsValid Then Exit Do
                Position = Position + Trailing + 1
            End If
        Loop

'-------------------------------------------------------------------------------
' KEEP THE FINDING
'-------------------------------------------------------------------------------
    'Take the first fault in the order of the format
        If Not IsValid Then
            Detail = DETAIL_NOT_UTF8
            FindingLine = LineNumber
        ElseIf hasMark And StartsWithMark(fileBytes, firstByte, lastByte) Then
            Detail = DETAIL_SECOND_MARK
            FindingLine = 1
        ElseIf NulLine > 0 Then
            Detail = DETAIL_NUL
            FindingLine = NulLine
        End If
    'Keep it
        If Detail <> vbNullString Then
            AddFinding "CSV-ENCODING", FindingLine, 0, vbNullString, _
                FindingMessage("CSV-ENCODING", "detail", Detail, vbNullString, vbNullString)
            EncodingFinding = True
        End If

End Function

Private Function StartsWithMark(ByRef fileBytes() As Byte, ByVal firstByte As Long, ByVal lastByte As Long) As Boolean

'
'-------------------------------------------------------------------------------
'                            FIND A BYTE ORDER MARK
'-------------------------------------------------------------------------------
' PURPOSE
'   Tells whether the bytes from a position start with the byte order mark of UTF-8.
'
' WHY THIS EXISTS
'   One mark at the start of the file is part of the format; a second one is a
'   finding.
'
' INPUTS
'   fileBytes
'     Bytes of the file
'
'   firstByte, lastByte
'     Bounds of the bytes to look at
'
' RETURNS
'   True when the first three bytes are EF BB BF.
'
' BEHAVIOR
'   Compares the three bytes when there are that many.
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
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Compare the three bytes of the mark
        If lastByte - firstByte >= 2 Then
            If fileBytes(firstByte) = &HEF Then
                If fileBytes(firstByte + 1) = &HBB Then
                    StartsWithMark = (fileBytes(firstByte + 2) = &HBF)
                End If
            End If
        End If

End Function

Private Function SplitRecords( _
    ByRef fileBytes() As Byte, _
    ByVal firstByte As Long, _
    ByVal lastByte As Long, _
    ByRef stopLine As Long, _
    ByRef stopDetail As String) As Boolean
'
'-------------------------------------------------------------------------------
'                               SPLIT THE RECORDS
'-------------------------------------------------------------------------------
' PURPOSE
'   Splits the text into records and fields with the quoting rules of the format and
'   hands each record to the checks as soon as it ends.
'
' WHY THIS EXISTS
'   A record can span several lines, and a delimiter or a line end inside quotes is
'   part of a value: only a reader of the whole text finds where a record ends.
'
' INPUTS
'   fileBytes
'     Bytes of the file
'
'   firstByte, lastByte
'     Bounds of the text, after a byte order mark
'
'   stopLine
'     Receives the line of the fault that stops the split
'
'   stopDetail
'     Receives its detail
'
' RETURNS
'   True when the whole text was split; False at a fault of the quoting.
'
' BEHAVIOR
'   Reads one byte at a time. A quoted field may hold the delimiter, a doubled quote
'   and line ends. These stop the split: a carriage return without a line feed,
'   also inside quotes; text after the closing quote of a field; a quote inside a
'   field that does not start with one; a quoted field that is not closed, at the
'   line it starts on. A record ends at a line end outside quotes; the last line end
'   of the file is optional.
'
' ERROR POLICY
'   None: a fault is returned, not raised.
'
' DEPENDENCIES
'   EndField, EndRecord.
'
' NOTES
'   The loop holds no call for a byte of a value: a field and a record are handed on
'   when they end.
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
    Const PROC_NAME             As String = "CORE_CsvReader.SplitRecords"

    Dim Position                As Long     'Byte being read
    Dim Current                 As Long     'Its value
    Dim Following               As Long     'Value of the next byte, -1 after the last one
    Dim LineNumber              As Long     'Physical line of the byte
    Dim RecordLine              As Long     'Line on which the record being read starts
    Dim QuoteLine               As Long     'Line on which the open quoted field starts
    Dim Quoted                  As Boolean  'Inside a quoted field
    Dim WasQuoted               As Boolean  'The field being read was quoted and is closed
    Dim Escaped                 As Boolean  'The quoted field holds a doubled quote
    Dim ContentStart            As Long     'First byte of the content of the field
    Dim ContentLength           As Long     'Bytes of that content

'-------------------------------------------------------------------------------
' READ THE BYTES
'-------------------------------------------------------------------------------
    'Read every byte; inside quotes only a quote or a carriage return needs a look ahead
        LineNumber = 1
        RecordLine = 1
        Position = firstByte
        Do While Position <= lastByte
            Current = fileBytes(Position)
            If Quoted Then
                If Current = mQuote Then
                    Following = -1
                    If Position < lastByte Then Following = fileBytes(Position + 1)
                    If Following = mQuote Then
                        'A doubled quote is one quote of the value
                        Escaped = True
                        Position = Position + 2
                    Else
                        'The quote closes the field
                        ContentLength = Position - ContentStart
                        Quoted = False
                        WasQuoted = True
                        Position = Position + 1
                    End If
                ElseIf Current = BYTE_CR Then
                    Following = -1
                    If Position < lastByte Then Following = fileBytes(Position + 1)
                    If Following <> BYTE_LF Then
                        stopLine = LineNumber
                        stopDetail = DETAIL_BARE_CR
                        Exit Function
                    End If
                    Position = Position + 1
                Else
                    If Current = BYTE_LF Then LineNumber = LineNumber + 1
                    Position = Position + 1
                End If
            ElseIf Current = mDelimiter Then
                'The delimiter ends the field
                EndField ContentStart, ContentLength, Escaped
                ContentLength = 0
                WasQuoted = False
                Escaped = False
                Position = Position + 1
            ElseIf Current = BYTE_LF Then
                'The line end ends the field and the record
                EndField ContentStart, ContentLength, Escaped
                EndRecord fileBytes, RecordLine
                ContentLength = 0
                WasQuoted = False
                Escaped = False
                LineNumber = LineNumber + 1
                RecordLine = LineNumber
                Position = Position + 1
            ElseIf Current = BYTE_CR Then
                'A carriage return must come before a line feed, which then ends the record
                Following = -1
                If Position < lastByte Then Following = fileBytes(Position + 1)
                If Following <> BYTE_LF Then
                    stopLine = LineNumber
                    stopDetail = DETAIL_BARE_CR
                    Exit Function
                End If
                Position = Position + 1
            ElseIf WasQuoted Then
                stopLine = LineNumber
                stopDetail = DETAIL_AFTER_QUOTE
                Exit Function
            ElseIf Current = mQuote Then
                'A quote opens a field only as its first character
                If ContentLength > 0 Then
                    stopLine = LineNumber
                    stopDetail = DETAIL_QUOTE_INSIDE
                    Exit Function
                End If
                Quoted = True
                QuoteLine = LineNumber
                ContentStart = Position + 1
                Position = Position + 1
            Else
                'Any other byte is part of the value
                If ContentLength = 0 Then ContentStart = Position
                ContentLength = ContentLength + 1
                Position = Position + 1
            End If
        Loop

'-------------------------------------------------------------------------------
' END THE TEXT
'-------------------------------------------------------------------------------
    'A quoted field must be closed
        If Quoted Then
            stopLine = QuoteLine
            stopDetail = DETAIL_NOT_CLOSED
            Exit Function
        End If
    'A last record without a line end is a record
        If ContentLength > 0 Or mFieldCount > 0 Or WasQuoted Then
            EndField ContentStart, ContentLength, Escaped
            EndRecord fileBytes, RecordLine
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Report the whole text as split
        SplitRecords = True

End Function

Private Sub EndField(ByVal contentStart As Long, ByVal contentLength As Long, ByVal escaped As Boolean)

'
'-------------------------------------------------------------------------------
'                                  END A FIELD
'-------------------------------------------------------------------------------
' PURPOSE
'   Counts a field of the record being read and keeps where its content is.
'
' WHY THIS EXISTS
'   A record is checked when it ends; until then only the place of each field is
'   kept, not its text.
'
' INPUTS
'   contentStart
'     First byte of the content, without an opening quote
'
'   contentLength
'     Bytes of the content
'
'   escaped
'     The content holds a doubled quote
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Counts the field and notes a content that is not empty. Keeps every field of the
'   header; of a record, the fields up to the number the header has, and none when
'   the header has a finding or the record is beyond the limit.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   A record with more fields than the header is a finding by its count alone, so
'   the fields beyond are not kept: a line of delimiters cannot fill the memory.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' COUNT THE FIELD
'-------------------------------------------------------------------------------
    'Count the field and note a content
        mFieldCount = mFieldCount + 1
        If contentLength > 0 Then mRecordBlank = False

'-------------------------------------------------------------------------------
' KEEP ITS PLACE
'-------------------------------------------------------------------------------
    'Make room for a field of the header; skip a field of a record that is not checked
        If mParsed = 0 Then
            If mFieldCount > mFieldCapacity Then
                If mFieldCapacity = 0 Then
                    mFieldCapacity = FIRST_BLOCK
                    ReDim mFieldStart(1 To mFieldCapacity)
                    ReDim mFieldLength(1 To mFieldCapacity)
                    ReDim mFieldEscaped(1 To mFieldCapacity)
                Else
                    mFieldCapacity = 2 * mFieldCapacity
                    ReDim Preserve mFieldStart(1 To mFieldCapacity)
                    ReDim Preserve mFieldLength(1 To mFieldCapacity)
                    ReDim Preserve mFieldEscaped(1 To mFieldCapacity)
                End If
            End If
        ElseIf mHeaderStop Or mFieldCount > mHeaderCount Or mParsed > mLimitRecords Then
            Exit Sub
        End If
    'Keep the place of the content
        mFieldStart(mFieldCount) = contentStart
        mFieldLength(mFieldCount) = contentLength
        mFieldEscaped(mFieldCount) = escaped

End Sub

Private Sub EndRecord(ByRef fileBytes() As Byte, ByVal recordLine As Long)

'
'-------------------------------------------------------------------------------
'                                 END A RECORD
'-------------------------------------------------------------------------------
' PURPOSE
'   Hands the record that just ended to its check and starts the next one.
'
' WHY THIS EXISTS
'   The first record is the header; the others are checked up to the limit and only
'   counted beyond it.
'
' INPUTS
'   fileBytes
'     Bytes of the file
'
'   recordLine
'     Physical line on which the record starts
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Counts the record. Reads the first one as the header; checks a later one when
'   the header has no finding and the record is within the limit. Then resets the
'   fields for the next record.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   ReadHeader, ReadRecord.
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
' CHECK THE RECORD
'-------------------------------------------------------------------------------
    'Read the header, or check a record within the limit
        mParsed = mParsed + 1
        If mParsed = 1 Then
            ReadHeader fileBytes, recordLine
        ElseIf Not mHeaderStop Then
            If mParsed - 1 <= mLimitRecords Then ReadRecord fileBytes, mParsed - 1, recordLine
        End If

'-------------------------------------------------------------------------------
' START THE NEXT RECORD
'-------------------------------------------------------------------------------
    'Reset the fields
        mFieldCount = 0
        mRecordBlank = True

End Sub

Private Sub ReadHeader(ByRef fileBytes() As Byte, ByVal headerLine As Long)

'
'-------------------------------------------------------------------------------
'                                READ THE HEADER
'-------------------------------------------------------------------------------
' PURPOSE
'   Matches the fields of the header with the columns of the kind, by name and case,
'   and keeps the findings of the header.
'
' WHY THIS EXISTS
'   The columns of a file may come in any order, so every value is found through the
'   header; a header that does not name every column exactly once stops the file.
'
' INPUTS
'   fileBytes
'     Bytes of the file
'
'   headerLine
'     Physical line of the header
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   A header of one empty field is CSV-EMPTY; a header of one field with a comma or
'   a tab is CSV-DELIMITER. Otherwise keeps, in the order of the format: a name
'   outside the kind that comes again, CSV-HEADER-DUPLICATE without a column; a name
'   outside the kind, CSV-HEADER-UNKNOWN; then, for each column of the kind in the
'   order of the sheet, CSV-HEADER-DUPLICATE for each further time it comes, or
'   CSV-HEADER-MISSING. With no finding, keeps the field of each column.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   DecodeField, ColumnOf, UnitsKey, KeyExists, AddKey, AddFinding, FindingMessage.
'
' NOTES
'   The names seen are kept under their code units, since the keys of a Collection
'   do not tell upper case from lower case.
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
    Const PROC_NAME             As String = "CORE_CsvReader.ReadHeader"
    Const NAME_KNOWN            As Long = 0     'A column of the kind
    Const NAME_UNKNOWN          As Long = 1     'A name outside the kind, the first time
    Const NAME_REPEATED         As Long = 2     'A name outside the kind, a further time

    Dim HeaderNames()           As String       'Names of the header
    Dim NameState()             As Long         'What each name is
    Dim Counts()                As Long         'Times each column of the kind comes
    Dim Seen                    As Collection   'Names outside the kind met so far
    Dim NameKey                 As String       'Key of a name in Seen
    Dim FieldIndex              As Long         'Field of the header
    Dim ColumnIndex             As Long         'Column of the kind
    Dim Repeat                  As Long         'Further time a column comes

'-------------------------------------------------------------------------------
' READ THE NAMES
'-------------------------------------------------------------------------------
    'Turn the fields of the header into text
        mHeaderCount = mFieldCount
        ReDim HeaderNames(1 To mHeaderCount)
        For FieldIndex = 1 To mHeaderCount
            HeaderNames(FieldIndex) = DecodeField(fileBytes, mFieldStart(FieldIndex), _
                mFieldLength(FieldIndex), mFieldEscaped(FieldIndex))
        Next FieldIndex

'-------------------------------------------------------------------------------
' STOP AT A HEADER THAT IS NOT ONE
'-------------------------------------------------------------------------------
    'One empty field is no header; one field with a comma or a tab has the wrong delimiter
        If mHeaderCount = 1 Then
            If HeaderNames(1) = vbNullString Then
                AddFinding "CSV-EMPTY", 1, 0, vbNullString, _
                    FindingMessage("CSV-EMPTY", vbNullString, vbNullString, vbNullString, vbNullString)
                mHeaderStop = True
            ElseIf InStr(1, HeaderNames(1), ",", BINARY_COMPARE) > 0 _
                Or InStr(1, HeaderNames(1), vbTab, BINARY_COMPARE) > 0 Then
                AddFinding "CSV-DELIMITER", headerLine, 0, vbNullString, _
                    FindingMessage("CSV-DELIMITER", vbNullString, vbNullString, vbNullString, vbNullString)
                mHeaderStop = True
            End If
            If mHeaderStop Then Exit Sub
        End If

'-------------------------------------------------------------------------------
' MATCH THE NAMES
'-------------------------------------------------------------------------------
    'Count each column of the kind and tell the other names apart
        ReDim NameState(1 To mHeaderCount)
        ReDim Counts(1 To mColumnCount)
        Set Seen = New Collection
        For FieldIndex = 1 To mHeaderCount
            ColumnIndex = ColumnOf(HeaderNames(FieldIndex))
            If ColumnIndex > 0 Then
                Counts(ColumnIndex) = Counts(ColumnIndex) + 1
                If Counts(ColumnIndex) = 1 Then mPosition(ColumnIndex) = FieldIndex
            Else
                NameKey = UnitsKey(HeaderNames(FieldIndex))
                If KeyExists(Seen, NameKey) Then
                    NameState(FieldIndex) = NAME_REPEATED
                Else
                    AddKey Seen, NameKey, True
                    NameState(FieldIndex) = NAME_UNKNOWN
                End If
            End If
        Next FieldIndex

'-------------------------------------------------------------------------------
' KEEP THE FINDINGS
'-------------------------------------------------------------------------------
    'A name outside the kind that comes again, in the order of the header
        For FieldIndex = 1 To mHeaderCount
            If NameState(FieldIndex) = NAME_REPEATED Then
                AddFinding "CSV-HEADER-DUPLICATE", headerLine, 0, vbNullString, _
                    FindingMessage("CSV-HEADER-DUPLICATE", "column", HeaderNames(FieldIndex), vbNullString, vbNullString)
            End If
        Next FieldIndex
    'A name outside the kind, in the order of the header
        For FieldIndex = 1 To mHeaderCount
            If NameState(FieldIndex) = NAME_UNKNOWN Then
                AddFinding "CSV-HEADER-UNKNOWN", headerLine, 0, vbNullString, _
                    FindingMessage("CSV-HEADER-UNKNOWN", "column", HeaderNames(FieldIndex), "kind", mKind)
            End If
        Next FieldIndex
    'A column of the kind that comes more than once or not at all, in the order of the sheet
        For ColumnIndex = 1 To mColumnCount
            For Repeat = 2 To Counts(ColumnIndex)
                AddFinding "CSV-HEADER-DUPLICATE", headerLine, 0, mNames(ColumnIndex), _
                    FindingMessage("CSV-HEADER-DUPLICATE", "column", mNames(ColumnIndex), vbNullString, vbNullString)
            Next Repeat
            If Counts(ColumnIndex) = 0 Then
                AddFinding "CSV-HEADER-MISSING", headerLine, 0, mNames(ColumnIndex), _
                    FindingMessage("CSV-HEADER-MISSING", "column", mNames(ColumnIndex), vbNullString, vbNullString)
            End If
        Next ColumnIndex
    'Any finding of the header stops the file
        mHeaderStop = (mFindingCount > 0)
    'Release the object reference
        Set Seen = Nothing

End Sub

Private Function ColumnOf(ByRef headerName As String) As Long

'
'-------------------------------------------------------------------------------
'                           FIND THE COLUMN OF A NAME
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the column of the kind that a name of the header names.
'
' WHY THIS EXISTS
'   The header is matched by name and case.
'
' INPUTS
'   headerName
'     Name read from the header
'
' RETURNS
'   The column, from 1, or 0 when the name is not a column of the kind.
'
' BEHAVIOR
'   Compares the name with each column, character by character.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   A kind has about ten columns, so the names are compared in turn.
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
    Const PROC_NAME             As String = "CORE_CsvReader.ColumnOf"

    Dim ColumnIndex             As Long     'Column being compared

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the first column with exactly this name
        For ColumnIndex = 1 To mColumnCount
            If StrComp(mNames(ColumnIndex), headerName, BINARY_COMPARE) = 0 Then
                ColumnOf = ColumnIndex
                Exit Function
            End If
        Next ColumnIndex

End Function

Private Function UnitsKey(ByRef value As String) As String

'
'-------------------------------------------------------------------------------
'                        MAKE A KEY THAT KEEPS THE CASE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns a text as its UTF-16 code units in hexadecimal digits.
'
' WHY THIS EXISTS
'   The keys of a Collection do not tell upper case from lower case; the header is
'   matched by case, so a name is kept under its code units.
'
' INPUTS
'   value
'     Text to make a key of
'
' RETURNS
'   Four hexadecimal digits per code unit, after a letter so that the key of an
'   empty text is not empty.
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
    Const PROC_NAME             As String = "CORE_CsvReader.UnitsKey"

    Dim CharIndex               As Long     'Character being written
    Dim Key                     As String   'Key so far

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Write four digits per code unit
        Key = "K"
        For CharIndex = 1 To Len(value)
            Key = Key & Right$("000" & Hex$(AscW(Mid$(value, CharIndex, 1)) And &HFFFF&), 4)
        Next CharIndex
        UnitsKey = Key

End Function

Private Sub ReadRecord(ByRef fileBytes() As Byte, ByVal recordNumber As Long, ByVal recordLine As Long)

'
'-------------------------------------------------------------------------------
'                                CHECK A RECORD
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks one record after the header and keeps its values in the column order of
'   the input sheet.
'
' WHY THIS EXISTS
'   Every record must have the fields of the header, and every field the form of its
'   column, before a row is staged.
'
' INPUTS
'   fileBytes
'     Bytes of the file
'
'   recordNumber
'     Record, counted from 1 after the header
'
'   recordLine
'     Physical line on which the record starts
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   A record of empty fields is CSV-BLANK-RECORD and a record whose fields are not
'   as many as those of the header is CSV-FIELD-COUNT; neither is kept. Otherwise
'   turns the field of each column into text, checks it and keeps the record with
'   its line, also when a value has a finding.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   AddFinding, FindingMessage, DecodeField, CheckField.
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
    Const PROC_NAME             As String = "CORE_CsvReader.ReadRecord"

    Dim ColumnIndex             As Long     'Column of the kind
    Dim FieldIndex              As Long     'Field of the record that holds it
    Dim FirstValue              As Long     'Index before the first value of the record in mValues
    Dim Value                   As String   'Text of the field

'-------------------------------------------------------------------------------
' CHECK THE SHAPE
'-------------------------------------------------------------------------------
    'A record of empty fields is blank
        If mRecordBlank Then
            AddFinding "CSV-BLANK-RECORD", recordLine, recordNumber, vbNullString, _
                FindingMessage("CSV-BLANK-RECORD", vbNullString, vbNullString, vbNullString, vbNullString)
            Exit Sub
        End If
    'A record must have the fields of the header
        If mFieldCount <> mHeaderCount Then
            AddFinding "CSV-FIELD-COUNT", recordLine, recordNumber, vbNullString, _
                FindingMessage("CSV-FIELD-COUNT", "count", CStr(mFieldCount), "expected", CStr(mHeaderCount))
            Exit Sub
        End If

'-------------------------------------------------------------------------------
' MAKE ROOM
'-------------------------------------------------------------------------------
    'Size the arrays for the first block, then double them
        If mRecordCount = mRecordCapacity Then
            If mRecordCapacity = 0 Then
                mRecordCapacity = FIRST_BLOCK
                ReDim mValues(1 To mRecordCapacity * mColumnCount)
                ReDim mLines(1 To mRecordCapacity)
            Else
                mRecordCapacity = 2 * mRecordCapacity
                ReDim Preserve mValues(1 To mRecordCapacity * mColumnCount)
                ReDim Preserve mLines(1 To mRecordCapacity)
            End If
        End If

'-------------------------------------------------------------------------------
' CHECK AND KEEP THE VALUES
'-------------------------------------------------------------------------------
    'Take the field of each column, check it and keep its text
        FirstValue = mRecordCount * mColumnCount
        For ColumnIndex = 1 To mColumnCount
            FieldIndex = mPosition(ColumnIndex)
            Value = DecodeField(fileBytes, mFieldStart(FieldIndex), mFieldLength(FieldIndex), mFieldEscaped(FieldIndex))
            CheckField ColumnIndex, Value, mTextControl, recordLine, recordNumber
            mValues(FirstValue + ColumnIndex) = Value
        Next ColumnIndex
    'Keep the record with its line
        mRecordCount = mRecordCount + 1
        mLines(mRecordCount) = recordLine

End Sub

Private Function DecodeField( _
    ByRef fileBytes() As Byte, _
    ByVal contentStart As Long, _
    ByVal contentLength As Long, _
    ByVal escaped As Boolean) As String
'
'-------------------------------------------------------------------------------
'                            TURN A FIELD INTO TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the text of a field from its UTF-8 bytes and notes whether it holds a
'   control character.
'
' WHY THIS EXISTS
'   The workbook holds text as UTF-16; the file holds UTF-8. The text is made from
'   the bytes, so no conversion of Excel or of the system touches a value.
'
' INPUTS
'   fileBytes
'     Bytes of the file, already checked as UTF-8
'
'   contentStart
'     First byte of the content of the field
'
'   contentLength
'     Bytes of the content
'
'   escaped
'     The content holds a doubled quote, which is one quote of the text
'
' RETURNS
'   The text; mTextControl tells whether a character is below a space or is the
'   delete character.
'
' BEHAVIOR
'   Writes the UTF-16 code units of each character, low byte first, into an array of
'   bytes and returns the array as text: a character above U+FFFF takes two code
'   units.
'
' ERROR POLICY
'   None: the bytes were checked by EncodingFinding.
'
' DEPENDENCIES
'   None
'
' NOTES
'   A text has at most as many code units as its bytes, so the array is sized once
'   and the text is cut when it is shorter. The array itself is not resized: in
'   LibreOffice a ReDim Preserve of an array of bytes makes it an array that no
'   longer converts to text. The masks and the factors are Long literals: in Excel
'   a byte masked with an Integer is an Integer, and its product overflows above
'   32767.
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
    Const PROC_NAME             As String = "CORE_CsvReader.DecodeField"

    Dim Units()                 As Byte     'UTF-16 code units of the text, low byte first
    Dim UnitBytes               As Long     'Bytes written to Units
    Dim Position                As Long     'Byte being read
    Dim ContentEnd              As Long     'Byte after the content
    Dim Current                 As Long     'Value of the byte
    Dim CodePoint               As Long     'Character of several bytes
    Dim Surrogate               As Long     'One of the two code units of a character above U+FFFF
    Dim Decoded                 As String   'The text, taken from the array of bytes

'-------------------------------------------------------------------------------
' RETURN AN EMPTY TEXT
'-------------------------------------------------------------------------------
    'An empty field has no byte to read
        mTextControl = False
        If contentLength = 0 Then
            DecodeField = vbNullString
            Exit Function
        End If

'-------------------------------------------------------------------------------
' WRITE THE CODE UNITS
'-------------------------------------------------------------------------------
    'Read one character at a time
        ReDim Units(0 To 2 * contentLength - 1)
        Position = contentStart
        ContentEnd = contentStart + contentLength
        Do While Position < ContentEnd
            Current = fileBytes(Position)
            If Current < &H80 Then
                'One byte: note a control character and skip the second quote of a doubled one
                If Current < BYTE_SPACE Or Current = BYTE_DELETE Then mTextControl = True
                Units(UnitBytes) = Current
                UnitBytes = UnitBytes + 2
                Position = Position + 1
                If escaped Then
                    If Current = mQuote Then Position = Position + 1
                End If
            ElseIf Current < &HE0 Then
                'Two bytes
                CodePoint = (Current And &H1F&) * 64& + (fileBytes(Position + 1) And &H3F&)
                Units(UnitBytes) = CodePoint And &HFF
                Units(UnitBytes + 1) = CodePoint \ 256
                UnitBytes = UnitBytes + 2
                Position = Position + 2
            ElseIf Current < &HF0 Then
                'Three bytes
                CodePoint = (Current And &HF&) * 4096& + (fileBytes(Position + 1) And &H3F&) * 64& _
                    + (fileBytes(Position + 2) And &H3F&)
                Units(UnitBytes) = CodePoint And &HFF
                Units(UnitBytes + 1) = CodePoint \ 256
                UnitBytes = UnitBytes + 2
                Position = Position + 3
            Else
                'Four bytes: a character above U+FFFF, as two code units
                CodePoint = (Current And &H7&) * 262144 + (fileBytes(Position + 1) And &H3F&) * 4096& _
                    + (fileBytes(Position + 2) And &H3F&) * 64& + (fileBytes(Position + 3) And &H3F&) - 65536
                Surrogate = 55296 + CodePoint \ 1024
                Units(UnitBytes) = Surrogate And &HFF
                Units(UnitBytes + 1) = Surrogate \ 256
                Surrogate = 56320 + (CodePoint And 1023)
                Units(UnitBytes + 2) = Surrogate And &HFF
                Units(UnitBytes + 3) = Surrogate \ 256
                UnitBytes = UnitBytes + 4
                Position = Position + 4
            End If
        Loop

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Take the array as text and cut the text to the code units written
        Decoded = Units
        If UnitBytes < 2 * contentLength Then Decoded = Left$(Decoded, UnitBytes \ 2)
        DecodeField = Decoded

End Function

'
'-------------------------------------------------------------------------------
'
'                                 FIELD CHECKS
'
'-------------------------------------------------------------------------------
'

Private Sub CheckField( _
    ByVal columnIndex As Long, _
    ByRef value As String, _
    ByVal hasControl As Boolean, _
    ByVal recordLine As Long, _
    ByVal recordNumber As Long)
'
'-------------------------------------------------------------------------------
'                                 CHECK A VALUE
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks one value against its column and keeps its first finding.
'
' WHY THIS EXISTS
'   A value must have the form of its column before it is staged: a text, a number
'   of the format or a code of a fixed list.
'
' INPUTS
'   columnIndex
'     Column of the kind
'
'   value
'     Text of the field
'
'   hasControl
'     The text holds a control character
'
'   recordLine
'     Physical line on which the record starts
'
'   recordNumber
'     Record, counted from 1 after the header
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Keeps the first of these, in the order of the format: a control character; a
'   value longer than the limit, in UTF-16 code units; a missing required value. An
'   empty value has no other check. A text cannot start with a character that makes
'   a formula. A number or a code cannot have a space before or after it; a number
'   must have the form of the format, and a code must be one of its values, by case.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   AddFinding, FindingMessage, NumberProblem.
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
    Const PROC_NAME             As String = "CORE_CsvReader.CheckField"

    Dim ValueLength             As Long     'UTF-16 code units of the value
    Dim Code                    As String   'Code of the finding, empty for none
    Dim Message                 As String   'Its message

'-------------------------------------------------------------------------------
' FIND THE FIRST FINDING
'-------------------------------------------------------------------------------
    'Checks of every column: control characters, length, required value
        ValueLength = Len(value)
        If hasControl Then
            Code = "CSV-CONTROL"
            Message = FindingMessage(Code, vbNullString, vbNullString, vbNullString, vbNullString)
        ElseIf ValueLength > CSV_MAX_TEXT_LENGTH Then
            Code = "CSV-TOO-LONG"
            Message = FindingMessage(Code, "length", CStr(ValueLength), "limit", CStr(CSV_MAX_TEXT_LENGTH))
        ElseIf ValueLength = 0 Then
            If mRequired(columnIndex) Then
                Code = "CSV-REQUIRED"
                Message = FindingMessage(Code, vbNullString, vbNullString, vbNullString, vbNullString)
            End If
    'A text cannot start a formula
        ElseIf mTypes(columnIndex) = TYPE_TEXT Then
            If InStr(1, CSV_FORMULA_PREFIXES, Left$(value, 1), BINARY_COMPARE) > 0 Then
                Code = "CSV-FORMULA"
                Message = FindingMessage(Code, vbNullString, vbNullString, vbNullString, vbNullString)
            End If
    'A number or a code has no space around it
        ElseIf AscW(value) = BYTE_SPACE Or AscW(Right$(value, 1)) = BYTE_SPACE Then
            Code = "CSV-SPACES"
            Message = FindingMessage(Code, vbNullString, vbNullString, vbNullString, vbNullString)
    'A number has the form of the format
        ElseIf mTypes(columnIndex) = TYPE_NUMBER Then
            If NumberProblem(value) Then
                Code = "CSV-NUMBER"
                Message = FindingMessage(Code, "value", value, vbNullString, vbNullString)
            End If
    'A code is one of the values of its column: the whole value, between two separators
        ElseIf InStr(1, value, CSV_LIST_SEPARATOR, BINARY_COMPARE) > 0 _
            Or InStr(1, mAllowed(columnIndex), CSV_LIST_SEPARATOR & value & CSV_LIST_SEPARATOR, BINARY_COMPARE) = 0 Then
            Code = "CSV-CODE"
            Message = FindingMessage(Code, "value", value, "allowed", mAllowedText(columnIndex))
        End If

'-------------------------------------------------------------------------------
' KEEP THE FINDING
'-------------------------------------------------------------------------------
    'Keep the finding under the column
        If Code <> vbNullString Then
            AddFinding Code, recordLine, recordNumber, mNames(columnIndex), Message
        End If

End Sub

Private Function NumberProblem(ByRef value As String) As Boolean

'
'-------------------------------------------------------------------------------
'                                CHECK A NUMBER
'-------------------------------------------------------------------------------
' PURPOSE
'   Tells whether a text is not a number of the format.
'
' WHY THIS EXISTS
'   The conversions of VBA follow the regional settings and accept more than the
'   format does, so the number is checked on its characters and never converted
'   here.
'
' INPUTS
'   value
'     Text to check; not empty
'
' RETURNS
'   True when the text is not a number of the format.
'
' BEHAVIOR
'   The form is an optional minus sign, an integer part without a leading zero, an
'   optional point with digits after it and an optional exponent, e or E, with an
'   optional sign. The digits before the exponent, without the leading zeros, are at
'   most CSV_MAX_DIGITS. A number that is not zero lies, in absolute value, from
'   1E-307 to 9.99E307.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   The range is checked on the power of ten of the first digit that is not zero:
'   with at most 15 significant digits this is the comparison the reference reader
'   makes on the converted number.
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
    Const PROC_NAME             As String = "CORE_CsvReader.NumberProblem"
    Const UNIT_MINUS            As Long = 45    '-
    Const UNIT_PLUS             As Long = 43    '+
    Const UNIT_POINT            As Long = 46    '.
    Const UNIT_ZERO             As Long = 48    '0
    Const UNIT_NINE             As Long = 57    '9
    Const UNIT_UPPER_E          As Long = 69    'E
    Const UNIT_LOWER_E          As Long = 101   'e
    Const MAX_POWER             As Long = 307   'Power of ten of the largest and of the smallest number

    Dim ValueLength             As Long     'Characters of the text
    Dim CharIndex               As Long     'Character being read
    Dim Unit                    As Long     'Its code unit
    Dim IntegerDigits           As Long     'Digits before the point
    Dim FractionDigits          As Long     'Digits after the point
    Dim AfterPoint              As Boolean  'The point was read
    Dim FirstIsZero             As Boolean  'The first digit is a zero
    Dim LeadingZeros            As Long     'Zeros before the first other digit
    Dim HasOtherDigit           As Boolean  'A digit that is not zero was read
    Dim Significant             As Long     'Digits from the first that is not zero
    Dim LeadingNines            As Long     'Digits 9 among the first three significant digits
    Dim BeyondNines             As Boolean  'A digit that is not zero follows the first three significant digits
    Dim Exponent                As Long     'Exponent without its sign, capped
    Dim ExponentSign            As Long     'Its sign
    Dim ExponentDigits          As Long     'Its digits
    Dim Power                   As Long     'Power of ten of the first digit that is not zero

'-------------------------------------------------------------------------------
' READ THE FORM
'-------------------------------------------------------------------------------
    'Assume a problem until the whole text is read
        NumberProblem = True
        ValueLength = Len(value)
        CharIndex = 1
    'An optional minus sign
        If AscW(value) = UNIT_MINUS Then CharIndex = 2
    'The digits, with one point after the first of them
        Do While CharIndex <= ValueLength
            Unit = AscW(Mid$(value, CharIndex, 1)) And &HFFFF&
            If Unit >= UNIT_ZERO And Unit <= UNIT_NINE Then
                'Count the digit before or after the point
                If AfterPoint Then
                    FractionDigits = FractionDigits + 1
                Else
                    IntegerDigits = IntegerDigits + 1
                    If IntegerDigits = 1 Then FirstIsZero = (Unit = UNIT_ZERO)
                End If
                'Count the zeros before the first other digit, then the significant digits
                If Unit <> UNIT_ZERO Or HasOtherDigit Then
                    HasOtherDigit = True
                    Significant = Significant + 1
                    If Significant <= 3 Then
                        If Unit = UNIT_NINE Then LeadingNines = LeadingNines + 1
                    ElseIf Unit <> UNIT_ZERO Then
                        BeyondNines = True
                    End If
                Else
                    LeadingZeros = LeadingZeros + 1
                End If
            ElseIf Unit = UNIT_POINT And IntegerDigits > 0 And Not AfterPoint Then
                AfterPoint = True
            Else
                Exit Do
            End If
            CharIndex = CharIndex + 1
        Loop
    'At least one digit, no zero before another digit of the integer part, a digit after a point
        If IntegerDigits = 0 Then Exit Function
        If IntegerDigits > 1 And FirstIsZero Then Exit Function
        If AfterPoint And FractionDigits = 0 Then Exit Function
    'An optional exponent: e or E, an optional sign, at least one digit
        ExponentSign = 1
        If CharIndex <= ValueLength Then
            Unit = AscW(Mid$(value, CharIndex, 1)) And &HFFFF&
            If Unit <> UNIT_UPPER_E And Unit <> UNIT_LOWER_E Then Exit Function
            CharIndex = CharIndex + 1
            If CharIndex <= ValueLength Then
                Unit = AscW(Mid$(value, CharIndex, 1)) And &HFFFF&
                If Unit = UNIT_PLUS Or Unit = UNIT_MINUS Then
                    If Unit = UNIT_MINUS Then ExponentSign = -1
                    CharIndex = CharIndex + 1
                End If
            End If
            Do While CharIndex <= ValueLength
                Unit = AscW(Mid$(value, CharIndex, 1)) And &HFFFF&
                If Unit < UNIT_ZERO Or Unit > UNIT_NINE Then Exit Function
                ExponentDigits = ExponentDigits + 1
                If Exponent < EXPONENT_CAP Then Exponent = Exponent * 10 + (Unit - UNIT_ZERO)
                CharIndex = CharIndex + 1
            Loop
            If ExponentDigits = 0 Then Exit Function
        End If

'-------------------------------------------------------------------------------
' CHECK THE DIGITS AND THE RANGE
'-------------------------------------------------------------------------------
    'At most the significant digits of the format; a number of zeros counts as one digit
        If Significant > CSV_MAX_DIGITS Then Exit Function
    'A number that is not zero lies between the smallest and the largest of the format
        If HasOtherDigit Then
            Power = IntegerDigits - 1 - LeadingZeros + ExponentSign * Exponent
            If Power < -MAX_POWER Or Power > MAX_POWER Then Exit Function
            If Power = MAX_POWER Then
                If LeadingNines = 3 And BeyondNines Then Exit Function
            End If
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Report the text as a number of the format
        NumberProblem = False

End Function
