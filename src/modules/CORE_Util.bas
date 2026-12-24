Attribute VB_Name = "CORE_Util"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: CORE_Util
'-------------------------------------------------------------------------------
' PURPOSE
'   Provides lookups on the parameter tables the input layer read, keyed lookups on
'   Collections, value conversions, the sorting of bucket labels and the run log. No
'   regulatory logic lives here.
'
' WHY THIS EXISTS
'   The engine and workbook modules read tables and values and log their findings
'   through these helpers, so each of those rules is written once.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Offers these groups of procedures:
'     - parameter tables: take a table among those the input layer read, its key and
'       value pairs and its numbers
'     - keyed lookups on Collections
'     - conversions: blank and number tests, numbers, flags, text, bucket labels,
'       tenor keys and number lists
'     - sorting of bucket labels
'     - the captions of the column keys
'     - the run log, kept in memory, its error and warning counters and the count of
'       the input rows the loaders rejected
'
' ERROR POLICY
'   ParameterTable raises the error the input layer met when it read the table;
'   KVNumber, TableNumber and ParseNumberList raise vbObjectError + ERR_APP for a
'   required parameter that is blank or not a number.
'
' DEPENDENCIES
'   None
'
' NOTES
'   CORE_Input reads the tagged tables of the parameter sheets (#475); the procedures
'   of this module that take a table work on the arrays it returns.
'
'   The module does not reach a worksheet (#475): the helpers that look a sheet up,
'   format it and protect it are in CORE_Sheet.
'
'   The module also runs in LibreOffice Calc with VBA support for the automated tests.
'   It needs no references beyond the defaults.
'
' PUBLIC SURFACE
'   Parameter tables: ParameterTable, ParameterKeyValues, KVNumber, KVText, KVBool,
'   TableNumber; TABLE_FIELD_SHEET to TABLE_FIELD_HEADER and TABLE_FIELDS.
'   Keyed lookups on Collections: KeyExists, KeyIndex, AddKey.
'   Conversions: IsBlank, IsBlankOrNumber, IsBlankOrBool, ToDouble, IsNumber, ToBool,
'   ToText, BucketLabel, MaxD, MinD, NearlyEqual, TenorKey, ParseNumberList, InNumberList.
'   Sorting: BucketLess, SortLabels.
'   Captions: HeaderCaption.
'   Log: ResetLog, LogMessage, KeepLogLine, RewriteLogLine, LogLineCount, LogLineField,
'   RowId, LogErrorCount, LogWarningCount, CountRejectedRows, RejectedRowCount.
'
' STATE OWNERSHIP
'   Owns the lines of the log, the error and warning counters and the count of the
'   rejected input rows of the current run (mLogLines, mLogCount, mLogCapacity,
'   mErrorCount, mWarningCount, mRejectedRowCount); ResetLog resets them, and
'   CORE_Output.WriteLog writes the lines to the Log sheet (#475).
'
' UPDATED
'   2026-12-24
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const BINARY_COMPARE    As Long = 0     'vbBinaryCompare
    Private Const LOG_FIELDS        As Long = 11    'Fields kept for a log line: the columns of the Log, the lookup sheet, the field and the link
    Private Const LOG_FIRST_LINES   As Long = 16    'Log lines the first block holds; each further block doubles it

'-------------------------------------------------------------------------------
' PUBLIC CONSTANTS
'-------------------------------------------------------------------------------
    Public Const ERR_APP            As Long = 2048  'Offset from vbObjectError

    'Fields of a parameter table that the input layer read: the columns of the array of tables
    Public Const TABLE_FIELD_SHEET          As Long = 1 'Name of the sheet
    Public Const TABLE_FIELD_TAG            As Long = 2 'Tag of the table, without brackets
    Public Const TABLE_FIELD_DATA           As Long = 3 'Data rows as a 1-based 2D array, or Empty
    Public Const TABLE_FIELD_ROWS           As Long = 4 'Number of data rows
    Public Const TABLE_FIELD_COLUMNS        As Long = 5 'Number of columns of the header row
    Public Const TABLE_FIELD_ERROR          As Long = 6 'Number of the error met when the table was read; 0 for none
    Public Const TABLE_FIELD_ERROR_SOURCE   As Long = 7 'Source of that error
    Public Const TABLE_FIELD_ERROR_TEXT     As Long = 8 'Message of that error
    Public Const TABLE_FIELD_HEADER         As Long = 9 'Captions of the header row as a 1-based array, or Empty
    Public Const TABLE_FIELDS               As Long = 9 'Number of fields

'-------------------------------------------------------------------------------
' PRIVATE STATE
'-------------------------------------------------------------------------------
    Private mLogLines()             As Variant      'Log lines of the current run: field, line
    Private mLogCount               As Long         'Log lines kept
    Private mLogCapacity            As Long         'Log lines mLogLines has room for; 0 before the first line
    Private mErrorCount             As Long         'ERROR lines of the current run
    Private mWarningCount           As Long         'WARN lines of the current run
    Private mRejectedRowCount       As Long         'Input rows the loaders rejected in the current run


'
'-------------------------------------------------------------------------------
'
'                               PARAMETER TABLES
'
'-------------------------------------------------------------------------------
'

Public Function ParameterTable( _
    ByRef tables As Variant, _
    ByVal sheetName As String, _
    ByVal tag As String, _
    ByRef nRows As Long, _
    ByRef nCols As Long) As Variant
'
'-------------------------------------------------------------------------------
'                           RETURN A PARAMETER TABLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the data rows of a tagged table, among the tables the input layer read, as
'   a 1-based 2D array (rows x columns) and sets nRows and nCols.
'
' WHY THIS EXISTS
'   The loaders of the parameters do not reach a worksheet (#475): the input layer
'   reads the tables before the load, and the loaders take each table here, by its
'   sheet and its tag.
'
' INPUTS
'   tables
'     Tables that CORE_Input.ReadParameterTables returned: one row per table, with
'     the fields TABLE_FIELD_SHEET to TABLE_FIELD_ERROR_TEXT
'
'   sheetName
'     Name of the sheet that holds the table
'
'   tag
'     Tag of the table, without brackets
'
'   nRows
'     Receives the number of data rows
'
'   nCols
'     Receives the number of columns of the header row
'
' RETURNS
'   The array of cell values, or Empty when the table has no data rows or no columns.
'
' BEHAVIOR
'   Finds the table by its sheet and its tag. When the input layer met an error as it
'   read the table, raises that error again; else returns the rows and their counts.
'
' ERROR POLICY
'   Raises the error the input layer kept for the table, with its number, source and
'   message: a missing sheet, a missing table, a blank key or a blank data row. The
'   error is raised here, when a loader asks for the table, so that a run stops on the
'   first problem in the order of the load, as when each loader read its sheet. Raises
'   vbObjectError + ERR_APP when the table is not among those read.
'
' DEPENDENCIES
'   TABLE_FIELD_SHEET, TABLE_FIELD_TAG, TABLE_FIELD_DATA, TABLE_FIELD_ROWS,
'   TABLE_FIELD_COLUMNS, TABLE_FIELD_ERROR, TABLE_FIELD_ERROR_SOURCE,
'   TABLE_FIELD_ERROR_TEXT, ERR_APP
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Util.ParameterTable"

    Dim TableIndex              As Long     'Table being tested

'-------------------------------------------------------------------------------
' FIND TABLE
'-------------------------------------------------------------------------------
    'Return the table with this sheet and tag, or raise the error met when it was read
        nRows = 0
        nCols = 0
        ParameterTable = Empty
        If IsArray(tables) Then
            For TableIndex = LBound(tables, 1) To UBound(tables, 1)
                If tables(TableIndex, TABLE_FIELD_SHEET) = sheetName And tables(TableIndex, TABLE_FIELD_TAG) = tag Then
                    If tables(TableIndex, TABLE_FIELD_ERROR) <> 0 Then
                        Err.Raise tables(TableIndex, TABLE_FIELD_ERROR), tables(TableIndex, TABLE_FIELD_ERROR_SOURCE), _
                            tables(TableIndex, TABLE_FIELD_ERROR_TEXT) 'The table names its own source; style-ignore: RaiseSource
                    End If
                    nRows = tables(TableIndex, TABLE_FIELD_ROWS)
                    nCols = tables(TableIndex, TABLE_FIELD_COLUMNS)
                    ParameterTable = tables(TableIndex, TABLE_FIELD_DATA)
                    Exit Function
                End If
            Next TableIndex
        End If

'-------------------------------------------------------------------------------
' REJECT UNKNOWN TABLE
'-------------------------------------------------------------------------------
    'Reject a table the input layer was not asked to read
        Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
            "Table [" & tag & "] of sheet " & sheetName & " was not read"

End Function

Public Function ParameterKeyValues( _
    ByRef tables As Variant, _
    ByVal sheetName As String, _
    ByVal tag As String) As Collection
'
'-------------------------------------------------------------------------------
'                           READ KEY AND VALUE PAIRS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns a [TAG] Key | Value table, among the tables the input layer read, as a
'   Collection keyed by upper-case key.
'
' WHY THIS EXISTS
'   Parameters are looked up by name; the Collection gives that lookup.
'
' INPUTS
'   tables
'     Tables that CORE_Input.ReadParameterTables returned
'
'   sheetName
'     Name of the sheet that holds the table
'
'   tag
'     Tag of the table, without brackets
'
' RETURNS
'   A Collection whose items are the second column and whose keys are the trimmed
'   upper-case first column.
'
' BEHAVIOR
'   Takes the table with ParameterTable, then adds one item per row. A key that is
'   already in the Collection is not added again.
'
' ERROR POLICY
'   A duplicate key is logged as WARN (key and table named) and ignored. Errors of
'   ParameterTable are not handled here.
'
' DEPENDENCIES
'   ParameterTable, LogMessage
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Util.ParameterKeyValues"

    Dim TableValues             As Variant          'Table returned by ParameterTable
    Dim RowCount                As Long             'Number of data rows
    Dim ColumnCount             As Long             'Number of columns
    Dim RowIndex                As Long             'Row being added
    Dim KeyValues               As New Collection   'Items keyed by upper-case key

'-------------------------------------------------------------------------------
' READ TABLE
'-------------------------------------------------------------------------------
    'Take the table as an array
        TableValues = ParameterTable(tables, sheetName, tag, RowCount, ColumnCount)

'-------------------------------------------------------------------------------
' ADD PAIRS
'-------------------------------------------------------------------------------
    'Add each row under its upper-case key; a duplicate key is logged and ignored
        For RowIndex = 1 To RowCount
            On Error Resume Next
            KeyValues.Add TableValues(RowIndex, 2), UCase$(Trim$(CStr(TableValues(RowIndex, 1))))
            If Err.Number <> 0 Then
                Err.Clear
                On Error GoTo 0
                LogMessage "WARN", sheetName, "Duplicate key ignored in [" & tag & "]: " & _
                    CStr(TableValues(RowIndex, 1)), , CStr(TableValues(RowIndex, 1)), _
                    findingCode:="PARAM-DUPLICATE-KEY", findingField:="Code"
            End If
            On Error GoTo 0
        Next RowIndex

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the Collection
        Set ParameterKeyValues = KeyValues

End Function

Public Function KVNumber(ByVal col As Collection, ByVal key As String, ByVal source As String) As Double

'
'-------------------------------------------------------------------------------
'                            READ A REQUIRED NUMBER
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the value of a required key as a Double.
'
' WHY THIS EXISTS
'   A parameter that is missing or not numeric must stop the run and name the key.
'
' INPUTS
'   col
'     Collection built by ParameterKeyValues
'
'   key
'     Key to read; the case is ignored
'
'   source
'     Name of the table, used in the error messages
'
' RETURNS
'   The numeric value of the key.
'
' BEHAVIOR
'   Checks that the key exists, reads its value, checks that it is a number and converts
'   it.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP when the key is missing ("Missing parameter") or its
'   value is not a number ("Invalid numeric parameter"); the message names the key and
'   the source.
'
' DEPENDENCIES
'   KeyExists, IsNumber, ToDouble
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Util.KVNumber"

    Dim ParameterValue          As Variant  'Value stored under the key

'-------------------------------------------------------------------------------
' VALIDATE KEY
'-------------------------------------------------------------------------------
    'Reject a missing key
        If Not KeyExists(col, key) Then
            Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                "Missing parameter " & key & " (" & source & ")"
        End If

'-------------------------------------------------------------------------------
' READ VALUE
'-------------------------------------------------------------------------------
    'Read the value stored under the key
        ParameterValue = col.Item(UCase$(key))
    'Reject a value that is not a number
        If Not IsNumber(ParameterValue) Then
            Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                "Invalid numeric parameter " & key & " (" & source & ")"
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the value as a Double
        KVNumber = ToDouble(ParameterValue, 0#)

End Function

Public Function TableNumber( _
    ByRef t As Variant, _
    ByVal r As Long, _
    ByVal c As Long, _
    ByVal sheetName As String, _
    ByVal tag As String) As Double
'
'-------------------------------------------------------------------------------
'                         READ A REQUIRED TABLE NUMBER
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the number in data row r, column c of a table returned by ParameterTable.
'
' WHY THIS EXISTS
'   A parameter that is blank or not a number must never be read as zero; the error
'   names where it is.
'
' INPUTS
'   t
'     Array returned by ParameterTable
'
'   r
'     Data row
'
'   c
'     Column
'
'   sheetName
'     Sheet of the table, used in the error message
'
'   tag
'     Tag of the table, used in the error message
'
' RETURNS
'   The value converted to a Double.
'
' BEHAVIOR
'   Checks that the cell value is a number, then converts it.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP naming the table, the data row, the column, the sheet
'   and the value (error value, blank or the text) when the value is not a number.
'
' DEPENDENCIES
'   IsNumber, ToDouble, DescribeValue
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Util.TableNumber"

'-------------------------------------------------------------------------------
' VALIDATE VALUE
'-------------------------------------------------------------------------------
    'Reject a value that is blank or not a number
        If Not IsNumber(t(r, c)) Then
            Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                "Invalid numeric parameter in [" & tag & "] data row " & r & ", column " & c & _
                " (" & sheetName & "): " & DescribeValue(t(r, c))
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the value as a Double
        TableNumber = ToDouble(t(r, c), 0#)

End Function

Private Function DescribeValue(ByVal v As Variant) As String

'
'-------------------------------------------------------------------------------
'                        DESCRIBE A VALUE FOR A MESSAGE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns "error value" for an error, "blank" for a blank value and the text between
'   single quotes otherwise.
'
' INPUTS
'   v
'     Value to describe
'
' RETURNS
'   The description.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DESCRIBE
'-------------------------------------------------------------------------------
    'Name an error value or a blank, quote any other value
        If IsError(v) Then
            DescribeValue = "error value"
        ElseIf IsBlank(v) Then
            DescribeValue = "blank"
        Else
            DescribeValue = "'" & CStr(v) & "'"
        End If

End Function

Public Function KVText(ByVal col As Collection, ByVal key As String, ByVal defaultValue As String) As String

'
'-------------------------------------------------------------------------------
'                             READ AN OPTIONAL TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the text stored under a key, or a default when the key is absent.
'
' WHY THIS EXISTS
'   A text parameter may be left out of its table.
'
' INPUTS
'   col
'     Collection built by ParameterKeyValues
'
'   key
'     Key to read; the case is ignored
'
'   defaultValue
'     Text returned when the key is absent
'
' RETURNS
'   The trimmed text of the item, or defaultValue.
'
' BEHAVIOR
'   Returns the item converted to text and trimmed when the key exists, otherwise the
'   default.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   KeyExists
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the stored text or the default
        If KeyExists(col, key) Then
            KVText = Trim$(CStr(col.Item(UCase$(key))))
        Else
            KVText = defaultValue
        End If

End Function

Public Function KVBool( _
    ByVal col As Collection, _
    ByVal key As String, _
    ByVal defaultValue As Boolean, _
    ByVal source As String) As Boolean
'
'-------------------------------------------------------------------------------
'                             READ AN OPTIONAL FLAG
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the flag stored under a key, or a default when the key is absent or its
'   value is blank.
'
' WHY THIS EXISTS
'   A flag parameter may be left out of its table or left blank, but a value that is
'   not a flag must stop the run and name the key: read as the default, it would turn a
'   switch off without a word.
'
' INPUTS
'   col
'     Collection built by ParameterKeyValues
'
'   key
'     Key to read; the case is ignored
'
'   defaultValue
'     Flag returned when the key is absent or its value is blank
'
'   source
'     Name of the table, used in the error message
'
' RETURNS
'   The flag read by ToBool, or defaultValue.
'
' BEHAVIOR
'   Returns the default when the key is absent. Otherwise reads its value: a blank value
'   is the default, a Boolean or one of the texts ToBool knows is that flag, and any
'   other value is rejected.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP when the value is neither blank nor a flag ("Invalid
'   flag parameter"); the message names the key and the source.
'
' DEPENDENCIES
'   KeyExists, IsBlank, ToBool
'
' NOTES
'   ToBool returns the default it is given for a value it does not know, so a value
'   that reads differently under the two defaults is not a flag.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Util.KVBool"

    Dim FlagValue               As Variant  'Value stored under the key

'-------------------------------------------------------------------------------
' HANDLE MISSING KEY
'-------------------------------------------------------------------------------
    'Return the default when the key is absent
        If Not KeyExists(col, key) Then
            KVBool = defaultValue
            Exit Function
        End If

'-------------------------------------------------------------------------------
' VALIDATE VALUE
'-------------------------------------------------------------------------------
    'Read the value stored under the key
        FlagValue = col.Item(UCase$(key))
    'Reject a value that is neither blank nor a flag
        If Not IsBlank(FlagValue) Then
            If ToBool(FlagValue, True) <> ToBool(FlagValue, False) Then
                Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                    "Invalid flag parameter " & key & " (" & source & "): use TRUE or FALSE"
            End If
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the stored flag, or the default for a blank value
        KVBool = ToBool(FlagValue, defaultValue)

End Function

'
'-------------------------------------------------------------------------------
'
'                       COLLECTIONS AS KEY -> VALUE MAPS
'
'-------------------------------------------------------------------------------
'

Public Function KeyExists(ByVal col As Collection, ByVal key As String) As Boolean

'
'-------------------------------------------------------------------------------
'                           TEST WHETHER A KEY EXISTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when the Collection holds an item under the key.
'
' WHY THIS EXISTS
'   A Collection has no test for a key; reading a missing key raises.
'
' INPUTS
'   col
'     Collection to look in
'
'   key
'     Key to look for; the case is ignored
'
' RETURNS
'   True when the key exists, False when it does not.
'
' BEHAVIOR
'   Reads the item under the upper-case key; an error jumps to the handler, which
'   returns False.
'
' ERROR POLICY
'   The error of a missing key is the signal and is not raised.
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
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Util.KeyExists"

    Dim Stored                  As Variant  'Item read under the key

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo Missing

'-------------------------------------------------------------------------------
' LOOK UP KEY
'-------------------------------------------------------------------------------
    'Read the item under the upper-case key
        Stored = col.Item(UCase$(key))
    'Report the key as found
        KeyExists = True

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Missing:
    'Report the key as missing
        KeyExists = False 'A missing key, not an error; style-ignore: ErrorCapture

End Function

Public Function KeyIndex(ByVal col As Collection, ByVal key As String) As Long

'
'-------------------------------------------------------------------------------
'                           RETURN THE INDEX OF A KEY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the index stored under a key, or 0 when the key is absent.
'
' WHY THIS EXISTS
'   Collections of positions let callers find an item by name.
'
' INPUTS
'   col
'     Collection to look in
'
'   key
'     Key to look for; the case is ignored
'
' RETURNS
'   The item converted to a Long, or 0 when the key is absent.
'
' BEHAVIOR
'   Reads the item under the upper-case key and converts it; an error jumps to the
'   handler, which returns 0.
'
' ERROR POLICY
'   The error of a missing key is the signal and is not raised.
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
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Util.KeyIndex"

    Dim Stored                  As Variant  'Item read under the key

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo Missing

'-------------------------------------------------------------------------------
' LOOK UP KEY
'-------------------------------------------------------------------------------
    'Read the item under the upper-case key
        Stored = col.Item(UCase$(key))
    'Return the item as a Long
        KeyIndex = CLng(Stored)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Missing:
    'Return 0 for a missing key
        KeyIndex = 0 'A missing key, not an error; style-ignore: ErrorCapture

End Function

Public Sub AddKey(ByVal col As Collection, ByVal key As String, ByVal value As Variant)

'
'-------------------------------------------------------------------------------
'                            ADD AN ITEM UNDER A KEY
'-------------------------------------------------------------------------------
' PURPOSE
'   Adds an item to the Collection under the upper-case key.
'
' WHY THIS EXISTS
'   Keys are kept in upper case so that KeyExists and KeyIndex ignore the case.
'
' INPUTS
'   col
'     Collection to add to
'
'   key
'     Key of the item
'
'   value
'     Item to add
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Adds the item under the upper-case key.
'
' ERROR POLICY
'   A key that is already in the Collection raises the error of Collection.Add; it is
'   not handled here.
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
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ADD ITEM
'-------------------------------------------------------------------------------
    'Add the item under the upper-case key
        col.Add value, UCase$(key)

End Sub

'
'-------------------------------------------------------------------------------
'
'                           CONVERSIONS AND NUMERICS
'
'-------------------------------------------------------------------------------
'

Public Function IsBlank(ByVal v As Variant) As Boolean

'
'-------------------------------------------------------------------------------
'                            TEST FOR A BLANK VALUE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when a value is Empty, Null or text that is empty after trimming.
'
' WHY THIS EXISTS
'   Cells read as blank must be recognised the same way everywhere.
'
' INPUTS
'   v
'     Value to test
'
' RETURNS
'   True for Empty, Null or blank text; False for an error value and for any other
'   value.
'
' BEHAVIOR
'   Tests Empty and Null, then error values, then the trimmed text.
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
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Classify the value
        If IsEmpty(v) Or IsNull(v) Then
            IsBlank = True
        ElseIf IsError(v) Then
            IsBlank = False
        Else
            IsBlank = (Trim$(CStr(v)) = vbNullString)
        End If

End Function

Public Function ToDouble(ByVal v As Variant, ByVal defaultValue As Double) As Double

'
'-------------------------------------------------------------------------------
'                          CONVERT A VALUE TO A DOUBLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns a value as a Double, or the default for a blank or error value.
'
' WHY THIS EXISTS
'   Numeric cells keep their value; text must match the complete invariant decimal
'   grammar, so the result does not depend on the text locale of the host.
'
' INPUTS
'   v
'     Value to convert
'
'   defaultValue
'     Value returned for a blank or error value
'
' RETURNS
'   The number, or defaultValue for a blank or error value.
'
' BEHAVIOR
'   Returns the default for a blank or error value, otherwise parses the value with
'   TryNumber.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP ("Invalid numeric value; use a numeric cell or
'   dot-decimal text") when the value is not a number.
'
' DEPENDENCIES
'   IsBlank, TryNumber
'
' NOTES
'   Text is an optional sign, digits, a dot and an E exponent; there is no grouping and
'   no comma.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Util.ToDouble"

    Dim ParsedValue             As Double   'Number read from the value

'-------------------------------------------------------------------------------
' CONVERT
'-------------------------------------------------------------------------------
    'Use the default for a blank or error value, otherwise parse the value
        If IsBlank(v) Or IsError(v) Then
            ToDouble = defaultValue
        ElseIf TryNumber(v, ParsedValue) Then
            ToDouble = ParsedValue
        Else
            Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                "Invalid numeric value; use a numeric cell or dot-decimal text"
        End If

End Function

Public Function IsNumber(ByVal v As Variant) As Boolean

'
'-------------------------------------------------------------------------------
'                               TEST FOR A NUMBER
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when a value is a number under the rule of ToDouble.
'
' WHY THIS EXISTS
'   Validation and conversion use the same rule, independent of the text locale of the
'   host.
'
' INPUTS
'   v
'     Value to test
'
' RETURNS
'   True when TryNumber accepts the value.
'
' BEHAVIOR
'   Calls TryNumber and discards the parsed number.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   TryNumber
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Util.IsNumber"

    Dim ParsedValue             As Double   'Number read from the value, not used

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Test the value with the shared parser
        IsNumber = TryNumber(v, ParsedValue)

End Function

Private Function TryNumber(ByVal v As Variant, ByRef parsed As Double) As Boolean

'
'-------------------------------------------------------------------------------
'                                PARSE A NUMBER
'-------------------------------------------------------------------------------
' PURPOSE
'   Tests whether a value is a number and returns it in parsed.
'
' WHY THIS EXISTS
'   It is the one validation and conversion path, independent of the text locale of the
'   host.
'
' INPUTS
'   v
'     Value to test
'
'   parsed
'     Receives the number when the function returns True
'
' RETURNS
'   True when the value is a number. False for Empty, Null, error, Boolean and Date
'   values and for text that is not a number.
'
' BEHAVIOR
'   For text, trims it and checks the whole grammar:
'     - an optional sign
'     - digits, with an optional dot and more digits
'     - at least one digit
'     - an optional E (any case) with an optional sign and at least one digit
'     - nothing else
'   Then reads the number with Val. For any other type, requires IsNumeric and converts
'   with CDbl.
'
' ERROR POLICY
'   Does not raise: an error jumps to the handler, which clears it and returns False.
'
' DEPENDENCIES
'   ReadDigits
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Util.TryNumber"

    Dim TrimmedText             As String   'Trimmed text of the value
    Dim Position                As Long     'Position being read in the text
    Dim DigitCount              As Long     'Digits found in the mantissa
    Dim CurrentChar             As String   'Character being tested

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo Invalid

'-------------------------------------------------------------------------------
' REJECT BY TYPE
'-------------------------------------------------------------------------------
    'Reject Empty, Null and error values
        If IsEmpty(v) Or IsNull(v) Or IsError(v) Then Exit Function
    'Reject Boolean and Date values
        If VarType(v) = vbBoolean Or VarType(v) = vbDate Then Exit Function

'-------------------------------------------------------------------------------
' READ NUMBER
'-------------------------------------------------------------------------------
    'Parse text by the grammar, convert any other value as a number
        If VarType(v) = vbString Then
            TrimmedText = Trim$(CStr(v))
            If Len(TrimmedText) = 0 Then Exit Function
            ' Optional sign
            Position = 1
            CurrentChar = Mid$(TrimmedText, Position, 1)
            If CurrentChar = "+" Or CurrentChar = "-" Then Position = Position + 1
            ' Digits, then an optional dot with more digits
            DigitCount = ReadDigits(TrimmedText, Position)
            If Mid$(TrimmedText, Position, 1) = "." Then
                Position = Position + 1
                DigitCount = DigitCount + ReadDigits(TrimmedText, Position)
            End If
            If DigitCount = 0 Then Exit Function
            ' Optional exponent: E, an optional sign and at least one digit
            If UCase$(Mid$(TrimmedText, Position, 1)) = "E" Then
                Position = Position + 1
                CurrentChar = Mid$(TrimmedText, Position, 1)
                If CurrentChar = "+" Or CurrentChar = "-" Then Position = Position + 1
                If ReadDigits(TrimmedText, Position) = 0 Then Exit Function
            End If
            ' Nothing may follow
            If Position <> Len(TrimmedText) + 1 Then Exit Function
            parsed = Val(TrimmedText)
        Else
            If Not IsNumeric(v) Then Exit Function
            parsed = CDbl(v)
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Report the value as a number
        TryNumber = True

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Invalid:
    'Clear the error and report the value as not a number
        Err.Clear 'Not a number, not an error; style-ignore: ErrorCapture
        TryNumber = False

End Function

Private Function ReadDigits(ByVal s As String, ByRef pos As Long) As Long

'
'-------------------------------------------------------------------------------
'                        COUNT THE DIGITS AT A POSITION
'-------------------------------------------------------------------------------
' PURPOSE
'   Counts the digits from position pos of s and moves pos past them.
'
' INPUTS
'   s
'     Text to read
'
'   pos
'     Position to start at; receives the position after the digits
'
' RETURNS
'   The number of digits read, 0 when the character at pos is not a digit.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Util.ReadDigits"

    Dim StartPosition           As Long     'Position at the start
    Dim CurrentChar             As String   'Character being tested

'-------------------------------------------------------------------------------
' COUNT DIGITS
'-------------------------------------------------------------------------------
    'Remember the start, then step over the digits
        StartPosition = pos
        Do While pos <= Len(s)
            CurrentChar = Mid$(s, pos, 1)
            If CurrentChar < "0" Or CurrentChar > "9" Then Exit Do
            pos = pos + 1
        Loop
    'Return the number of digits read
        ReadDigits = pos - StartPosition

End Function

Public Function ToBool(ByVal v As Variant, ByVal defaultValue As Boolean) As Boolean

'
'-------------------------------------------------------------------------------
'                           CONVERT A VALUE TO A FLAG
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns a value as a Boolean, or the default for a blank, error or unrecognized
'   value.
'
' WHY THIS EXISTS
'   Flags come from cells that hold a Boolean, text or a number.
'
' INPUTS
'   v
'     Value to convert
'
'   defaultValue
'     Flag returned for a blank, error or unrecognized value
'
' RETURNS
'   The flag.
'
' BEHAVIOR
'   Returns the default for a blank or error value and the value itself for a Boolean.
'   Any other value is converted to trimmed upper-case text and read as:
'     - TRUE, YES, Y, 1 or -1: True
'     - FALSE, NO, N or 0: False
'     - anything else: the default
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   IsBlank
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Util.ToBool"

    Dim NormalizedText          As String   'Trimmed upper-case text of the value

'-------------------------------------------------------------------------------
' HANDLE BLANK AND BOOLEAN
'-------------------------------------------------------------------------------
    'Return the default for a blank or error value
        If IsBlank(v) Or IsError(v) Then
            ToBool = defaultValue
            Exit Function
        End If
    'Return a Boolean as it is
        If VarType(v) = vbBoolean Then
            ToBool = CBool(v)
            Exit Function
        End If

'-------------------------------------------------------------------------------
' READ TEXT
'-------------------------------------------------------------------------------
    'Read the trimmed upper-case text as a flag
        NormalizedText = UCase$(Trim$(CStr(v)))
        Select Case NormalizedText
            Case "TRUE", "YES", "Y", "1", "-1"
                ToBool = True
            Case "FALSE", "NO", "N", "0"
                ToBool = False
            Case Else
                ToBool = defaultValue
        End Select

End Function

Public Function ToText(ByVal v As Variant) As String

'
'-------------------------------------------------------------------------------
'                            CONVERT A VALUE TO TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns a value as trimmed upper-case text, or an empty string for a blank or error
'   value.
'
' WHY THIS EXISTS
'   Codes read from cells are compared in one normal form.
'
' INPUTS
'   v
'     Value to convert
'
' RETURNS
'   The text, or an empty string.
'
' BEHAVIOR
'   Tests IsBlank and IsError, then trims the text of the value and converts it to upper
'   case.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   IsBlank
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return an empty string for a blank or error value, otherwise the normalized text
        If IsBlank(v) Or IsError(v) Then
            ToText = vbNullString
        Else
            ToText = UCase$(Trim$(CStr(v)))
        End If

End Function

Public Function BucketLabel(ByVal v As Variant) As String

'
'-------------------------------------------------------------------------------
'                           NORMALIZE A BUCKET LABEL
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns a bucket label: an integer for a number, upper-case text otherwise.
'
' WHY THIS EXISTS
'   A non-integral number must be rejected, not rounded into another bucket: 8.6 must
'   not become bucket 9.
'
' INPUTS
'   v
'     Bucket value read from a cell
'
' RETURNS
'   The integer as text, "NON-INTEGER " followed by the value for a number that is not
'   an integer, or the upper-case text.
'
' BEHAVIOR
'   For a number, tests whether it equals its integer part. Any other value goes through
'   ToText.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   IsNumber, ToDouble, ToText
'
' NOTES
'   The returned label for a non-integral number matches no bucket.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Util.BucketLabel"

    Dim NumericValue            As Double   'Value as a number

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Label a number by its integer value, any other value by its text
        If IsNumber(v) Then
            NumericValue = ToDouble(v, 0#)
            If NumericValue = Int(NumericValue) Then
                BucketLabel = CStr(CLng(NumericValue))
            Else
                BucketLabel = "NON-INTEGER " & CStr(v)
            End If
        Else
            BucketLabel = ToText(v)
        End If

End Function

Public Function IsBlankOrNumber(ByVal v As Variant) As Boolean

'
'-------------------------------------------------------------------------------
'                         TEST FOR A BLANK OR A NUMBER
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True for a blank cell or a number.
'
' WHY THIS EXISTS
'   Optional numeric inputs (tenor, maturity, LGD override) must not read text as zero.
'
' INPUTS
'   v
'     Value to test
'
' RETURNS
'   True when IsBlank or IsNumber is True.
'
' BEHAVIOR
'   Combines IsBlank and IsNumber.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   IsBlank, IsNumber
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Accept a blank or a number
        IsBlankOrNumber = IsBlank(v) Or IsNumber(v)

End Function

Public Function IsBlankOrBool(ByVal v As Variant) As Boolean

'
'-------------------------------------------------------------------------------
'                         TEST FOR A BLANK OR A BOOLEAN
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True for a blank cell, a Boolean, or the text TRUE or FALSE (any case,
'   surrounding spaces ignored).
'
' WHY THIS EXISTS
'   An optional flag accepts nothing else: aliases such as YES, N or 1 are rejected, not
'   read as a flag (#144).
'
' INPUTS
'   v
'     Value to test
'
' RETURNS
'   True for the accepted values, False for an error value and for anything else.
'
' BEHAVIOR
'   Tests blank, error, Boolean and string in this order; a string is accepted when its
'   trimmed upper-case text is TRUE or FALSE.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   IsBlank
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Accept a blank, a Boolean, or the text TRUE or FALSE
        If IsBlank(v) Then
            IsBlankOrBool = True
        ElseIf IsError(v) Then
            IsBlankOrBool = False
        ElseIf VarType(v) = vbBoolean Then
            IsBlankOrBool = True
        ElseIf VarType(v) = vbString Then
            Select Case UCase$(Trim$(v))
                Case "TRUE", "FALSE"
                    IsBlankOrBool = True
                Case Else
                    IsBlankOrBool = False
            End Select
        Else
            IsBlankOrBool = False
        End If

End Function

Public Function MaxD(ByVal a As Double, ByVal b As Double) As Double

'
'-------------------------------------------------------------------------------
'                           RETURN THE LARGER DOUBLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the larger of two Double values.
'
' WHY THIS EXISTS
'   Code that needs a maximum calls one helper.
'
' INPUTS
'   a, b
'     The values to compare
'
' RETURNS
'   The larger value; b when they are equal.
'
' BEHAVIOR
'   Compares a with b.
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
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the larger value
        If a > b Then
            MaxD = a
        Else
            MaxD = b
        End If

End Function

Public Function MinD(ByVal a As Double, ByVal b As Double) As Double

'
'-------------------------------------------------------------------------------
'                           RETURN THE SMALLER DOUBLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the smaller of two Double values.
'
' WHY THIS EXISTS
'   Code that needs a minimum calls one helper.
'
' INPUTS
'   a, b
'     The values to compare
'
' RETURNS
'   The smaller value; b when they are equal.
'
' BEHAVIOR
'   Compares a with b.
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
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the smaller value
        If a < b Then
            MinD = a
        Else
            MinD = b
        End If

End Function

Public Function NearlyEqual(ByVal a As Double, ByVal b As Double) As Boolean

'
'-------------------------------------------------------------------------------
'                      TEST TWO DOUBLES FOR NEAR EQUALITY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when two values differ by at most 0.0000001 times the larger of 1 and
'   their absolute values.
'
' WHY THIS EXISTS
'   Results computed by different routes are compared with a relative tolerance.
'
' INPUTS
'   a, b
'     The values to compare
'
' RETURNS
'   True when the values are nearly equal.
'
' BEHAVIOR
'   Compares the absolute difference with the tolerance.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   MaxD
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Compare the difference with the relative tolerance
        NearlyEqual = (Abs(a - b) <= 0.0000001 * MaxD(1#, MaxD(Abs(a), Abs(b))))

End Function

Public Function TenorKey(ByVal t As Double) As String

'
'-------------------------------------------------------------------------------
'                               BUILD A TENOR KEY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns a locale-independent key for a maturity or tenor in years.
'
' WHY THIS EXISTS
'   A tenor is used as a Collection key, and the text of a Double depends on the locale.
'
' INPUTS
'   t
'     Maturity or tenor in years
'
' RETURNS
'   The tenor times 10000, rounded, as an integer in text.
'
' BEHAVIOR
'   Multiplies by 10000, rounds to 0 decimals and converts to Long, then to text.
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
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the tenor in ten-thousandths of a year as text
        TenorKey = CStr(CLng(Round(t * 10000#, 0)))

End Function

Public Function ParseNumberList(ByVal s As String, ByRef values() As Double, ByVal source As String) As Long

'
'-------------------------------------------------------------------------------
'                            PARSE A LIST OF NUMBERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Parses a required list such as "0.25,0.5,1" into a 1-based Double array and returns
'   the count.
'
' WHY THIS EXISTS
'   No vertex may be dropped silently: an empty list, a blank entry or an entry that is
'   not a number stops the run.
'
' INPUTS
'   s
'     Comma-separated list
'
'   values
'     Receives the numbers, indexed from 1
'
'   source
'     Name of the list, used in the error messages
'
' RETURNS
'   The number of values.
'
' BEHAVIOR
'   Splits the list at commas, sizes values to the number of parts, then trims each
'   part, rejects it when blank or not a number and converts it.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP naming the source for an empty list, a blank entry
'   (for example "0.25,,1" or a trailing comma) or an entry that is not a number.
'
' DEPENDENCIES
'   IsNumber, ToDouble
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Util.ParseNumberList"

    Dim Entries                 As Variant  'Parts of the list
    Dim EntryIndex              As Long     'Part being read
    Dim EntryCount              As Long     'Values stored
    Dim Entry                   As String   'Trimmed text of the part

'-------------------------------------------------------------------------------
' VALIDATE LIST
'-------------------------------------------------------------------------------
    'Reject an empty list
        If Trim$(s) = vbNullString Then
            Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                "Missing list " & source
        End If

'-------------------------------------------------------------------------------
' SPLIT LIST
'-------------------------------------------------------------------------------
    'Split the list and size the result
        Entries = Split(s, ",")
        ReDim values(1 To UBound(Entries) - LBound(Entries) + 1)
        EntryCount = 0

'-------------------------------------------------------------------------------
' CONVERT ENTRIES
'-------------------------------------------------------------------------------
    'Reject a blank or non-numeric entry, convert the others
        For EntryIndex = LBound(Entries) To UBound(Entries)
            Entry = Trim$(CStr(Entries(EntryIndex)))
            If Entry = vbNullString Then
                Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                    "Blank entry in " & source
            ElseIf Not IsNumber(Entry) Then
                Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                    "Invalid number '" & Entry & "' in " & source
            End If
            EntryCount = EntryCount + 1
            values(EntryCount) = ToDouble(Entry, 0#)
        Next EntryIndex

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the number of values
        ParseNumberList = EntryCount

End Function

Public Function InNumberList(ByVal x As Double, ByRef values() As Double, ByVal n As Long) As Boolean

'
'-------------------------------------------------------------------------------
'                      TEST WHETHER A NUMBER IS IN A LIST
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when x is within 0.000001 of one of the first n values.
'
' WHY THIS EXISTS
'   Callers test a value against a list read by ParseNumberList.
'
' INPUTS
'   x
'     Number to look for
'
'   values
'     List indexed from 1
'
'   n
'     Number of values to test
'
' RETURNS
'   True when a value matches.
'
' BEHAVIOR
'   Walks values 1 to n and stops at the first one whose absolute difference with x is
'   below 0.000001.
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
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Util.InNumberList"

    Dim ValueIndex              As Long 'Value being tested

'-------------------------------------------------------------------------------
' SEARCH
'-------------------------------------------------------------------------------
    'Assume no match
        InNumberList = False
    'Stop at the first value within the tolerance
        For ValueIndex = 1 To n
            If Abs(values(ValueIndex) - x) < 0.000001 Then
                InNumberList = True
                Exit Function
            End If
        Next ValueIndex

End Function

'
'-------------------------------------------------------------------------------
'
'           SORTING OF BUCKET LABELS (NUMERIC WHEN BOTH ARE NUMBERS)
'
'-------------------------------------------------------------------------------
'

Public Function BucketLess(ByVal a As String, ByVal b As String) As Boolean

'
'-------------------------------------------------------------------------------
'                           COMPARE TWO BUCKET LABELS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when label a sorts before label b.
'
' WHY THIS EXISTS
'   Numbered buckets must sort by value (2 before 10), a bucket whose label is a number
'   followed by letters right after its number (3, 3A, 3B, 4), other labels by text.
'
' INPUTS
'   a, b
'     The labels to compare
'
' RETURNS
'   True when a sorts before b.
'
' BEHAVIOR
'   Compares the leading numbers when both labels start with a digit, and the text when
'   those numbers are equal or a label starts with another character.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   LeadingDigitCount
'
' NOTES
'   The order is total, so SortLabels gives one result whatever the order of its input.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-12
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Util.BucketLess"

    Dim DigitsA                 As Long     'Number of leading digits of a
    Dim DigitsB                 As Long     'Number of leading digits of b
    Dim NumberA                 As Double   'Leading number of a
    Dim NumberB                 As Double   'Leading number of b

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Compare as text unless both labels start with a number
        BucketLess = (a < b)
        DigitsA = LeadingDigitCount(a)
        DigitsB = LeadingDigitCount(b)
    'Compare the leading numbers when they differ
        If DigitsA > 0 And DigitsB > 0 Then
            NumberA = CDbl(Left$(a, DigitsA))
            NumberB = CDbl(Left$(b, DigitsB))
            If NumberA <> NumberB Then BucketLess = (NumberA < NumberB)
        End If

End Function

Private Function LeadingDigitCount(ByVal label As String) As Long

'
'-------------------------------------------------------------------------------
'                      COUNT THE LEADING DIGITS OF A LABEL
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of digits a label starts with.
'
' WHY THIS EXISTS
'   BucketLess compares bucket labels by their leading number.
'
' INPUTS
'   label
'     The label to read
'
' RETURNS
'   The number of leading digits, 0 when the label starts with another character or is
'   empty.
'
' BEHAVIOR
'   Counts the characters 0 to 9 from the first one up to the first other character.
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
'   2026-12-12
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Count the leading digits
        LeadingDigitCount = 0
        Do While LeadingDigitCount < Len(label)
            If Not (Mid$(label, LeadingDigitCount + 1, 1) Like "#") Then Exit Do
            LeadingDigitCount = LeadingDigitCount + 1
        Loop

End Function

Public Sub SortLabels(ByRef labels() As String, ByVal n As Long)

'
'-------------------------------------------------------------------------------
'                              SORT BUCKET LABELS
'-------------------------------------------------------------------------------
' PURPOSE
'   Sorts the first n labels in place, in ascending order of BucketLess.
'
' WHY THIS EXISTS
'   Bucket labels are listed in a stable, numeric-aware order.
'
' INPUTS
'   labels
'     Labels indexed from 1
'
'   n
'     Number of labels to sort
'
' RETURNS
'   Nothing. The array is sorted in place.
'
' BEHAVIOR
'   Insertion sort: each label moves left past the labels that sort after it.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   BucketLess
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Util.SortLabels"

    Dim OuterIndex              As Long     'Label being inserted
    Dim InnerIndex              As Long     'Position being compared
    Dim HeldLabel               As String   'Label being inserted

'-------------------------------------------------------------------------------
' SORT
'-------------------------------------------------------------------------------
    'Insert each label into the sorted part before it
        For OuterIndex = 2 To n
            HeldLabel = labels(OuterIndex)
            InnerIndex = OuterIndex - 1
            Do While InnerIndex >= 1
                If Not BucketLess(HeldLabel, labels(InnerIndex)) Then Exit Do
                labels(InnerIndex + 1) = labels(InnerIndex)
                InnerIndex = InnerIndex - 1
            Loop
            labels(InnerIndex + 1) = HeldLabel
        Next OuterIndex

End Sub

'
'-------------------------------------------------------------------------------
'
'                                   CAPTIONS
'
'-------------------------------------------------------------------------------
'

Public Function HeaderCaption(ByVal value As Variant) As Variant

'
'-------------------------------------------------------------------------------
'                            RETURN A HEADER CAPTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the caption displayed for a column key.
'
' WHY THIS EXISTS
'   Only displayed column captions change; engine keys and positions stay fixed.
'
' INPUTS
'   value
'     Column key
'
' RETURNS
'   The caption for a known key, the value itself for any other.
'
' BEHAVIOR
'   Maps the keys RiskClass, SubType, OptionMaturity, UnderlyingMaturity, CreditQuality,
'   MarketValue, GrossNotional, CVR_Up, CVR_Down, RefReportingCcy, NetLong, NetShort,
'   WeightedLong, WeightedShort, RiskFactors, AltSbUsed and AbsDiff to their captions.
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
' Author: Daniele Penza
' Updated: 2026-12-24
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Translate the key into its caption
        Select Case CStr(value)
            Case "RiskClass"
                HeaderCaption = "Risk class"
            Case "SubType"
                HeaderCaption = "Sub-type"
            Case "OptionMaturity"
                HeaderCaption = "Option maturity (years)"
            Case "UnderlyingMaturity"
                HeaderCaption = "Underlying maturity at expiry (years)"
            Case "CreditQuality"
                HeaderCaption = "Credit quality"
            Case "MarketValue"
                HeaderCaption = "Market value"
            Case "RiskWeight"
                HeaderCaption = "Risk weight"
            Case "GrossNotional"
                HeaderCaption = "Gross notional"
            Case "CVR_Up"
                HeaderCaption = "CVR up"
            Case "CVR_Down"
                HeaderCaption = "CVR down"
            Case "RefReportingCcy"
                HeaderCaption = "References reporting ccy"
            Case "NetLong"
                HeaderCaption = "Net long"
            Case "NetShort"
                HeaderCaption = "Net short"
            Case "WeightedLong"
                HeaderCaption = "Weighted long"
            Case "WeightedShort"
                HeaderCaption = "Weighted short"
            Case "RiskFactors"
                HeaderCaption = "Risk factors"
            Case "AltSbUsed"
                HeaderCaption = "Alternative Sb used"
            Case "AbsDiff"
                HeaderCaption = "Absolute difference"
            Case Else
                HeaderCaption = value
        End Select

End Function

'
'-------------------------------------------------------------------------------
'
'                                    RUN LOG
'
'-------------------------------------------------------------------------------
'

Public Sub ResetLog()

'
'-------------------------------------------------------------------------------
'                               RESET THE RUN LOG
'-------------------------------------------------------------------------------
' PURPOSE
'   Empties the lines of the log kept in memory and resets the counters.
'
' WHY THIS EXISTS
'   Each run starts with an empty log, zero errors and warnings and no rejected row.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sizes the lines for the first block, without a line, and sets the error and
'   warning counters and the count of rejected rows to 0. The Log sheet is not
'   touched: CORE_Output.WriteLog clears it and writes the lines when the run ends
'   (#475).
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
'   2026-12-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RESET STATE
'-------------------------------------------------------------------------------
    'Size the lines for the first block and reset the counters
        mLogCapacity = LOG_FIRST_LINES
        ReDim mLogLines(1 To LOG_FIELDS, 1 To mLogCapacity)
        mLogCount = 0
        mErrorCount = 0
        mWarningCount = 0
        mRejectedRowCount = 0

End Sub

Public Sub LogMessage( _
    ByVal level As String, _
    ByVal source As String, _
    ByVal message As String, _
    Optional ByVal findingRow As Variant, _
    Optional ByVal findingReference As Variant, _
    Optional ByVal findingCode As Variant, _
    Optional ByVal findingField As Variant)
'
'-------------------------------------------------------------------------------
'                                KEEP A LOG LINE
'-------------------------------------------------------------------------------
' PURPOSE
'   Adds one line to the log kept in memory and counts it as an error or a warning.
'
' WHY THIS EXISTS
'   findingRow and findingReference name the finding's row and its ID or key (#350);
'   findingCode and findingField give a stable code and the input column, as the findings of
'   the reference template do (#346). They are Variants because LibreOffice does not give an omitted typed argument its
'   default. The line stays in memory, so that the calculation modules log without
'   reaching a worksheet (#475).
'
' INPUTS
'   level
'     ERROR or WARN; other levels are kept without a count
'
'   source
'     Origin of the message, for example a sheet name or "In_Delta row 7"
'
'   message
'     Message text
'
'   findingRow
'     Optional sheet row of the finding
'
'   findingReference
'     Optional ID or key of the finding
'
'   findingCode
'     Optional code of the finding, ORIGIN-WHAT such as SBM-GIRR-TENOR; the part before the
'     first hyphen is kept as the origin
'
'   findingField
'     Optional input column of the finding, as its code, for example OptionMaturity; it is
'     kept as the caption the sheet shows (HeaderCaption), for example Option maturity
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - reads the optional arguments; when no row is given and the source ends in "
'       row N" (for example "In_Delta row 7"), takes N as the row and, when no reference
'       is given, keeps the name of the sheet before " row ": the ID of the line is
'       in the first column of that row, and CORE_Output.WriteLog reads it there
'     - makes room for the line: the first block of lines, then twice as many each
'       time
'     - keeps the line with AddLogLine: level, source, message, row, reference, code,
'       field, origin and that sheet name, with no link
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   AddLogLine
'
' NOTES
'   Text after " row " that is not numeric leaves the row empty.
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
    Const PROC_NAME             As String = "CORE_Util.LogMessage"

    Dim MarkerPosition          As Long     'Position of " row " in the source, 0 when absent
    Dim SheetRow                As Long     'Sheet row of the finding, 0 when none
    Dim ReferenceText           As String   'ID or key of the finding
    Dim CodeText                As String   'Code of the finding
    Dim FieldText               As String   'Input column of the finding
    Dim LookupSheet             As String   'Sheet whose first column holds the ID of the row, blank for none

'-------------------------------------------------------------------------------
' PREPARE
'-------------------------------------------------------------------------------
    'Read the optional row, reference, code and field
        If Not IsMissing(findingRow) Then SheetRow = CLng(findingRow)
        If Not IsMissing(findingReference) Then ReferenceText = CStr(findingReference)
        If Not IsMissing(findingCode) Then CodeText = CStr(findingCode)
        If Not IsMissing(findingField) Then FieldText = CStr(findingField)

'-------------------------------------------------------------------------------
' DERIVE ROW
'-------------------------------------------------------------------------------
    'Without a row, read it from a source that ends in " row N"; without a reference, keep the
    'sheet named before " row ", whose first column holds the ID of that row
        If SheetRow = 0 Then
            MarkerPosition = InStr(1, source, " row ", BINARY_COMPARE)
            If MarkerPosition > 0 Then
                If IsNumeric(Mid$(source, MarkerPosition + 5)) Then
                    SheetRow = CLng(Mid$(source, MarkerPosition + 5))
                    If ReferenceText = vbNullString Then LookupSheet = Left$(source, MarkerPosition - 1)
                End If
            End If
        End If

'-------------------------------------------------------------------------------
' KEEP LINE
'-------------------------------------------------------------------------------
    'Keep the line, with the origin of its code and no link
        AddLogLine level, source, message, SheetRow, ReferenceText, CodeText, FieldText, vbNullString, _
            LookupSheet, vbNullString

End Sub

Public Sub KeepLogLine( _
    ByVal level As String, _
    ByVal source As String, _
    ByVal message As String, _
    ByVal findingRow As Long, _
    ByVal findingReference As String, _
    ByVal findingCode As String, _
    ByVal findingField As String, _
    ByVal findingOrigin As String, _
    ByVal findingLink As String)
'
'-------------------------------------------------------------------------------
'                           KEEP A LOG LINE AS GIVEN
'-------------------------------------------------------------------------------
' PURPOSE
'   Adds one line to the log kept in memory with every field given, and counts it as
'   an error or a warning.
'
' WHY THIS EXISTS
'   The validation of the staged rows (#527) logs the findings of the checks of the
'   CSV format, whose code is a value of the reader, on a staged cell, with the origin
'   IMPORT and a link to the cell. LogMessage derives its fields and takes a literal
'   code, which the check of the contracts reads; the codes logged here are those of
'   docs/csv/contract.json.
'
' INPUTS
'   level
'     ERROR or WARN; other levels are kept without a count
'
'   source
'     Origin of the message, for example "Import_Delta row 12"
'
'   message
'     Message text
'
'   findingRow
'     Sheet row of the finding, 0 for none
'
'   findingReference
'     ID or key of the finding, blank for none
'
'   findingCode
'     Code of the finding
'
'   findingField
'     Column of the finding, as its code; kept as the caption the sheet shows
'
'   findingOrigin
'     Origin shown on the Log; blank for the part of the code before its first hyphen
'
'   findingLink
'     Cell the line points to, as 'Sheet'!A1; blank for none
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Keeps the line with AddLogLine, without a sheet to look an ID up in.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   AddLogLine
'
' NOTES
'   None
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
    Const PROC_NAME             As String = "CORE_Util.KeepLogLine"

'-------------------------------------------------------------------------------
' KEEP LINE
'-------------------------------------------------------------------------------
    'Keep the line as given
        AddLogLine level, source, message, findingRow, findingReference, findingCode, findingField, _
            findingOrigin, vbNullString, findingLink

End Sub

Public Sub RewriteLogLine( _
    ByVal lineIndex As Long, _
    ByVal source As String, _
    ByVal message As String, _
    ByVal findingRow As Long, _
    ByVal findingReference As String, _
    ByVal findingOrigin As String, _
    ByVal findingLink As String)
'
'-------------------------------------------------------------------------------
'                        REWRITE WHERE A LOG LINE POINTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Changes the place a line of the log kept in memory names: its source, message,
'   row, reference, origin and link. The level, the code and the field stay.
'
' WHY THIS EXISTS
'   The validation of the staged rows (#527) runs the rules of the run on the staged
'   rows, which log as if the rows were on the input sheet: their lines are moved to
'   the staged cell, with the origin IMPORT.
'
' INPUTS
'   lineIndex
'     Line, from 1 to LogLineCount
'
'   source
'     New source, for example "Import_Delta row 12"
'
'   message
'     New message text
'
'   findingRow
'     New sheet row, 0 for none
'
'   findingReference
'     New ID or key, blank for none
'
'   findingOrigin
'     New origin
'
'   findingLink
'     Cell the line points to, as 'Sheet'!A1; blank for none
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes the six fields and forgets the sheet the ID of the row was to be read from;
'   a line outside the log is left alone. The counters do not change.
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
'   2026-12-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Util.RewriteLogLine"

'-------------------------------------------------------------------------------
' REWRITE LINE
'-------------------------------------------------------------------------------
    'Leave a line outside the log alone
        If lineIndex < 1 Or lineIndex > mLogCount Then Exit Sub
    'Write the new place of the line
        mLogLines(2, lineIndex) = source
        mLogLines(3, lineIndex) = message
        mLogLines(4, lineIndex) = findingRow
        mLogLines(5, lineIndex) = findingReference
        mLogLines(8, lineIndex) = findingOrigin
        mLogLines(9, lineIndex) = vbNullString
        mLogLines(11, lineIndex) = findingLink

End Sub

Private Sub AddLogLine( _
    ByVal level As String, _
    ByVal source As String, _
    ByVal message As String, _
    ByVal sheetRow As Long, _
    ByVal referenceText As String, _
    ByVal codeText As String, _
    ByVal fieldText As String, _
    ByVal originText As String, _
    ByVal lookupSheet As String, _
    ByVal linkText As String)
'
'-------------------------------------------------------------------------------
'                                ADD A LOG LINE
'-------------------------------------------------------------------------------
' PURPOSE
'   Appends one line to the log kept in memory and counts it as an error or a warning.
'
' WHY THIS EXISTS
'   LogMessage and KeepLogLine keep their lines the same way.
'
' INPUTS
'   level, source, message
'     Level, origin of the message and its text
'
'   sheetRow
'     Sheet row of the finding, 0 for none
'
'   referenceText
'     ID or key of the finding, blank for none
'
'   codeText
'     Code of the finding, blank for none
'
'   fieldText
'     Column of the finding as its code, blank for none
'
'   originText
'     Origin shown on the Log; blank for the part of the code before its first hyphen
'
'   lookupSheet
'     Sheet whose first column holds the ID of the row, blank for none
'
'   linkText
'     Cell the line points to, blank for none
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - makes room for the line: the first block of lines, then twice as many each
'       time
'     - keeps level, source, message, row, reference, code, the field as its caption
'       (HeaderCaption), the origin, the lookup sheet, the field as given and the link
'     - adds 1 to the error or the warning counter
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   HeaderCaption
'
' NOTES
'   None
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
    Const PROC_NAME             As String = "CORE_Util.AddLogLine"

'-------------------------------------------------------------------------------
' KEEP LINE
'-------------------------------------------------------------------------------
    'Make room for the line: the first block, then twice as many lines each time
        If mLogCapacity = 0 Then
            mLogCapacity = LOG_FIRST_LINES
            ReDim mLogLines(1 To LOG_FIELDS, 1 To mLogCapacity)
        ElseIf mLogCount = mLogCapacity Then
            mLogCapacity = 2 * mLogCapacity
            ReDim Preserve mLogLines(1 To LOG_FIELDS, 1 To mLogCapacity)
        End If
    'Keep the level, source, message, row and reference
        mLogCount = mLogCount + 1
        mLogLines(1, mLogCount) = level
        mLogLines(2, mLogCount) = source
        mLogLines(3, mLogCount) = message
        mLogLines(4, mLogCount) = sheetRow
        mLogLines(5, mLogCount) = referenceText
    'Keep the code, the field as its caption and the origin: the one given, or the part of the code
    'before its first hyphen
        mLogLines(6, mLogCount) = codeText
        mLogLines(7, mLogCount) = vbNullString
        mLogLines(8, mLogCount) = originText
        If fieldText <> vbNullString Then mLogLines(7, mLogCount) = HeaderCaption(fieldText)
        If originText = vbNullString And codeText <> vbNullString Then mLogLines(8, mLogCount) = Split(codeText, "-")(0)
    'Keep the sheet that holds the ID of the row, the field as given and the link
        mLogLines(9, mLogCount) = lookupSheet
        mLogLines(10, mLogCount) = fieldText
        mLogLines(11, mLogCount) = linkText

'-------------------------------------------------------------------------------
' COUNT LINE
'-------------------------------------------------------------------------------
    'Count the line as an error or a warning
        If level = "ERROR" Then mErrorCount = mErrorCount + 1
        If level = "WARN" Then mWarningCount = mWarningCount + 1

End Sub

Public Function LogLineCount() As Long

'
'-------------------------------------------------------------------------------
'                        RETURN THE NUMBER OF LOG LINES
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of lines of the log kept in memory.
'
' WHY THIS EXISTS
'   The lines stay private to the module; CORE_Output.WriteLog reads them here to
'   write the Log sheet (#475).
'
' INPUTS
'   None
'
' RETURNS
'   The number of lines since the last ResetLog, or 0 when there is none.
'
' BEHAVIOR
'   Returns mLogCount.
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
'   2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the number of lines
        LogLineCount = mLogCount

End Function

Public Function LogLineField(ByVal lineIndex As Long, ByVal fieldIndex As Long) As Variant

'
'-------------------------------------------------------------------------------
'                         RETURN A FIELD OF A LOG LINE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns one field of a line of the log kept in memory.
'
' WHY THIS EXISTS
'   The lines stay private to the module; CORE_Output.WriteLog reads them here to
'   write the Log sheet (#475).
'
' INPUTS
'   lineIndex
'     Line, from 1 to LogLineCount, in the order the lines were logged
'
'   fieldIndex
'     Field: 1 level, 2 source, 3 message, 4 row (0 for none), 5 reference, 6 code, 7
'     field caption, 8 origin, as the columns of the Log; 9 the sheet whose first
'     column holds the ID of the row, for a line without a reference that names a
'     row, blank otherwise; 10 the field as it was given, before its caption; 11 the
'     cell the line points to, blank for none
'
' RETURNS
'   The field; a blank text for a field the line does not have, and Empty for a line
'   or a field outside those bounds.
'
' BEHAVIOR
'   Returns the field of the line when both indexes are within their bounds.
'
' ERROR POLICY
'   None; a line or a field that does not exist gives Empty.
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
'   2026-12-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the field of a line that exists; Empty otherwise
        If lineIndex >= 1 And lineIndex <= mLogCount And fieldIndex >= 1 And fieldIndex <= LOG_FIELDS Then
            LogLineField = mLogLines(fieldIndex, lineIndex)
        End If

End Function

Public Function RowId(ByVal value As Variant) As String

'
'-------------------------------------------------------------------------------
'                         RETURN THE ID OF AN INPUT ROW
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the ID of an input row as the Log shows it: the value of the first cell of
'   the row as trimmed text, blank when the cell is blank.
'
' WHY THIS EXISTS
'   A calculation module that works on the rows as an array names each finding by
'   the ID of its row (findingReference of LogMessage), with the text the Log showed
'   when the ID was read from the sheet (#475).
'
' INPUTS
'   value
'     Value of the first cell of the row
'
' RETURNS
'   The trimmed text of the value, or an empty string for a blank value or one that
'   has no text.
'
' BEHAVIOR
'   Returns Trim$(CStr(value)) when the value is not blank.
'
' ERROR POLICY
'   Errors are ignored (On Error Resume Next): a value without a text gives an empty
'   string.
'
' DEPENDENCIES
'   IsBlank
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the trimmed text of a value that is not blank, ignoring errors
        On Error Resume Next
        If Not IsBlank(value) Then RowId = Trim$(CStr(value))
        On Error GoTo 0

End Function

Public Function LogErrorCount() As Long

'
'-------------------------------------------------------------------------------
'                            RETURN THE ERROR COUNT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of ERROR lines logged in the current run.
'
' WHY THIS EXISTS
'   The total stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The count since the last ResetLog.
'
' BEHAVIOR
'   Returns mErrorCount.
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
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the error count
        LogErrorCount = mErrorCount

End Function

Public Function LogWarningCount() As Long

'
'-------------------------------------------------------------------------------
'                           RETURN THE WARNING COUNT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of WARN lines logged in the current run.
'
' WHY THIS EXISTS
'   The total stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The count since the last ResetLog.
'
' BEHAVIOR
'   Returns mWarningCount.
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
'   2026-11-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the warning count
        LogWarningCount = mWarningCount

End Function

Public Sub CountRejectedRows(ByVal rowCount As Long)

'
'-------------------------------------------------------------------------------
'                         COUNT THE REJECTED INPUT ROWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Adds rowCount input rows to the rows the loaders rejected in the current run.
'
' WHY THIS EXISTS
'   A rejected row leaves its exposure out of the capital requirement, so the run
'   reports how many rows it left out and marks its results incomplete (#640). The
'   ERROR lines of the log cannot give that number: one row can log several errors,
'   and some errors do not reject a row.
'
' INPUTS
'   rowCount
'     The number of input rows rejected; 0 or less adds nothing.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Adds rowCount to mRejectedRowCount when it is positive.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   The loaders of CORE_SBM, CORE_DRC and CORE_RRAO call it where they leave a row
'   out of the run, once per row; a rule that drops a group of rows that were kept
'   until then calls it once with the size of the group.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' COUNT THE ROWS
'-------------------------------------------------------------------------------
    'Add the rejected rows to the count of the run
        If rowCount > 0 Then mRejectedRowCount = mRejectedRowCount + rowCount

End Sub

Public Function RejectedRowCount() As Long

'
'-------------------------------------------------------------------------------
'                       RETURN THE COUNT OF REJECTED ROWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of input rows the loaders rejected in the current run.
'
' WHY THIS EXISTS
'   The count stays private to the module; the outputs read it here to mark the
'   results complete or incomplete (#640).
'
' INPUTS
'   None
'
' RETURNS
'   The count since the last ResetLog; 0 when no row was rejected.
'
' BEHAVIOR
'   Returns mRejectedRowCount.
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
'   2026-12-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the count of rejected rows
        RejectedRowCount = mRejectedRowCount

End Function
