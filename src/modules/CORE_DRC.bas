Attribute VB_Name = "CORE_DRC"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: CORE_DRC
'-------------------------------------------------------------------------------
' PURPOSE
'   Calculates the default risk capital (DRC) for non-securitizations: gross
'   jump-to-default, maturity scaling, obligor netting by seniority, hedge benefit
'   ratio and the risk-weighted bucket charge, summed over the buckets. Calculates
'   the DRC of the securitizations not in the ACTP and of the ACTP the same way, with
'   their own netting groups, weights and buckets (#540).
'
' WHY THIS EXISTS
'   The DRC is a capital component of its own, next to the sensitivities-based
'   method and the residual risk add-on, so it has its own engine module.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Works on the rows of In_DRC and In_DRC_SEC that the caller passes, logs the rows it
'   rejects and keeps the totals, the obligor or group rows and the bucket rows of the
'   last run.
'
' ERROR POLICY
'   Invalid rows are logged as ERROR, skipped and counted as rejected. An obligor or
'   a securitization split across buckets is logged as ERROR and its positions are
'   skipped and counted as rejected; an obligor with several credit qualities takes
'   the worst and is logged as WARN.
'
' DEPENDENCIES
'   CORE_Config, CORE_Util, CORE_Params (the parameters must be loaded).
'
' NOTES
'   Reference: CRR Articles 325w-325y; for the securitizations, Articles 325z-325ad.
'
'   The module also runs in LibreOffice Calc with VBA support for the automated
'   tests. It needs no references beyond the defaults.
'
'   The module does not reach a worksheet (#475): the caller reads the rows with
'   CORE_Input.ReadInputRows and passes them to RunDRC and RunDrcSec, and
'   CORE_Output.WriteDrcOutput and WriteDrcSecOutput write Out_DRC and Out_DRC_SEC from
'   the rows the module keeps.
'
' PUBLIC SURFACE
'   RunDRC, which with validateOnly stops after the validation (#346); DrcTotal;
'   DrcObligorRows; DrcBucketRows; DRC_INPUT_COLUMNS, DRC_OBLIGOR_COLUMNS and
'   DRC_BUCKET_COLUMNS. RunDrcSec, DrcSecTotal, DrcSecGroupRows, DrcSecBucketRows;
'   DRC_SEC_NCTP, DRC_SEC_CTP, DRC_SEC_INPUT_COLUMNS, DRC_SEC_GROUP_COLUMNS and
'   DRC_SEC_BUCKET_COLUMNS.
'
' STATE OWNERSHIP
'   Owns the totals, the obligor and group rows and the bucket rows of the last run.
'   Logs rejected rows.
'
' UPDATED
'   2026-12-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PUBLIC CONSTANTS
'-------------------------------------------------------------------------------
    Public Const DRC_INPUT_COLUMNS      As Long = 9                 'Columns of In_DRC the calculation reads, from the ID to the LGD
    Public Const DRC_OBLIGOR_COLUMNS    As Long = 6                 'Obligor row: obligor, bucket, credit quality, RW, net long, net short
    Public Const DRC_BUCKET_COLUMNS     As Long = 7                 'Bucket row: bucket, net long and short, HBR, weighted long and short, DRC
    Public Const DRC_SEC_INPUT_COLUMNS  As Long = 11                'Columns of In_DRC_SEC the calculation reads, from the ID to the cash flag
    Public Const DRC_SEC_GROUP_COLUMNS  As Long = 10                'Group row: portfolio, pool, tranche, product, bucket, RW, net long and short, weighted, capped
    Public Const DRC_SEC_BUCKET_COLUMNS As Long = 8                 'Bucket row: portfolio, bucket, net long and short, WtS, weighted long and short, DRC
    Public Const DRC_SEC_NCTP           As String = "DRC_SEC_NCTP"  'Securitizations not in the ACTP, for DrcSecTotal
    Public Const DRC_SEC_CTP            As String = "DRC_SEC_CTP"   'The ACTP, for DrcSecTotal

'-------------------------------------------------------------------------------
' PRIVATE STATE
'-------------------------------------------------------------------------------
    Private mTotal              As Double   'DRC of the last run
    Private mObligorRows()      As Variant  'Obligor rows of the last run (1 To mObligorCount, 1 To DRC_OBLIGOR_COLUMNS)
    Private mObligorCount       As Long     'Number of obligor rows
    Private mBucketRows()       As Variant  'Bucket rows of the last run (1 To mBucketCount, 1 To DRC_BUCKET_COLUMNS)
    Private mBucketCount        As Long     'Number of bucket rows
    Private mSecNctpTotal       As Double   'DRC of the securitizations not in the ACTP of the last run
    Private mSecCtpTotal        As Double   'DRC of the ACTP of the last run
    Private mSecGroupRows()     As Variant  'Group rows of the last run (1 To mSecGroupCount, 1 To DRC_SEC_GROUP_COLUMNS)
    Private mSecGroupCount      As Long     'Number of group rows
    Private mSecBucketRows()    As Variant  'Securitization bucket rows (1 To mSecBucketCount, 1 To DRC_SEC_BUCKET_COLUMNS)
    Private mSecBucketCount     As Long     'Number of securitization bucket rows

Public Function DrcTotal() As Double

'
'-------------------------------------------------------------------------------
'                           RETURN THE LAST DRC TOTAL
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the DRC total of the last RunDRC call.
'
' WHY THIS EXISTS
'   The total stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The total, or 0 when RunDRC has not run.
'
' BEHAVIOR
'   Returns the module's total.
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
    'Return the total of the last run
        DrcTotal = mTotal

End Function

Public Function DrcObligorRows(ByRef rowCount As Long) As Variant

'
'-------------------------------------------------------------------------------
'                         RETURN THE LAST OBLIGOR ROWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the obligor rows of the last RunDRC call, for the obligor table of
'   Out_DRC.
'
' WHY THIS EXISTS
'   RunDRC does not reach a worksheet (#475); the output layer reads the rows here
'   and writes them.
'
' INPUTS
'   rowCount
'     Receives the number of obligor rows
'
' RETURNS
'   An array (1 To rowCount, 1 To DRC_OBLIGOR_COLUMNS) of the obligor, its bucket,
'   its credit quality, its risk weight, its net long and its net short. Empty when
'   there is no row.
'
' BEHAVIOR
'   Returns the rows the module keeps. There is none before the first run, after a
'   call with validateOnly and when no position is valid.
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
    'Return the count and, when there are rows, the rows
        rowCount = mObligorCount
        If mObligorCount > 0 Then DrcObligorRows = mObligorRows

End Function

Public Function DrcBucketRows(ByRef rowCount As Long) As Variant

'
'-------------------------------------------------------------------------------
'                          RETURN THE LAST BUCKET ROWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the bucket rows of the last RunDRC call, for the bucket table of
'   Out_DRC.
'
' WHY THIS EXISTS
'   RunDRC does not reach a worksheet (#475); the output layer reads the rows here
'   and writes them.
'
' INPUTS
'   rowCount
'     Receives the number of bucket rows
'
' RETURNS
'   An array (1 To rowCount, 1 To DRC_BUCKET_COLUMNS) of the bucket, its net long,
'   its net short, its hedge benefit ratio, its risk-weighted long, its
'   risk-weighted short and its charge. Empty when there is no row.
'
' BEHAVIOR
'   Returns the rows the module keeps, one per bucket of the parameters. There is
'   none before the first run and after a call with validateOnly.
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
    'Return the count and, when there are rows, the rows
        rowCount = mBucketCount
        If mBucketCount > 0 Then DrcBucketRows = mBucketRows

End Function

Public Sub RunDRC( _
    ByRef inputRows As Variant, _
    ByVal rowCount As Long, _
    Optional ByVal validateOnly As Variant)
'
'-------------------------------------------------------------------------------
'                               CALCULATE THE DRC
'-------------------------------------------------------------------------------
' PURPOSE
'   Calculates the DRC of the positions of In_DRC, keeps the obligor and bucket rows
'   that Out_DRC shows and stores the total.
'
' WHY THIS EXISTS
'   The run needs the charge for the capital total, and a position that cannot be
'   used must show in the Log and not stop the run.
'
' INPUTS
'   inputRows
'     Rows of In_DRC as CORE_Input.ReadInputRows returns them: an array (1 To
'     rowCount, 1 To DRC_INPUT_COLUMNS) of the ID, the obligor, the bucket, the credit
'     quality, the seniority, the notional, the market value, the maturity and the
'     LGD of each row; it is not read when rowCount is 0
'
'   rowCount
'     Number of rows
'
'   validateOnly
'     Optional; True stops after the positions are validated and grouped by obligor, so
'     that every finding is logged and nothing is calculated or kept (#346). A
'     Variant, because LibreOffice does not give an omitted typed argument its default.
'
' RETURNS
'   Nothing. The total is read with DrcTotal, the rows with DrcObligorRows and
'   DrcBucketRows.
'
' BEHAVIOR
'   In order:
'     - validates each position and computes its gross jump-to-default scaled by
'       maturity (CRR Articles 325w and 325x(2)-(4))
'     - groups the positions by obligor: one bucket each (CRR Article 325y(3)), the
'       worst credit quality when positions differ (a reading of Article 325y(1); #142)
'     - nets long and short per obligor by seniority (CRR Article 325x(1))
'     - sums the obligors into buckets, applies the hedge benefit ratio and adds the
'       bucket charges (CRR Article 325y(3)-(5))
'     - keeps one row per obligor and one row per bucket, with its charge, for the
'       output layer
'   A finding of a row names the sheet row, the first data row for row 1, and the ID
'   of the row.
'
' ERROR POLICY
'   Does not raise for a bad row: it is logged as ERROR and counted with
'   CountRejectedRows, and so are the positions of an obligor split across buckets
'   (#640). Errors from the callees are not handled here.
'
' DEPENDENCIES
'   CORE_Util (LogMessage, RowId, CountRejectedRows and the conversions), CORE_Params
'   (the Drc* accessors), MaxL.
'
' NOTES
'   The parameters must be loaded before the call. The procedure does not reach a
'   worksheet (#475).
'
'   Ranks run from the most junior (1) to the most senior; unused shorts carry
'   upward.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_DRC.RunDRC"

    'Input rows
    Dim RowIndex                As Long          'Sheet row of the row being read
    Dim Source                  As String        'Row reference for the Log
    Dim Reference               As String        'ID of the row for the Log
    Dim RowIsValid              As Boolean       'True while the row is usable
    Dim Found                   As Boolean       'True when a lookup found its key
    Dim PositionCount           As Long          'Rows, then valid positions
    Dim Index                   As Long          'Loop counter; in the validation, row of inputRows being read
    Dim KeptCount               As Long          'Positions or obligors kept
    Dim ObligorIndex            As Long          'Obligor being read
    Dim ObligorCount            As Long          'Number of obligors
    Dim RankIndex               As Long          'Seniority rank being read
    Dim MaxRank                 As Long          'Highest seniority rank
    Dim Obligor                 As String        'Obligor of the row
    Dim Bucket                  As String        'Bucket of the row
    Dim Quality                 As String        'Credit quality of the row
    Dim Seniority               As String        'Seniority of the row
    Dim Notional                As Double        'Signed notional
    Dim MarketValue             As Double        'Signed market value
    Dim Maturity                As Double        'Maturity in years
    Dim Lgd                     As Double        'Loss given default
    Dim Jtd                     As Double        'Jump-to-default amount
    Dim MaturityWeight          As Double        'Maturity scaling factor

    'Positions after validation
    Dim PosObligor()            As String        'Obligor of each position
    Dim PosBucket()             As String        'Bucket of each position
    Dim PosQuality()            As String        'Credit quality of each position
    Dim PosRank()               As Long          'Seniority rank of each position
    Dim PosJtd()                As Double        'Scaled jump-to-default of each position

    'Obligors
    Dim ObligorName()           As String        'Obligor name
    Dim ObligorBucket()         As String        'Bucket of the obligor
    Dim ObligorQuality()        As String        'Worst credit quality of the obligor
    Dim ObligorRW()             As Double        'Risk weight of the obligor
    Dim ObligorLong()           As Double        'Net long jump-to-default
    Dim ObligorShort()          As Double        'Net short jump-to-default
    Dim ObligorKeys             As Collection    'Index of the obligors by name
    Dim ObligorSplit()          As Boolean       'True when positions sit in several buckets
    Dim ObligorMixed()          As Boolean       'True when credit qualities differ
    Dim ObligorPositions()      As Long          'Positions kept for the obligor
    Dim LongByRank()            As Double        'Longs of one obligor by rank
    Dim ShortByRank()           As Double        'Shorts of one obligor by rank
    Dim Carry                   As Double        'Shorts carried up the ranks
    Dim Offset                  As Double        'Long offset by the carried shorts

    'Buckets
    Dim BucketCount             As Long          'Number of buckets
    Dim BucketLong()            As Double        'Net long of each bucket
    Dim BucketShort()           As Double        'Net short of each bucket
    Dim BucketWeightedLong()    As Double        'Risk-weighted long of each bucket
    Dim BucketWeightedShort()   As Double        'Risk-weighted short of each bucket
    Dim Hbr                     As Double        'Hedge benefit ratio
    Dim BucketCharge            As Double        'Charge of one bucket

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the total at zero and drop the rows of an earlier run
        mTotal = 0#
        mObligorCount = 0
        mBucketCount = 0
    'Read the highest seniority rank
        MaxRank = DrcMaxRank()

'-------------------------------------------------------------------------------
' SIZE THE POSITIONS
'-------------------------------------------------------------------------------
    'Size the position arrays for every row
        PositionCount = rowCount
        ReDim PosObligor(1 To MaxL(PositionCount, 1))
        ReDim PosBucket(1 To MaxL(PositionCount, 1))
        ReDim PosQuality(1 To MaxL(PositionCount, 1))
        ReDim PosRank(1 To MaxL(PositionCount, 1))
        ReDim PosJtd(1 To MaxL(PositionCount, 1))

'-------------------------------------------------------------------------------
' VALIDATE POSITIONS
'-------------------------------------------------------------------------------
    'Gross JTD per position (CRR Article 325w) and maturity scaling (CRR Article 325x(2)-(4))
        KeptCount = 0
        For Index = 1 To rowCount
            RowIndex = LAYOUT_FIRST_DATA_ROW + Index - 1
            Source = SH_IN_DRC & " row " & RowIndex
            Reference = RowId(inputRows(Index, 1))
            Obligor = ToText(inputRows(Index, 2))
            Bucket = ToText(inputRows(Index, 3))
            Quality = ToText(inputRows(Index, 4))
            Seniority = ToText(inputRows(Index, 5))
            RowIsValid = True
            If Obligor = vbNullString Then
                LogMessage "ERROR", Source, "Obligor is required; row skipped", _
                    findingReference:=Reference, findingCode:="DRC-OBLIGOR-REQUIRED", findingField:="Obligor"
                RowIsValid = False
            ElseIf Not IsValidDrcBucket(Bucket) Then
                LogMessage "ERROR", Source, "Invalid DRC bucket '" & Bucket & "'; row skipped", _
                    findingReference:=Reference, findingCode:="DRC-BUCKET-INVALID", findingField:="Bucket"
                RowIsValid = False
            ElseIf DrcSeniorityRank(Seniority) = 0 Then
                LogMessage "ERROR", Source, "Unknown seniority '" & Seniority & "'; row skipped", _
                    findingReference:=Reference, findingCode:="DRC-SENIORITY-UNKNOWN", findingField:="Seniority"
                RowIsValid = False
            ElseIf Not IsNumber(inputRows(Index, 6)) Or _
                Not IsNumber(inputRows(Index, 7)) Then
                LogMessage "ERROR", Source, "Notional and market value must be numeric; row skipped", _
                    findingReference:=Reference, findingCode:="DRC-AMOUNT-NOT-NUMERIC", _
                    findingField:=IIf(IsNumber(inputRows(Index, 6)), "MarketValue", "Notional")
                RowIsValid = False
            ElseIf Not IsBlankOrNumber(inputRows(Index, 8)) Then
                ' Blank means one year; text must not be read as zero and floored to three months
                LogMessage "ERROR", Source, "Maturity is not numeric; row skipped", _
                    findingReference:=Reference, findingCode:="DRC-MATURITY-NOT-NUMERIC", findingField:="Maturity"
                RowIsValid = False
            ElseIf Not IsBlankOrNumber(inputRows(Index, 9)) Then
                LogMessage "ERROR", Source, "LGD override is not numeric; row skipped", _
                    findingReference:=Reference, findingCode:="DRC-LGD-NOT-NUMERIC", findingField:="LGD"
                RowIsValid = False
            ElseIf Seniority = "EQUITY" And Not IsAllowedEquityMaturity(inputRows(Index, 8)) Then
                ' CRR Article 325x(4): cash equity is three months or one year, unless EQUITY_ANY_MATURITY is on
                LogMessage "ERROR", Source, "Cash equity maturity must be three months or at least one year (CRR Article 325x(4)); row skipped", _
                    findingReference:=Reference, findingCode:="DRC-EQUITY-MATURITY", findingField:="Maturity"
                RowIsValid = False
            Else
                DrcRiskWeight Quality, Found
                If Not Found Then
                    LogMessage "ERROR", Source, "Unknown credit quality '" & Quality & "'; row skipped", _
                        findingReference:=Reference, findingCode:="DRC-QUALITY-UNKNOWN", findingField:="CreditQuality"
                    RowIsValid = False
                End If
            End If
            If RowIsValid Then
                Notional = ToDouble(inputRows(Index, 6), 0#)
                MarketValue = ToDouble(inputRows(Index, 7), 0#)
                Maturity = ToDouble(inputRows(Index, 8), DrcMaxMaturity())
                If IsNumber(inputRows(Index, 9)) Then
                    Lgd = ToDouble(inputRows(Index, 9), 0#)
                Else
                    Lgd = DrcLGD(Seniority, Found)
                End If
                ' JTD = LGD x notional + P&L, with P&L = market value - notional (signed amounts)
                Jtd = Lgd * Notional + (MarketValue - Notional)
                If Notional >= 0# Then
                    Jtd = MaxD(Jtd, 0#)
                Else
                    Jtd = MinD(Jtd, 0#)
                End If
                MaturityWeight = MinD(MaxD(Maturity, DrcMinMaturity()), DrcMaxMaturity()) / DrcMaxMaturity()
                KeptCount = KeptCount + 1
                PosObligor(KeptCount) = Obligor
                PosBucket(KeptCount) = Bucket
                PosQuality(KeptCount) = Quality
                PosRank(KeptCount) = DrcSeniorityRank(Seniority)
                PosJtd(KeptCount) = Jtd * MaturityWeight
            Else
                CountRejectedRows 1
            End If
        Next Index
        PositionCount = KeptCount

'-------------------------------------------------------------------------------
' GROUP BY OBLIGOR
'-------------------------------------------------------------------------------
    'One bucket per obligor (CRR Article 325y(3)), and the worst credit quality, the one with
    'the highest risk weight, when positions differ (a reading of Article 325y(1); #142)
        Set ObligorKeys = New Collection
        ObligorCount = 0
        ReDim ObligorName(1 To MaxL(PositionCount, 1))
        ReDim ObligorBucket(1 To MaxL(PositionCount, 1))
        ReDim ObligorQuality(1 To MaxL(PositionCount, 1))
        ReDim ObligorSplit(1 To MaxL(PositionCount, 1))
        ReDim ObligorMixed(1 To MaxL(PositionCount, 1))
        ReDim ObligorPositions(1 To MaxL(PositionCount, 1))
        For Index = 1 To PositionCount
            ObligorIndex = KeyIndex(ObligorKeys, PosObligor(Index))
            If ObligorIndex = 0 Then
                ObligorCount = ObligorCount + 1
                ObligorName(ObligorCount) = PosObligor(Index)
                ObligorBucket(ObligorCount) = PosBucket(Index)
                ObligorQuality(ObligorCount) = PosQuality(Index)
                AddKey ObligorKeys, PosObligor(Index), ObligorCount
                ObligorIndex = ObligorCount
            Else
                If ObligorBucket(ObligorIndex) <> PosBucket(Index) Then ObligorSplit(ObligorIndex) = True
                If ObligorQuality(ObligorIndex) <> PosQuality(Index) Then
                    ObligorMixed(ObligorIndex) = True
                    If DrcRiskWeight(PosQuality(Index), Found) > _
                        DrcRiskWeight(ObligorQuality(ObligorIndex), Found) Then
                        ObligorQuality(ObligorIndex) = PosQuality(Index)
                    End If
                End If
            End If
            ObligorPositions(ObligorIndex) = ObligorPositions(ObligorIndex) + 1
        Next Index
    'Release the index of the obligors, no longer needed
        Set ObligorKeys = Nothing
    'Drop split obligors, counting their positions as rejected; their positions match no
    'remaining obligor below
        KeptCount = 0
        For ObligorIndex = 1 To ObligorCount
            If ObligorSplit(ObligorIndex) Then
                LogMessage "ERROR", SH_IN_DRC, "Obligor " & ObligorName(ObligorIndex) & _
                    " has positions in several buckets (CRR Article 325y(3)); its positions are skipped", , _
                    ObligorName(ObligorIndex), findingCode:="DRC-OBLIGOR-SPLIT", findingField:="Bucket"
                CountRejectedRows ObligorPositions(ObligorIndex)
            Else
                If ObligorMixed(ObligorIndex) Then
                    LogMessage "WARN", SH_IN_DRC, "Obligor " & ObligorName(ObligorIndex) & _
                        " has several credit qualities; the worst, " & ObligorQuality(ObligorIndex) & ", is used", , _
                        ObligorName(ObligorIndex), findingCode:="DRC-OBLIGOR-QUALITIES", findingField:="CreditQuality"
                End If
                KeptCount = KeptCount + 1
                ObligorName(KeptCount) = ObligorName(ObligorIndex)
                ObligorBucket(KeptCount) = ObligorBucket(ObligorIndex)
                ObligorQuality(KeptCount) = ObligorQuality(ObligorIndex)
            End If
        Next ObligorIndex
        ObligorCount = KeptCount
    'Stop here when only validating: every finding of the positions and the obligors is logged
        If Not IsMissing(validateOnly) Then
            If CBool(validateOnly) Then Exit Sub
        End If

'-------------------------------------------------------------------------------
' NET LONG AND SHORT
'-------------------------------------------------------------------------------
    'Net long/short per obligor (CRR Article 325x(1)): a short offsets a long only when it ranks
    'the same as, or junior to, the long. Ranks run from the most junior (1) to the most
    'senior; unused shorts carry upward.
        ReDim ObligorRW(1 To MaxL(ObligorCount, 1))
        ReDim ObligorLong(1 To MaxL(ObligorCount, 1))
        ReDim ObligorShort(1 To MaxL(ObligorCount, 1))
        For ObligorIndex = 1 To ObligorCount
            ReDim LongByRank(1 To MaxRank)
            ReDim ShortByRank(1 To MaxRank)
            For Index = 1 To PositionCount
                If PosObligor(Index) = ObligorName(ObligorIndex) Then
                    If PosJtd(Index) >= 0# Then
                        LongByRank(PosRank(Index)) = LongByRank(PosRank(Index)) + PosJtd(Index)
                    Else
                        ShortByRank(PosRank(Index)) = ShortByRank(PosRank(Index)) - PosJtd(Index)
                    End If
                End If
            Next Index
            Carry = 0#
            For RankIndex = 1 To MaxRank
                Carry = Carry + ShortByRank(RankIndex)
                Offset = MinD(LongByRank(RankIndex), Carry)
                ObligorLong(ObligorIndex) = ObligorLong(ObligorIndex) + LongByRank(RankIndex) - Offset
                Carry = Carry - Offset
            Next RankIndex
            ObligorShort(ObligorIndex) = Carry
            ObligorRW(ObligorIndex) = DrcRiskWeight(ObligorQuality(ObligorIndex), Found)
        Next ObligorIndex

'-------------------------------------------------------------------------------
' AGGREGATE THE BUCKETS
'-------------------------------------------------------------------------------
    'Sum the obligors into buckets (CRR Article 325y(3)-(5))
        BucketCount = DrcBucketCount()
        ReDim BucketLong(1 To BucketCount)
        ReDim BucketShort(1 To BucketCount)
        ReDim BucketWeightedLong(1 To BucketCount)
        ReDim BucketWeightedShort(1 To BucketCount)
        For ObligorIndex = 1 To ObligorCount
            Index = DrcBucketIndex(ObligorBucket(ObligorIndex))
            BucketLong(Index) = BucketLong(Index) + ObligorLong(ObligorIndex)
            BucketShort(Index) = BucketShort(Index) + ObligorShort(ObligorIndex)
            BucketWeightedLong(Index) = BucketWeightedLong(Index) + _
                ObligorRW(ObligorIndex) * ObligorLong(ObligorIndex)
            BucketWeightedShort(Index) = BucketWeightedShort(Index) + _
                ObligorRW(ObligorIndex) * ObligorShort(ObligorIndex)
        Next ObligorIndex

'-------------------------------------------------------------------------------
' KEEP THE RESULTS
'-------------------------------------------------------------------------------
    'Keep one row per obligor for the output layer
        If ObligorCount > 0 Then
            ReDim mObligorRows(1 To ObligorCount, 1 To DRC_OBLIGOR_COLUMNS)
            For ObligorIndex = 1 To ObligorCount
                mObligorRows(ObligorIndex, 1) = ObligorName(ObligorIndex)
                mObligorRows(ObligorIndex, 2) = ObligorBucket(ObligorIndex)
                mObligorRows(ObligorIndex, 3) = ObligorQuality(ObligorIndex)
                mObligorRows(ObligorIndex, 4) = ObligorRW(ObligorIndex)
                mObligorRows(ObligorIndex, 5) = ObligorLong(ObligorIndex)
                mObligorRows(ObligorIndex, 6) = ObligorShort(ObligorIndex)
            Next ObligorIndex
        End If
        mObligorCount = ObligorCount
    'Charge each bucket with its hedge benefit ratio, add the charges and keep one row per bucket
        ReDim mBucketRows(1 To BucketCount, 1 To DRC_BUCKET_COLUMNS)
        For Index = 1 To BucketCount
            If BucketLong(Index) + BucketShort(Index) > 0# Then
                Hbr = BucketLong(Index) / (BucketLong(Index) + BucketShort(Index))
            Else
                Hbr = 0#
            End If
            BucketCharge = MaxD(BucketWeightedLong(Index) - Hbr * BucketWeightedShort(Index), 0#)
            mTotal = mTotal + BucketCharge
            mBucketRows(Index, 1) = DrcBucketName(Index)
            mBucketRows(Index, 2) = BucketLong(Index)
            mBucketRows(Index, 3) = BucketShort(Index)
            mBucketRows(Index, 4) = Hbr
            mBucketRows(Index, 5) = BucketWeightedLong(Index)
            mBucketRows(Index, 6) = BucketWeightedShort(Index)
            mBucketRows(Index, 7) = BucketCharge
        Next Index
        mBucketCount = BucketCount

End Sub

Public Function DrcSecTotal(ByVal portfolio As String) As Double

'
'-------------------------------------------------------------------------------
'                   RETURN THE LAST SECURITIZATION DRC TOTAL
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the default risk requirement of the securitizations not in the ACTP or of
'   the ACTP, from the last RunDrcSec call.
'
' WHY THIS EXISTS
'   The totals stay private to the module; callers read them here.
'
' INPUTS
'   portfolio
'     DRC_SEC_NCTP for the securitizations not in the ACTP, DRC_SEC_CTP for the ACTP
'
' RETURNS
'   The total, or 0 when RunDrcSec has not run or the portfolio is neither.
'
' BEHAVIOR
'   Returns the module's total of the portfolio.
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
    'Return the total of the portfolio
        Select Case portfolio
            Case DRC_SEC_NCTP
                DrcSecTotal = mSecNctpTotal
            Case DRC_SEC_CTP
                DrcSecTotal = mSecCtpTotal
            Case Else
                DrcSecTotal = 0#
        End Select

End Function

Public Function DrcSecGroupRows(ByRef rowCount As Long) As Variant

'
'-------------------------------------------------------------------------------
'                     RETURN THE SECURITIZATION GROUP ROWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the rows of the netting groups of the last RunDrcSec call, for Out_DRC_SEC.
'
' WHY THIS EXISTS
'   The output layer writes the rows; the calculation does not reach a worksheet (#475).
'
' INPUTS
'   rowCount
'     Set to the number of rows
'
' RETURNS
'   An array (1 To rowCount, 1 To DRC_SEC_GROUP_COLUMNS), or Empty when there is no row.
'
' BEHAVIOR
'   Returns the rows the module keeps.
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
    'Return the rows and their count
        rowCount = mSecGroupCount
        If mSecGroupCount > 0 Then DrcSecGroupRows = mSecGroupRows

End Function

Public Function DrcSecBucketRows(ByRef rowCount As Long) As Variant

'
'-------------------------------------------------------------------------------
'                     RETURN THE SECURITIZATION BUCKET ROWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the bucket rows of the last RunDrcSec call, for Out_DRC_SEC.
'
' WHY THIS EXISTS
'   The output layer writes the rows; the calculation does not reach a worksheet (#475).
'
' INPUTS
'   rowCount
'     Set to the number of rows
'
' RETURNS
'   An array (1 To rowCount, 1 To DRC_SEC_BUCKET_COLUMNS), or Empty when there is no row.
'
' BEHAVIOR
'   Returns the rows the module keeps: the buckets of the securitizations not in the
'   ACTP first, then those of the ACTP.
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
    'Return the rows and their count
        rowCount = mSecBucketCount
        If mSecBucketCount > 0 Then DrcSecBucketRows = mSecBucketRows

End Function

Public Sub RunDrcSec( _
    ByRef inputRows As Variant, _
    ByVal rowCount As Long, _
    Optional ByVal validateOnly As Variant)
'
'-------------------------------------------------------------------------------
'                   CALCULATE THE DRC OF THE SECURITIZATIONS
'-------------------------------------------------------------------------------
' PURPOSE
'   Calculates the default risk requirement of the securitizations of In_DRC_SEC: of
'   those not in the ACTP and of the ACTP, each on its own (#540).
'
' WHY THIS EXISTS
'   CRR Article 325ab(1) adds the two requirements to that of the non-securitizations
'   with no diversification, and a position that cannot be used must show in the Log
'   and not stop the run.
'
' INPUTS
'   inputRows
'     Rows of In_DRC_SEC as CORE_Input.ReadInputRows returns them: an array (1 To
'     rowCount, 1 To DRC_SEC_INPUT_COLUMNS) of the ID, the portfolio, the pool, the
'     tranche, the bucket, the product, the risk weight, the credit quality, the market
'     value, the maturity and the cash flag of each row; it is not read when rowCount
'     is 0
'
'   rowCount
'     Number of rows
'
'   validateOnly
'     Optional; True stops after the positions are validated and grouped, so that every
'     finding is logged and nothing is calculated or kept. A Variant, because LibreOffice
'     does not give an omitted typed argument its default.
'
' RETURNS
'   Nothing. The totals are read with DrcSecTotal, the rows with DrcSecGroupRows and
'   DrcSecBucketRows.
'
' BEHAVIOR
'   In order:
'     - validates each position; its gross jump-to-default is its market value (CRR
'       Articles 325z(1) and 325ac(2)), scaled by the maturity as Article 325x(2) and
'       (3) scale it (Articles 325z(5) and 325ac(4)(a))
'     - weighs a tranched position with RW_FACTOR times its risk weight (Article
'       325aa(1), and Article 325ad(1)(b) for the ACTP), a non-tranched one of the ACTP
'       with the risk weight of its credit quality (Article 325ad(1)(a))
'     - groups the positions that net: the same portfolio, pool, tranche and product
'       (Articles 325z(2) and 325ac(4)); a group is in one bucket, and takes the highest
'       weight when its positions differ
'     - nets each group to a long or a short; outside the ACTP, caps the weighted amount
'       of a group of cash positions at the absolute sum of their market values, its
'       fair value (Article 325aa(3))
'     - securitizations not in the ACTP: per bucket of DRC_SEC_BUCKETS, the charge of
'       Article 325y(4), with the ratio of the bucket; the requirement is the sum
'       (Article 325aa(6) and (7))
'     - ACTP: one bucket per index, the bucket of the row (Article 325ad(2)); the ratio
'       is taken over the whole ACTP and the bucket charge is not floored (Article
'       325ad(3)); the requirement is max(sum of max(DRC_b, 0) + ACTP_NEGATIVE_FACTOR x
'       min(DRC_b, 0), 0) (Article 325ad(4))
'     - keeps one row per group and per bucket for the output layer
'   A finding of a row names the sheet row and the ID of the row.
'
' ERROR POLICY
'   Does not raise for a bad row: it is logged as ERROR and counted with
'   CountRejectedRows, and so are the positions of a group split across buckets
'   (#640). Errors from the callees are not handled here.
'
' DEPENDENCIES
'   CORE_Util (LogMessage, RowId, KeyIndex, AddKey, CountRejectedRows and the
'   conversions), CORE_Params (DrcRiskWeight, DrcSec*, DrcMinMaturity,
'   DrcMaxMaturity), MaxL.
'
' NOTES
'   The parameters must be loaded before the call. The procedure does not reach a
'   worksheet (#475).
'
'   Replication and decomposition (Articles 325z(3) and (4) and 325ac(4)) need a
'   valuation model: the bank enters the exposures they give, and the run nets only rows
'   of the same group.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_DRC.RunDrcSec"

    'Input rows
    Dim RowIndex                As Long          'Sheet row of the row being read
    Dim Source                  As String        'Row reference for the Log
    Dim Reference               As String        'ID of the row for the Log
    Dim RowIsValid              As Boolean       'True while the row is usable
    Dim Found                   As Boolean       'True when a lookup found its key
    Dim Index                   As Long          'Loop counter
    Dim KeptCount               As Long          'Positions or groups kept
    Dim PositionCount           As Long          'Valid positions
    Dim Portfolio               As String        'Portfolio of the row: NCTP or CTP
    Dim Pool                    As String        'Pool of the row
    Dim Tranche                 As String        'Tranche of the row
    Dim Bucket                  As String        'Bucket of the row
    Dim Product                 As String        'Product of the row: TRANCHED or NON_TRANCHED
    Dim Quality                 As String        'Credit quality of the row
    Dim CashFlag                As String        'Cash flag of the row: Y or N
    Dim Weight                  As Double        'Default risk weight of the row
    Dim MarketValue             As Double        'Signed market value
    Dim Maturity                As Double        'Maturity in years
    Dim MaturityWeight          As Double        'Maturity scaling factor

    'Positions after validation
    Dim PosKey()                As String        'Group key of each position
    Dim PosName()               As String        'Group name of each position, as the Log shows it
    Dim PosPortfolio()          As String        'Portfolio of each position
    Dim PosPool()               As String        'Pool of each position
    Dim PosTranche()            As String        'Tranche of each position
    Dim PosProduct()            As String        'Product of each position
    Dim PosBucket()             As String        'Bucket of each position
    Dim PosWeight()             As Double        'Default risk weight of each position
    Dim PosJtd()                As Double        'Scaled jump-to-default of each position
    Dim PosValue()              As Double        'Market value of each position
    Dim PosCash()               As Boolean       'True for a cash position

    'Groups
    Dim GroupKeys               As Collection    'Index of the groups by key
    Dim GroupIndex              As Long          'Group being read
    Dim GroupCount              As Long          'Number of groups
    Dim GroupName()             As String        'Key of each group
    Dim GroupPortfolio()        As String        'Portfolio of each group
    Dim GroupPool()             As String        'Pool of each group
    Dim GroupTranche()          As String        'Tranche of each group
    Dim GroupProduct()          As String        'Product of each group
    Dim GroupBucket()           As String        'Bucket of each group
    Dim GroupWeight()           As Double        'Highest weight of the group
    Dim GroupJtd()              As Double        'Net jump-to-default of the group
    Dim GroupValue()            As Double        'Sum of the market values of the group
    Dim GroupCash()             As Boolean       'True when every position of the group is cash
    Dim GroupSplit()            As Boolean       'True when positions sit in several buckets
    Dim GroupMixed()            As Boolean       'True when the weights of the positions differ
    Dim GroupPositions()        As Long          'Positions kept for the group
    Dim GroupLong()             As Double        'Net long of the group
    Dim GroupShort()            As Double        'Net short of the group
    Dim GroupWeighted()         As Double        'Weighted net amount of the group
    Dim GroupCapped()           As Boolean       'True when the fair value cap applied

    'Buckets
    Dim BucketKeys              As Collection    'Index of the bucket rows by portfolio and bucket
    Dim BucketCount             As Long          'Number of bucket rows
    Dim BucketPortfolio()       As String        'Portfolio of each bucket row
    Dim BucketName()            As String        'Bucket of each bucket row
    Dim BucketLong()            As Double        'Net long of each bucket row
    Dim BucketShort()           As Double        'Net short of each bucket row
    Dim BucketWeightedLong()    As Double        'Weighted long of each bucket row
    Dim BucketWeightedShort()   As Double        'Weighted short of each bucket row
    Dim BucketRatio()           As Double        'Ratio of each bucket row
    Dim BucketCharge()          As Double        'Charge of each bucket row
    Dim CtpLong                 As Double        'Net long of the whole ACTP
    Dim CtpShort                As Double        'Net short of the whole ACTP
    Dim CtpRatio                As Double        'Ratio of the whole ACTP
    Dim CtpSum                  As Double        'Sum of the weighted bucket charges of the ACTP

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the totals at zero and drop the rows of an earlier run
        mSecNctpTotal = 0#
        mSecCtpTotal = 0#
        mSecGroupCount = 0
        mSecBucketCount = 0
    'Size the position arrays for every row
        ReDim PosKey(1 To MaxL(rowCount, 1))
        ReDim PosName(1 To MaxL(rowCount, 1))
        ReDim PosPortfolio(1 To MaxL(rowCount, 1))
        ReDim PosPool(1 To MaxL(rowCount, 1))
        ReDim PosTranche(1 To MaxL(rowCount, 1))
        ReDim PosProduct(1 To MaxL(rowCount, 1))
        ReDim PosBucket(1 To MaxL(rowCount, 1))
        ReDim PosWeight(1 To MaxL(rowCount, 1))
        ReDim PosJtd(1 To MaxL(rowCount, 1))
        ReDim PosValue(1 To MaxL(rowCount, 1))
        ReDim PosCash(1 To MaxL(rowCount, 1))

'-------------------------------------------------------------------------------
' VALIDATE POSITIONS
'-------------------------------------------------------------------------------
    'Check each row, weigh it and scale its jump-to-default by its maturity
        KeptCount = 0
        For Index = 1 To rowCount
            RowIndex = LAYOUT_FIRST_DATA_ROW + Index - 1
            Source = SH_IN_DRC_SEC & " row " & RowIndex
            Reference = RowId(inputRows(Index, 1))
            Portfolio = ToText(inputRows(Index, 2))
            Pool = ToText(inputRows(Index, 3))
            Tranche = ToText(inputRows(Index, 4))
            Bucket = ToText(inputRows(Index, 5))
            Product = ToText(inputRows(Index, 6))
            If Product = vbNullString Then Product = "TRANCHED"
            Quality = ToText(inputRows(Index, 8))
            CashFlag = ToText(inputRows(Index, 11))
            If CashFlag = vbNullString Then CashFlag = "N"
            Weight = 0#
            RowIsValid = True
            If Portfolio <> "NCTP" And Portfolio <> "CTP" Then
                LogMessage "ERROR", Source, "Unknown securitization portfolio '" & Portfolio & "'; use NCTP or CTP; row skipped", _
                    findingReference:=Reference, findingCode:="DRC-SEC-PORTFOLIO-UNKNOWN", findingField:="Portfolio"
                RowIsValid = False
            ElseIf Pool = vbNullString Then
                LogMessage "ERROR", Source, "Pool is required; row skipped", _
                    findingReference:=Reference, findingCode:="DRC-SEC-POOL-REQUIRED", findingField:="Pool"
                RowIsValid = False
            ElseIf Product <> "TRANCHED" And Product <> "NON_TRANCHED" Then
                LogMessage "ERROR", Source, "Unknown product '" & Product & "'; use TRANCHED or NON_TRANCHED; row skipped", _
                    findingReference:=Reference, findingCode:="DRC-SEC-PRODUCT-UNKNOWN", findingField:="Product"
                RowIsValid = False
            ElseIf Portfolio = "NCTP" And Product = "NON_TRANCHED" Then
                LogMessage "ERROR", Source, "A securitization not in the ACTP is tranched; row skipped", _
                    findingReference:=Reference, findingCode:="DRC-SEC-PRODUCT-UNKNOWN", findingField:="Product"
                RowIsValid = False
            ElseIf Product = "TRANCHED" And Tranche = vbNullString Then
                LogMessage "ERROR", Source, "Tranche is required for a tranched product; row skipped", _
                    findingReference:=Reference, findingCode:="DRC-SEC-TRANCHE-REQUIRED", findingField:="Tranche"
                RowIsValid = False
            ElseIf Portfolio = "NCTP" And DrcSecBucketIndex(Bucket) = 0 Then
                LogMessage "ERROR", Source, "Invalid securitization DRC bucket '" & Bucket & "'; row skipped", _
                    findingReference:=Reference, findingCode:="DRC-SEC-BUCKET-INVALID", findingField:="Bucket"
                RowIsValid = False
            ElseIf Portfolio = "CTP" And Bucket = vbNullString Then
                LogMessage "ERROR", Source, "Invalid securitization DRC bucket ''; an ACTP bucket names its index; row skipped", _
                    findingReference:=Reference, findingCode:="DRC-SEC-BUCKET-INVALID", findingField:="Bucket"
                RowIsValid = False
            ElseIf Not IsNumber(inputRows(Index, 9)) Then
                LogMessage "ERROR", Source, "Market value is not numeric; row skipped", _
                    findingReference:=Reference, findingCode:="DRC-SEC-AMOUNT-NOT-NUMERIC", findingField:="MarketValue"
                RowIsValid = False
            ElseIf Not IsBlankOrNumber(inputRows(Index, 10)) Then
                ' Blank means one year; text must not be read as zero and floored to three months
                LogMessage "ERROR", Source, "Maturity is not numeric; row skipped", _
                    findingReference:=Reference, findingCode:="DRC-SEC-MATURITY-NOT-NUMERIC", findingField:="Maturity"
                RowIsValid = False
            ElseIf CashFlag <> "Y" And CashFlag <> "N" Then
                LogMessage "ERROR", Source, "Cash must be Y, N or blank; row skipped", _
                    findingReference:=Reference, findingCode:="DRC-SEC-CASH-INVALID", findingField:="Cash"
                RowIsValid = False
            ElseIf Product = "TRANCHED" Then
                ' CRR Article 325aa(1): the risk weight of the tranche in the non-trading book, an input (#537)
                If Not IsNumber(inputRows(Index, 7)) Then
                    LogMessage "ERROR", Source, "Risk weight of a tranched product must be a number of zero or more; row skipped", _
                        findingReference:=Reference, findingCode:="DRC-SEC-RW-INVALID", findingField:="RiskWeight"
                    RowIsValid = False
                ElseIf ToDouble(inputRows(Index, 7), 0#) < 0# Then
                    LogMessage "ERROR", Source, "Risk weight of a tranched product must be a number of zero or more; row skipped", _
                        findingReference:=Reference, findingCode:="DRC-SEC-RW-INVALID", findingField:="RiskWeight"
                    RowIsValid = False
                Else
                    Weight = DrcSecRwFactor() * ToDouble(inputRows(Index, 7), 0#)
                End If
            Else
                ' CRR Article 325ad(1)(a): the weight of the credit quality, as for a non-securitization
                Weight = DrcRiskWeight(Quality, Found)
                If Not Found Then
                    LogMessage "ERROR", Source, "Unknown credit quality '" & Quality & "' of a non-tranched product; row skipped", _
                        findingReference:=Reference, findingCode:="DRC-SEC-QUALITY-UNKNOWN", findingField:="CreditQuality"
                    RowIsValid = False
                End If
            End If
            If RowIsValid Then
                MarketValue = ToDouble(inputRows(Index, 9), 0#)
                Maturity = ToDouble(inputRows(Index, 10), DrcMaxMaturity())
                MaturityWeight = MinD(MaxD(Maturity, DrcMinMaturity()), DrcMaxMaturity()) / DrcMaxMaturity()
                KeptCount = KeptCount + 1
                ' The pool and the tranche are free text: their lengths keep a "|" in them from
                ' joining two different groups under one key
                PosKey(KeptCount) = Portfolio & "|" & Len(Pool) & ":" & Pool & "|" & Len(Tranche) & ":" & _
                    Tranche & "|" & Product
                PosName(KeptCount) = Portfolio & "|" & Pool & "|" & Tranche & "|" & Product
                PosPortfolio(KeptCount) = Portfolio
                PosPool(KeptCount) = Pool
                PosTranche(KeptCount) = Tranche
                PosProduct(KeptCount) = Product
                PosBucket(KeptCount) = Bucket
                PosWeight(KeptCount) = Weight
                PosJtd(KeptCount) = MarketValue * MaturityWeight
                PosValue(KeptCount) = MarketValue
                PosCash(KeptCount) = (CashFlag = "Y")
            Else
                CountRejectedRows 1
            End If
        Next Index
        PositionCount = KeptCount

'-------------------------------------------------------------------------------
' GROUP THE POSITIONS
'-------------------------------------------------------------------------------
    'Positions net only within the same portfolio, pool, tranche and product (CRR Articles
    '325z(2) and 325ac(4)); a group sits in one bucket and takes its highest weight
        Set GroupKeys = New Collection
        GroupCount = 0
        ReDim GroupName(1 To MaxL(PositionCount, 1))
        ReDim GroupPortfolio(1 To MaxL(PositionCount, 1))
        ReDim GroupPool(1 To MaxL(PositionCount, 1))
        ReDim GroupTranche(1 To MaxL(PositionCount, 1))
        ReDim GroupProduct(1 To MaxL(PositionCount, 1))
        ReDim GroupBucket(1 To MaxL(PositionCount, 1))
        ReDim GroupWeight(1 To MaxL(PositionCount, 1))
        ReDim GroupJtd(1 To MaxL(PositionCount, 1))
        ReDim GroupValue(1 To MaxL(PositionCount, 1))
        ReDim GroupCash(1 To MaxL(PositionCount, 1))
        ReDim GroupSplit(1 To MaxL(PositionCount, 1))
        ReDim GroupMixed(1 To MaxL(PositionCount, 1))
        ReDim GroupPositions(1 To MaxL(PositionCount, 1))
        For Index = 1 To PositionCount
            GroupIndex = KeyIndex(GroupKeys, PosKey(Index))
            If GroupIndex = 0 Then
                GroupCount = GroupCount + 1
                GroupIndex = GroupCount
                GroupName(GroupIndex) = PosName(Index)
                GroupPortfolio(GroupIndex) = PosPortfolio(Index)
                GroupPool(GroupIndex) = PosPool(Index)
                GroupTranche(GroupIndex) = PosTranche(Index)
                GroupProduct(GroupIndex) = PosProduct(Index)
                GroupBucket(GroupIndex) = PosBucket(Index)
                GroupWeight(GroupIndex) = PosWeight(Index)
                GroupCash(GroupIndex) = True
                AddKey GroupKeys, PosKey(Index), GroupIndex
            Else
                If GroupBucket(GroupIndex) <> PosBucket(Index) Then GroupSplit(GroupIndex) = True
                If Abs(GroupWeight(GroupIndex) - PosWeight(Index)) > 0.000000001 Then GroupMixed(GroupIndex) = True
                GroupWeight(GroupIndex) = MaxD(GroupWeight(GroupIndex), PosWeight(Index))
            End If
            GroupJtd(GroupIndex) = GroupJtd(GroupIndex) + PosJtd(Index)
            GroupValue(GroupIndex) = GroupValue(GroupIndex) + PosValue(Index)
            GroupCash(GroupIndex) = GroupCash(GroupIndex) And PosCash(Index)
            GroupPositions(GroupIndex) = GroupPositions(GroupIndex) + 1
        Next Index
    'Release the index of the groups, no longer needed
        Set GroupKeys = Nothing
    'Drop split groups, counting their positions as rejected, and warn about mixed weights
        KeptCount = 0
        For GroupIndex = 1 To GroupCount
            If GroupSplit(GroupIndex) Then
                LogMessage "ERROR", SH_IN_DRC_SEC, "Securitization " & GroupName(GroupIndex) & _
                    " has positions in several buckets; its positions are skipped", , _
                    GroupName(GroupIndex), findingCode:="DRC-SEC-GROUP-SPLIT", findingField:="Bucket"
                CountRejectedRows GroupPositions(GroupIndex)
            Else
                If GroupMixed(GroupIndex) Then
                    LogMessage "WARN", SH_IN_DRC_SEC, "Securitization " & GroupName(GroupIndex) & _
                        " has several risk weights; the highest is used", , _
                        GroupName(GroupIndex), findingCode:="DRC-SEC-GROUP-WEIGHTS", findingField:="RiskWeight"
                End If
                KeptCount = KeptCount + 1
                GroupName(KeptCount) = GroupName(GroupIndex)
                GroupPortfolio(KeptCount) = GroupPortfolio(GroupIndex)
                GroupPool(KeptCount) = GroupPool(GroupIndex)
                GroupTranche(KeptCount) = GroupTranche(GroupIndex)
                GroupProduct(KeptCount) = GroupProduct(GroupIndex)
                GroupBucket(KeptCount) = GroupBucket(GroupIndex)
                GroupWeight(KeptCount) = GroupWeight(GroupIndex)
                GroupJtd(KeptCount) = GroupJtd(GroupIndex)
                GroupValue(KeptCount) = GroupValue(GroupIndex)
                GroupCash(KeptCount) = GroupCash(GroupIndex)
            End If
        Next GroupIndex
        GroupCount = KeptCount
    'Stop here when only validating: every finding of the positions and the groups is logged
        If Not IsMissing(validateOnly) Then
            If CBool(validateOnly) Then Exit Sub
        End If

'-------------------------------------------------------------------------------
' NET AND WEIGH THE GROUPS
'-------------------------------------------------------------------------------
    'Net each group, weigh it and, outside the ACTP, cap a group of cash positions at its
    'fair value (CRR Article 325aa(3); Article 325ad(1)(b) takes only the weight of
    'Article 325aa(1))
        ReDim GroupLong(1 To MaxL(GroupCount, 1))
        ReDim GroupShort(1 To MaxL(GroupCount, 1))
        ReDim GroupWeighted(1 To MaxL(GroupCount, 1))
        ReDim GroupCapped(1 To MaxL(GroupCount, 1))
        For GroupIndex = 1 To GroupCount
            GroupLong(GroupIndex) = MaxD(GroupJtd(GroupIndex), 0#)
            GroupShort(GroupIndex) = MaxD(-GroupJtd(GroupIndex), 0#)
            GroupWeighted(GroupIndex) = GroupWeight(GroupIndex) * (GroupLong(GroupIndex) + GroupShort(GroupIndex))
            If GroupPortfolio(GroupIndex) = "NCTP" And GroupCash(GroupIndex) And _
                GroupWeighted(GroupIndex) > Abs(GroupValue(GroupIndex)) Then
                GroupWeighted(GroupIndex) = Abs(GroupValue(GroupIndex))
                GroupCapped(GroupIndex) = True
            End If
        Next GroupIndex

'-------------------------------------------------------------------------------
' AGGREGATE THE BUCKETS
'-------------------------------------------------------------------------------
    'One row per bucket with a group: those not in the ACTP in the order of DRC_SEC_BUCKETS,
    'then the ACTP indices in the order of their first group (CRR Articles 325aa(4) and
    '325ad(2))
        Set BucketKeys = New Collection
        BucketCount = 0
        ReDim BucketPortfolio(1 To MaxL(GroupCount, 1))
        ReDim BucketName(1 To MaxL(GroupCount, 1))
        For Index = 1 To DrcSecBucketCount()
            For GroupIndex = 1 To GroupCount
                If GroupPortfolio(GroupIndex) = "NCTP" And DrcSecBucketIndex(GroupBucket(GroupIndex)) = Index Then
                    BucketCount = BucketCount + 1
                    BucketPortfolio(BucketCount) = "NCTP"
                    BucketName(BucketCount) = DrcSecBucketName(Index)
                    AddKey BucketKeys, "NCTP|" & GroupBucket(GroupIndex), BucketCount
                    Exit For
                End If
            Next GroupIndex
        Next Index
        For GroupIndex = 1 To GroupCount
            If GroupPortfolio(GroupIndex) = "CTP" Then
                If KeyIndex(BucketKeys, "CTP|" & GroupBucket(GroupIndex)) = 0 Then
                    BucketCount = BucketCount + 1
                    BucketPortfolio(BucketCount) = "CTP"
                    BucketName(BucketCount) = GroupBucket(GroupIndex)
                    AddKey BucketKeys, "CTP|" & GroupBucket(GroupIndex), BucketCount
                End If
            End If
        Next GroupIndex
    'Sum the groups into their buckets, and the ACTP as a whole
        ReDim BucketLong(1 To MaxL(BucketCount, 1))
        ReDim BucketShort(1 To MaxL(BucketCount, 1))
        ReDim BucketWeightedLong(1 To MaxL(BucketCount, 1))
        ReDim BucketWeightedShort(1 To MaxL(BucketCount, 1))
        ReDim BucketRatio(1 To MaxL(BucketCount, 1))
        ReDim BucketCharge(1 To MaxL(BucketCount, 1))
        CtpLong = 0#
        CtpShort = 0#
        For GroupIndex = 1 To GroupCount
            Index = KeyIndex(BucketKeys, GroupPortfolio(GroupIndex) & "|" & GroupBucket(GroupIndex))
            BucketLong(Index) = BucketLong(Index) + GroupLong(GroupIndex)
            BucketShort(Index) = BucketShort(Index) + GroupShort(GroupIndex)
            If GroupLong(GroupIndex) > 0# Then
                BucketWeightedLong(Index) = BucketWeightedLong(Index) + GroupWeighted(GroupIndex)
            ElseIf GroupShort(GroupIndex) > 0# Then
                BucketWeightedShort(Index) = BucketWeightedShort(Index) + GroupWeighted(GroupIndex)
            End If
            If GroupPortfolio(GroupIndex) = "CTP" Then
                CtpLong = CtpLong + GroupLong(GroupIndex)
                CtpShort = CtpShort + GroupShort(GroupIndex)
            End If
        Next GroupIndex
    'Release the index of the bucket rows, no longer needed
        Set BucketKeys = Nothing
    'The ratio of the whole ACTP (CRR Article 325ad(3))
        If CtpLong + CtpShort > 0# Then
            CtpRatio = CtpLong / (CtpLong + CtpShort)
        Else
            CtpRatio = 0#
        End If
    'Charge each bucket and add the requirements (CRR Articles 325aa(6) and (7), 325ad(3) and (4))
        CtpSum = 0#
        For Index = 1 To BucketCount
            If BucketPortfolio(Index) = "NCTP" Then
                If BucketLong(Index) + BucketShort(Index) > 0# Then
                    BucketRatio(Index) = BucketLong(Index) / (BucketLong(Index) + BucketShort(Index))
                End If
                BucketCharge(Index) = MaxD(BucketWeightedLong(Index) - BucketRatio(Index) * _
                    BucketWeightedShort(Index), 0#)
                mSecNctpTotal = mSecNctpTotal + BucketCharge(Index)
            Else
                BucketRatio(Index) = CtpRatio
                BucketCharge(Index) = BucketWeightedLong(Index) - CtpRatio * BucketWeightedShort(Index)
                CtpSum = CtpSum + MaxD(BucketCharge(Index), 0#) + DrcSecNegativeFactor() * MinD(BucketCharge(Index), 0#)
            End If
        Next Index
        mSecCtpTotal = MaxD(CtpSum, 0#)

'-------------------------------------------------------------------------------
' KEEP THE RESULTS
'-------------------------------------------------------------------------------
    'Keep one row per group for the output layer
        If GroupCount > 0 Then
            ReDim mSecGroupRows(1 To GroupCount, 1 To DRC_SEC_GROUP_COLUMNS)
            For GroupIndex = 1 To GroupCount
                mSecGroupRows(GroupIndex, 1) = GroupPortfolio(GroupIndex)
                mSecGroupRows(GroupIndex, 2) = GroupPool(GroupIndex)
                mSecGroupRows(GroupIndex, 3) = GroupTranche(GroupIndex)
                mSecGroupRows(GroupIndex, 4) = GroupProduct(GroupIndex)
                mSecGroupRows(GroupIndex, 5) = GroupBucket(GroupIndex)
                mSecGroupRows(GroupIndex, 6) = GroupWeight(GroupIndex)
                mSecGroupRows(GroupIndex, 7) = GroupLong(GroupIndex)
                mSecGroupRows(GroupIndex, 8) = GroupShort(GroupIndex)
                mSecGroupRows(GroupIndex, 9) = GroupWeighted(GroupIndex)
                If GroupCapped(GroupIndex) Then
                    mSecGroupRows(GroupIndex, 10) = "Y"
                Else
                    mSecGroupRows(GroupIndex, 10) = "N"
                End If
            Next GroupIndex
        End If
        mSecGroupCount = GroupCount
    'Keep one row per bucket
        If BucketCount > 0 Then
            ReDim mSecBucketRows(1 To BucketCount, 1 To DRC_SEC_BUCKET_COLUMNS)
            For Index = 1 To BucketCount
                mSecBucketRows(Index, 1) = BucketPortfolio(Index)
                mSecBucketRows(Index, 2) = BucketName(Index)
                mSecBucketRows(Index, 3) = BucketLong(Index)
                mSecBucketRows(Index, 4) = BucketShort(Index)
                mSecBucketRows(Index, 5) = BucketRatio(Index)
                mSecBucketRows(Index, 6) = BucketWeightedLong(Index)
                mSecBucketRows(Index, 7) = BucketWeightedShort(Index)
                mSecBucketRows(Index, 8) = BucketCharge(Index)
            Next Index
        End If
        mSecBucketCount = BucketCount

End Sub

Private Function MaxL(ByVal a As Long, ByVal b As Long) As Long

'
'-------------------------------------------------------------------------------
'                            RETURN THE LARGER LONG
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the larger of two Long values.
'
' INPUTS
'   a, b
'     The values to compare
'
' RETURNS
'   The larger value.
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
            MaxL = a
        Else
            MaxL = b
        End If

End Function

Private Function IsAllowedEquityMaturity(ByVal v As Variant) As Boolean

'
'-------------------------------------------------------------------------------
'                      TEST THE MATURITY OF A CASH EQUITY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when the maturity of a cash equity position is allowed: blank (one
'   year), the three-month floor or at least one year; nothing in between (CRR Article
'   325x(4)). With EQUITY_ANY_MATURITY on, every maturity is allowed.
'
' INPUTS
'   v
'     Maturity cell value
'
' RETURNS
'   True when the maturity is allowed.
'
' NOTES
'   The three-month floor is compared with a tolerance of 0.000001.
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
    Const PROC_NAME             As String = "CORE_DRC.IsAllowedEquityMaturity"

    Dim MaturityYears           As Double        'Maturity in years

'-------------------------------------------------------------------------------
' TEST
'-------------------------------------------------------------------------------
    'A blank maturity means one year, which is allowed, and so is any maturity when the
    'parameter EQUITY_ANY_MATURITY is on (Delegated Regulation (EU) 2026/1221, Article 495q(a))
        If IsBlank(v) Or DrcEquityAnyMaturity() Then
            IsAllowedEquityMaturity = True
            Exit Function
        End If
    'Allow the three-month floor or at least one year
        MaturityYears = ToDouble(v, DrcMaxMaturity())
        IsAllowedEquityMaturity = (Abs(MaturityYears - DrcMinMaturity()) < 0.000001) Or _
            (MaturityYears >= DrcMaxMaturity())

End Function
