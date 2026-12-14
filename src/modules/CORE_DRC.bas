Attribute VB_Name = "CORE_DRC"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: CORE_DRC
'------------------------------------------------------------------------------
' PURPOSE
'   Calculates the default risk capital (DRC) for non-securitizations: gross
'   jump-to-default, maturity scaling, obligor netting by seniority, hedge benefit
'   ratio and the risk-weighted bucket charge, summed over the buckets.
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
'   Works on the rows of In_DRC that the caller passes, logs the rows it rejects and
'   keeps the total, the obligor rows and the bucket rows of the last run.
'
' ERROR POLICY
'   Invalid rows are logged as ERROR and skipped. An obligor split across buckets is
'   logged as ERROR and skipped; one with several credit qualities takes the
'   worst and is logged as WARN.
'
' DEPENDENCIES
'   CORE_Config, CORE_Util, CORE_Params (the parameters must be loaded).
'
' NOTES
'   Reference: CRR Articles 325w-325y.
'
'   The module also runs in LibreOffice Calc with VBA support for the automated
'   tests. It needs no references beyond the defaults.
'
'   The module does not reach a worksheet (#475): the caller reads the rows with
'   CORE_Input.ReadInputRows and passes them to RunDRC, and
'   CORE_Output.WriteDrcOutput writes Out_DRC from the rows the module keeps.
'
' PUBLIC SURFACE
'   RunDRC, which with validateOnly stops after the validation (#346); DrcTotal;
'   DrcObligorRows; DrcBucketRows; DRC_INPUT_COLUMNS, DRC_OBLIGOR_COLUMNS and
'   DRC_BUCKET_COLUMNS.
'
' STATE OWNERSHIP
'   Owns the total, the obligor rows and the bucket rows of the last run. Logs
'   rejected rows.
'
' UPDATED
'   2026-12-13
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PUBLIC CONSTANTS
'------------------------------------------------------------------------------
    Public Const DRC_INPUT_COLUMNS      As Long = 9 'Columns of In_DRC the calculation reads, from the ID to the LGD
    Public Const DRC_OBLIGOR_COLUMNS    As Long = 6 'Obligor row: obligor, bucket, credit quality, RW, net long, net short
    Public Const DRC_BUCKET_COLUMNS     As Long = 7 'Bucket row: bucket, net long and short, HBR, weighted long and short, DRC

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    Private mTotal          As Double   'DRC of the last run
    Private mObligorRows()  As Variant  'Obligor rows of the last run (1 To mObligorCount, 1 To DRC_OBLIGOR_COLUMNS)
    Private mObligorCount   As Long     'Number of obligor rows
    Private mBucketRows()   As Variant  'Bucket rows of the last run (1 To mBucketCount, 1 To DRC_BUCKET_COLUMNS)
    Private mBucketCount    As Long     'Number of bucket rows

Public Function DrcTotal() As Double

'
'------------------------------------------------------------------------------
'                          RETURN THE LAST DRC TOTAL
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-11-20
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the total of the last run
        DrcTotal = mTotal

End Function

Public Function DrcObligorRows(ByRef rowCount As Long) As Variant

'
'------------------------------------------------------------------------------
'                        RETURN THE LAST OBLIGOR ROWS
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-12-13
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the count and, when there are rows, the rows
        rowCount = mObligorCount
        If mObligorCount > 0 Then DrcObligorRows = mObligorRows

End Function

Public Function DrcBucketRows(ByRef rowCount As Long) As Variant

'
'------------------------------------------------------------------------------
'                         RETURN THE LAST BUCKET ROWS
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-12-13
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the count and, when there are rows, the rows
        rowCount = mBucketCount
        If mBucketCount > 0 Then DrcBucketRows = mBucketRows

End Function

Public Sub RunDRC( _
    ByRef inputRows As Variant, _
    ByVal rowCount As Long, _
    Optional ByVal validateOnly As Variant)

'
'------------------------------------------------------------------------------
'                              CALCULATE THE DRC
'------------------------------------------------------------------------------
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
'   Does not raise for a bad row. Errors from the callees are not handled here.
'
' DEPENDENCIES
'   CORE_Util (LogMessage, RowId and the conversions), CORE_Params (the Drc*
'   accessors), MaxL.
'
' NOTES
'   The parameters must be loaded before the call. The procedure does not reach a
'   worksheet (#475).
'
'   Ranks run from the most junior (1) to the most senior; unused shorts carry
'   upward.
'
' UPDATED
'   2026-12-13
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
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

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Start the total at zero and drop the rows of an earlier run
        mTotal = 0#
        mObligorCount = 0
        mBucketCount = 0
    'Read the highest seniority rank
        MaxRank = DrcMaxRank()

'------------------------------------------------------------------------------
' SIZE THE POSITIONS
'------------------------------------------------------------------------------
    'Size the position arrays for every row
        PositionCount = rowCount
        ReDim PosObligor(1 To MaxL(PositionCount, 1))
        ReDim PosBucket(1 To MaxL(PositionCount, 1))
        ReDim PosQuality(1 To MaxL(PositionCount, 1))
        ReDim PosRank(1 To MaxL(PositionCount, 1))
        ReDim PosJtd(1 To MaxL(PositionCount, 1))

'------------------------------------------------------------------------------
' VALIDATE POSITIONS
'------------------------------------------------------------------------------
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
            End If
        Next Index
        PositionCount = KeptCount

'------------------------------------------------------------------------------
' GROUP BY OBLIGOR
'------------------------------------------------------------------------------
    'One bucket per obligor (CRR Article 325y(3)), and the worst credit quality, the one with
    'the highest risk weight, when positions differ (a reading of Article 325y(1); #142)
        Set ObligorKeys = New Collection
        ObligorCount = 0
        ReDim ObligorName(1 To MaxL(PositionCount, 1))
        ReDim ObligorBucket(1 To MaxL(PositionCount, 1))
        ReDim ObligorQuality(1 To MaxL(PositionCount, 1))
        ReDim ObligorSplit(1 To MaxL(PositionCount, 1))
        ReDim ObligorMixed(1 To MaxL(PositionCount, 1))
        For Index = 1 To PositionCount
            ObligorIndex = KeyIndex(ObligorKeys, PosObligor(Index))
            If ObligorIndex = 0 Then
                ObligorCount = ObligorCount + 1
                ObligorName(ObligorCount) = PosObligor(Index)
                ObligorBucket(ObligorCount) = PosBucket(Index)
                ObligorQuality(ObligorCount) = PosQuality(Index)
                AddKey ObligorKeys, PosObligor(Index), ObligorCount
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
        Next Index
    'Drop split obligors; their positions match no remaining obligor below
        KeptCount = 0
        For ObligorIndex = 1 To ObligorCount
            If ObligorSplit(ObligorIndex) Then
                LogMessage "ERROR", SH_IN_DRC, "Obligor " & ObligorName(ObligorIndex) & _
                    " has positions in several buckets (CRR Article 325y(3)); its positions are skipped", , _
                    ObligorName(ObligorIndex), findingCode:="DRC-OBLIGOR-SPLIT", findingField:="Bucket"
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

'------------------------------------------------------------------------------
' NET LONG AND SHORT
'------------------------------------------------------------------------------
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

'------------------------------------------------------------------------------
' AGGREGATE THE BUCKETS
'------------------------------------------------------------------------------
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

'------------------------------------------------------------------------------
' KEEP THE RESULTS
'------------------------------------------------------------------------------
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

Private Function MaxL(ByVal a As Long, ByVal b As Long) As Long

'
'------------------------------------------------------------------------------
'                            RETURN THE LARGER LONG
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-11-20
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the larger value
        If a > b Then
            MaxL = a
        Else
            MaxL = b
        End If

End Function

Private Function IsAllowedEquityMaturity(ByVal v As Variant) As Boolean

'
'------------------------------------------------------------------------------
'                      TEST THE MATURITY OF A CASH EQUITY
'------------------------------------------------------------------------------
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
' UPDATED
'   2026-12-12
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_DRC.IsAllowedEquityMaturity"

    Dim MaturityYears           As Double        'Maturity in years

'------------------------------------------------------------------------------
' TEST
'------------------------------------------------------------------------------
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
