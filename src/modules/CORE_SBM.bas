Attribute VB_Name = "CORE_SBM"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: CORE_SBM
'-------------------------------------------------------------------------------
' PURPOSE
'   Calculates the sensitivities-based method (CRR Articles 325d-325h): delta, vega and
'   curvature capital for GIRR, CSR non-securitization, CSR securitization not included in
'   the ACTP, equity, commodity and FX under the low, medium and high correlation
'   scenarios.
'
' WHY THIS EXISTS
'   The sensitivities-based method is a capital component of its own, next to the default
'   risk charge and the residual risk add-on, so it has its own engine module.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Flow per component:
'     - validates the rows of the input sheet, which the caller passes, and nets
'       identical risk factors
'     - per risk class and bucket: weighted sensitivities, Kb and Sb
'     - across buckets: aggregates with gamma (alternative Sb when needed)
'
' ERROR POLICY
'   Invalid input rows are logged as ERROR, skipped and counted as rejected, never taken
'   as zero. Missing parameters raise from CORE_Params.
'
' DEPENDENCIES
'   CORE_Config, CORE_Util, CORE_Params (the parameters must be loaded).
'
' NOTES
'   The module also runs in LibreOffice Calc with VBA support for the automated
'   tests. It needs no references beyond the defaults.
'
'   The module does not reach a worksheet (#475): the caller reads the rows of
'   In_Delta, In_Vega and In_Curvature with CORE_Input.ReadInputRows and passes them
'   to RunSBM or ValidateSBM, and CORE_Output writes Out_Buckets and Out_RiskClass
'   from the rows the module keeps.
'
' PUBLIC SURFACE
'   RunSBM; ValidateSBM, the rows without the calculation (#346); SbmCapital(risk class,
'   component, scenario); SbmScenarioTotal(scenario); SbmBucketRows; SbmRiskClassRows;
'   SBM_DELTA_COLUMNS, SBM_VEGA_COLUMNS, SBM_CURV_COLUMNS, SBM_CURV_FLAG_COLUMN,
'   SBM_BUCKET_COLUMNS and SBM_CLASS_COLUMNS.
'
' STATE OWNERSHIP
'   Owns the netted risk factors of the component being processed, the capital and the
'   bucket rows of the last run, and the codes that CURRENCY_MAP read as a currency in
'   the last run or validation (#640). Logs rejected rows.
'
' REFERENCE
'   CRR (Regulation (EU) No 575/2013), Articles 325d-325h, 325l-325q and 325ae-325ay.
'
' UPDATED
'   2026-12-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PUBLIC CONSTANTS
'-------------------------------------------------------------------------------
    Public Const SBM_DELTA_COLUMNS      As Long = 7 'Columns of In_Delta the calculation reads, from the ID to the sensitivity
    Public Const SBM_VEGA_COLUMNS       As Long = 8 'Columns of In_Vega the calculation reads, from the ID to the sensitivity
    Public Const SBM_CURV_COLUMNS       As Long = 8 'Columns of In_Curvature the calculation reads, from the ID to the flag
    Public Const SBM_CURV_FLAG_COLUMN   As Long = 8 'Column of In_Curvature with the reporting currency flag
    Public Const SBM_BUCKET_COLUMNS     As Long = 8 'Bucket row: risk class, component, scenario, bucket, Kb, Sb, risk factors, note
    Public Const SBM_CLASS_COLUMNS      As Long = 6 'Risk class row: risk class, component, scenario, capital, buckets, alternative Sb

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const BINARY_COMPARE        As Long = 0     'vbBinaryCompare: codes and sheet names match exactly
    Private Const BUCKET_FIRST_ROWS     As Long = 256   'Bucket rows the module makes room for at first

'-------------------------------------------------------------------------------
' PRIVATE STATE
'-------------------------------------------------------------------------------
    'Netted risk factors of the component being processed
    Private mN          As Long         'Number of netted risk factors
    Private mRC()       As String       'Risk class of each risk factor
    Private mBucket()   As String       'Bucket of each risk factor
    Private mQual()     As String       'Qualifier (curve, issuer or commodity) of each risk factor
    Private mSub()      As String       'Sub-type of each risk factor
    Private mT1()       As Double       'Delta: tenor; vega: option maturity
    Private mT2()       As Double       'Vega: GIRR underlying maturity
    Private mA1()       As Double       'Delta and vega: sensitivity; curvature: CVR up
    Private mA2()       As Double       'Curvature: CVR down
    Private mWS()       As Double       'Weighted sensitivity (delta and vega)
    Private mRWKey()    As String       'CSR delta: bucket or sub-bucket label of the risk weight
    Private mKeys       As Collection   'Index of the risk factors by key

    'Results: risk class x component x scenario
    Private mCapital(1 To 7, 1 To 3, 1 To 3)    As Double   'Capital of the last run
    Private mAltUsed(1 To 7, 1 To 3, 1 To 3)    As Boolean  'True when the alternative Sb was used
    Private mBucketCount(1 To 7, 1 To 3)        As Long     'Number of buckets by risk class and component

    'Bucket rows of the last run, one column of the array per row so that the array can grow
    Private mOutRows()      As Variant  'Bucket rows (1 To SBM_BUCKET_COLUMNS, 1 To mOutCapacity)
    Private mOutCount       As Long     'Number of bucket rows
    Private mOutCapacity    As Long     'Number of bucket rows mOutRows has room for

    'Codes that CURRENCY_MAP read as a currency in the current run or validation (#640)
    Private mMapCodes       As Collection   'Index of each mapped code, keyed by the code
    Private mMapCodeN       As Long         'Number of mapped codes
    Private mMapCode()      As String       'Each mapped code
    Private mMapTo()        As String       'Currency each mapped code stands for
    Private mMapRows()      As Long         'Input rows that named each mapped code
    Private mMapSheets()    As String       'Input sheets of those rows, separated by commas
    Private mMapGirr()      As Boolean      'True when a GIRR row named the code


'
'-------------------------------------------------------------------------------
'
'                                  ENTRY POINT
'
'-------------------------------------------------------------------------------
'

Public Sub RunSBM( _
    ByRef deltaRows As Variant, _
    ByVal deltaCount As Long, _
    ByRef vegaRows As Variant, _
    ByVal vegaCount As Long, _
    ByRef curvatureRows As Variant, _
    ByVal curvatureCount As Long)
'
'-------------------------------------------------------------------------------
'                           CALCULATE THE SBM CAPITAL
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs the sensitivities-based method on the delta, vega and curvature rows: computes
'   the capital of each risk class, component and scenario and keeps the bucket rows.
'
' WHY THIS EXISTS
'   Callers need one entry point that runs the whole method and leaves the capital
'   available through SbmCapital and SbmScenarioTotal.
'
' INPUTS
'   deltaRows
'     Rows of In_Delta as CORE_Input.ReadInputRows returns them: an array (1 To
'     deltaCount, 1 To SBM_DELTA_COLUMNS); it is not read when deltaCount is 0
'
'   deltaCount
'     Number of rows of deltaRows
'
'   vegaRows
'     Rows of In_Vega, an array (1 To vegaCount, 1 To SBM_VEGA_COLUMNS)
'
'   vegaCount
'     Number of rows of vegaRows
'
'   curvatureRows
'     Rows of In_Curvature, an array (1 To curvatureCount, 1 To SBM_CURV_COLUMNS), read
'     with SBM_CURV_FLAG_COLUMN as the column of the flag
'
'   curvatureCount
'     Number of rows of curvatureRows
'
' RETURNS
'   Nothing. The results are read with SbmCapital, SbmScenarioTotal, SbmBucketRows and
'   SbmRiskClassRows.
'
' BEHAVIOR
'   In order:
'     - clears the capital, the alternative-Sb flags, the bucket counts, the bucket
'       rows and the mapped codes of the last run
'     - for delta, vega and curvature in turn: loads and validates the rows, then
'       computes the component, which keeps one row per bucket and scenario
'     - logs once each code that CURRENCY_MAP read as a currency (#640)
'
' ERROR POLICY
'   Does not handle errors. Invalid input rows are logged as ERROR and skipped by the
'   loaders; errors from the callees (for example a missing parameter) are not caught
'   here.
'
' DEPENDENCIES
'   LoadDelta, LoadVega, LoadCurvature, ComputeComponent, ResetMappedCodes,
'   LogMappedCodes; RC_COUNT, COMP_COUNT, SCEN_COUNT, COMP_DELTA, COMP_VEGA, COMP_CURV
'   (CORE_Config).
'
' NOTES
'   The parameters must be loaded before the call.
'
'   The module writes no sheet (#475): after the call, CORE_Output writes Out_Buckets
'   and Out_RiskClass from SbmBucketRows and SbmRiskClassRows.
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
    Const PROC_NAME             As String = "CORE_SBM.RunSBM"

    Dim ClassIndex              As Long          'Risk class being reset
    Dim ComponentIndex          As Long          'Component being reset
    Dim ScenarioIndex           As Long          'Scenario being reset

'-------------------------------------------------------------------------------
' RESET RESULTS
'-------------------------------------------------------------------------------
    'Clear the capital, the alternative-Sb flags and the bucket counts of the last run
        For ClassIndex = 1 To RC_COUNT
            For ComponentIndex = 1 To COMP_COUNT
                mBucketCount(ClassIndex, ComponentIndex) = 0
                For ScenarioIndex = 1 To SCEN_COUNT
                    mCapital(ClassIndex, ComponentIndex, ScenarioIndex) = 0#
                    mAltUsed(ClassIndex, ComponentIndex, ScenarioIndex) = False
                Next ScenarioIndex
            Next ComponentIndex
        Next ClassIndex
    'Forget the bucket rows and the mapped codes of the last run
        mOutCount = 0
        ResetMappedCodes

'-------------------------------------------------------------------------------
' COMPUTE COMPONENTS
'-------------------------------------------------------------------------------
    'Load the delta rows and compute the delta capital
        LoadDelta deltaRows, deltaCount
        ComputeComponent COMP_DELTA
    'Load the vega rows and compute the vega capital
        LoadVega vegaRows, vegaCount
        ComputeComponent COMP_VEGA
    'Load the curvature rows and compute the curvature capital
        LoadCurvature curvatureRows, curvatureCount
        ComputeComponent COMP_CURV

'-------------------------------------------------------------------------------
' LOG MAPPED CODES
'-------------------------------------------------------------------------------
    'Log once each code that CURRENCY_MAP read as a currency
        LogMappedCodes

End Sub

Public Sub ValidateSBM( _
    ByRef deltaRows As Variant, _
    ByVal deltaCount As Long, _
    ByRef vegaRows As Variant, _
    ByVal vegaCount As Long, _
    ByRef curvatureRows As Variant, _
    ByVal curvatureCount As Long)
'
'-------------------------------------------------------------------------------
'                         VALIDATE THE SENSITIVITY ROWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the rows of In_Delta, In_Vega and In_Curvature as a run does, logging
'   every rejected row, and calculates nothing.
'
' WHY THIS EXISTS
'   Validate inputs checks a portfolio before a run (#346).
'
' INPUTS
'   deltaRows
'     Rows of In_Delta as CORE_Input.ReadInputRows returns them: an array (1 To
'     deltaCount, 1 To SBM_DELTA_COLUMNS); it is not read when deltaCount is 0
'
'   deltaCount
'     Number of rows of deltaRows
'
'   vegaRows
'     Rows of In_Vega, an array (1 To vegaCount, 1 To SBM_VEGA_COLUMNS)
'
'   vegaCount
'     Number of rows of vegaRows
'
'   curvatureRows
'     Rows of In_Curvature, an array (1 To curvatureCount, 1 To SBM_CURV_COLUMNS), read
'     with SBM_CURV_FLAG_COLUMN as the column of the flag
'
'   curvatureCount
'     Number of rows of curvatureRows
'
' RETURNS
'   Nothing. The findings are in the log kept in memory.
'
' BEHAVIOR
'   Forgets the mapped codes of the last run or validation, calls LoadDelta, LoadVega
'   and LoadCurvature, which reset the store of risk factors and validate each row, then
'   logs once each code that CURRENCY_MAP read as a currency (#640).
'
' ERROR POLICY
'   Does not raise for a bad row; errors from the callees are not handled here.
'
' DEPENDENCIES
'   LoadDelta, LoadVega, LoadCurvature, ResetMappedCodes, LogMappedCodes.
'
' NOTES
'   The parameters must be loaded before the call. The bucket and risk class tables of
'   the last run are left as they are.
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
    Const PROC_NAME             As String = "CORE_SBM.ValidateSBM"

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Forget the mapped codes of the last run or validation
        ResetMappedCodes
    'Validate the rows of the three sensitivity sheets
        LoadDelta deltaRows, deltaCount
        LoadVega vegaRows, vegaCount
        LoadCurvature curvatureRows, curvatureCount
    'Log once each code that CURRENCY_MAP read as a currency
        LogMappedCodes

End Sub

Public Function SbmCapital(ByVal rcIdx As Long, ByVal comp As Long, ByVal scen As Long) As Double

'
'-------------------------------------------------------------------------------
'                         RETURN THE CAPITAL OF A CELL
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the capital of one risk class, component and scenario from the last run.
'
' WHY THIS EXISTS
'   The results stay private to the module; callers read them here.
'
' INPUTS
'   rcIdx
'     Risk class index (1 to RC_COUNT)
'
'   comp
'     Component: COMP_DELTA, COMP_VEGA or COMP_CURV
'
'   scen
'     Scenario: SCEN_LOW, SCEN_MEDIUM or SCEN_HIGH
'
' RETURNS
'   The capital stored by the last RunSBM call.
'
' BEHAVIOR
'   Returns the element of the capital array at (rcIdx, comp, scen).
'
' ERROR POLICY
'   Does not check the indexes: an index outside the stored range raises the VBA
'   subscript error.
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
'   2026-11-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the stored capital
        SbmCapital = mCapital(rcIdx, comp, scen)

End Function

Public Function SbmScenarioTotal(ByVal scen As Long) As Double

'
'-------------------------------------------------------------------------------
'                         SUM THE CAPITAL OF A SCENARIO
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the simple sum of delta, vega and curvature capital across risk classes for one
'   scenario (CRR Article 325h(3)).
'
' WHY THIS EXISTS
'   The total of the method for a scenario is read by callers; it is not stored.
'
' INPUTS
'   scen
'     Scenario: SCEN_LOW, SCEN_MEDIUM or SCEN_HIGH
'
' RETURNS
'   The sum of the capital of all risk classes and components for the scenario.
'
' BEHAVIOR
'   Adds the capital of every risk class and component for the scenario.
'
' ERROR POLICY
'   Does not check the scenario: an index outside the stored range raises the VBA
'   subscript error.
'
' DEPENDENCIES
'   RC_COUNT, COMP_COUNT (CORE_Config).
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
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_SBM.SbmScenarioTotal"

    Dim ClassIndex              As Long          'Risk class being added
    Dim ComponentIndex          As Long          'Component being added
    Dim TotalCapital            As Double        'Running sum of the capital

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the sum at zero
        TotalCapital = 0#

'-------------------------------------------------------------------------------
' SUM CAPITAL
'-------------------------------------------------------------------------------
    'Add the capital of every risk class and component
        For ClassIndex = 1 To RC_COUNT
            For ComponentIndex = 1 To COMP_COUNT
                TotalCapital = TotalCapital + mCapital(ClassIndex, ComponentIndex, scen)
            Next ComponentIndex
        Next ClassIndex

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the sum
        SbmScenarioTotal = TotalCapital

End Function

'
'-------------------------------------------------------------------------------
'
'                               RISK FACTOR STORE
'
'-------------------------------------------------------------------------------
'

Private Sub ResetStore()

'
'-------------------------------------------------------------------------------
'                          EMPTY THE RISK FACTOR STORE
'-------------------------------------------------------------------------------
' PURPOSE
'   Empties the risk factor store and allocates its arrays with room for 16 risk factors.
'
' BEHAVIOR
'   Sets the risk factor count to zero, allocates the nine arrays with bounds 1 to 16 and
'   starts a new key index.
'
' NOTES
'   GrowStore doubles the arrays when they are full.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RESET STORE
'-------------------------------------------------------------------------------
    'Start with no risk factors
        mN = 0
    'Allocate the arrays
        ReDim mRC(1 To 16)
        ReDim mBucket(1 To 16)
        ReDim mQual(1 To 16)
        ReDim mSub(1 To 16)
        ReDim mT1(1 To 16)
        ReDim mT2(1 To 16)
        ReDim mA1(1 To 16)
        ReDim mA2(1 To 16)
        ReDim mWS(1 To 16)
        ReDim mRWKey(1 To 16)
    'Start a new key index
        Set mKeys = New Collection

End Sub

Private Sub GrowStore()

'
'-------------------------------------------------------------------------------
'                            DOUBLE THE STORE ARRAYS
'-------------------------------------------------------------------------------
' PURPOSE
'   Doubles the size of the risk factor arrays and keeps their content.
'
' BEHAVIOR
'   Sets the new upper bound to twice the current one and resizes the nine arrays.
'
' NOTES
'   Called by AddRiskFactor when the arrays are full.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_SBM.GrowStore"

    Dim NewSize                 As Long          'New upper bound of the arrays

'-------------------------------------------------------------------------------
' GROW ARRAYS
'-------------------------------------------------------------------------------
    'Compute the doubled size
        NewSize = 2 * UBound(mRC)
    'Resize the arrays and keep their content
        ReDim Preserve mRC(1 To NewSize)
        ReDim Preserve mBucket(1 To NewSize)
        ReDim Preserve mQual(1 To NewSize)
        ReDim Preserve mSub(1 To NewSize)
        ReDim Preserve mT1(1 To NewSize)
        ReDim Preserve mT2(1 To NewSize)
        ReDim Preserve mA1(1 To NewSize)
        ReDim Preserve mA2(1 To NewSize)
        ReDim Preserve mWS(1 To NewSize)
        ReDim Preserve mRWKey(1 To NewSize)

End Sub

Private Sub AddRiskFactor( _
    ByVal rc As String, _
    ByVal bucket As String, _
    ByVal qual As String, _
    ByVal subType As String, _
    ByVal t1 As Double, _
    ByVal t2 As Double, _
    ByVal a1 As Double, _
    ByVal a2 As Double, _
    ByVal rwKey As String)
'
'-------------------------------------------------------------------------------
'                           ADD OR NET A RISK FACTOR
'-------------------------------------------------------------------------------
' PURPOSE
'   Adds a risk factor to the store, or nets the amounts into an existing identical one
'   (CRR Article 325f(5)).
'
' WHY THIS EXISTS
'   Identical risk factors are netted before the bucket calculation.
'
' INPUTS
'   rc
'     Risk class code
'
'   bucket
'     Bucket label
'
'   qual
'     Qualifier (curve, issuer or commodity)
'
'   subType
'     Sub-type
'
'   t1
'     Delta: tenor; vega: option maturity; 0 for curvature
'
'   t2
'     Vega: GIRR underlying maturity; 0 otherwise
'
'   a1
'     Delta and vega: sensitivity; curvature: CVR up
'
'   a2
'     Curvature: CVR down; 0 otherwise
'
'   rwKey
'     CSR delta: the bucket or sub-bucket label of the risk weight; blank otherwise
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Builds a key from the risk class, bucket, qualifier, sub-type, the two maturities and
'   the risk weight label, and looks it up. When the key is new, appends an entry with zero amounts, growing the
'   arrays when they are full. Then adds a1 and a2 to the entry.
'
' ERROR POLICY
'   Does not handle errors; errors from the callees are not caught here.
'
' DEPENDENCIES
'   TenorKey, KeyIndex, AddKey (CORE_Util); GrowStore.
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
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_SBM.AddRiskFactor"

    Dim FactorKey               As String        'Key of the risk factor
    Dim FactorIndex             As Long          'Index of the risk factor in the store

'-------------------------------------------------------------------------------
' FIND RISK FACTOR
'-------------------------------------------------------------------------------
    'Build the key that identifies the risk factor
        FactorKey = rc & "|" & bucket & "|" & qual & "|" & subType & "|" & TenorKey(t1) & "|" & TenorKey(t2) & _
            "|" & rwKey
    'Look the key up
        FactorIndex = KeyIndex(mKeys, FactorKey)

'-------------------------------------------------------------------------------
' ADD RISK FACTOR
'-------------------------------------------------------------------------------
    'Append a new entry with zero amounts when the key is not stored yet
        If FactorIndex = 0 Then
            mN = mN + 1
            If mN > UBound(mRC) Then GrowStore
            FactorIndex = mN
            mRC(FactorIndex) = rc
            mBucket(FactorIndex) = bucket
            mQual(FactorIndex) = qual
            mSub(FactorIndex) = subType
            mT1(FactorIndex) = t1
            mT2(FactorIndex) = t2
            mRWKey(FactorIndex) = rwKey
            mA1(FactorIndex) = 0#
            mA2(FactorIndex) = 0#
            AddKey mKeys, FactorKey, FactorIndex
        End If

'-------------------------------------------------------------------------------
' NET AMOUNTS
'-------------------------------------------------------------------------------
    'Add the amounts to the entry
        mA1(FactorIndex) = mA1(FactorIndex) + a1
        mA2(FactorIndex) = mA2(FactorIndex) + a2

End Sub

'
'-------------------------------------------------------------------------------
'
'                         INPUT LOADING AND VALIDATION
'
'-------------------------------------------------------------------------------
'

Private Function ValidateCommon( _
    ByVal rc As String, _
    ByRef bucket As String, _
    ByVal src As String, _
    ByVal ref As String) As Boolean
'
'-------------------------------------------------------------------------------
'                        VALIDATE RISK CLASS AND BUCKET
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks the risk class and the bucket of an input row and logs the reason when the row is
'   rejected.
'
' WHY THIS EXISTS
'   The delta, vega and curvature loaders share these checks.
'
' INPUTS
'   rc
'     Risk class code read from the row
'
'   bucket
'     Bucket label read from the row; a GIRR or FX code that CURRENCY_MAP reads as a
'     currency is replaced with that currency
'
'   src
'     Source reference for the Log message (sheet and row)
'
'   ref
'     ID of the row, for the Log message
'
' RETURNS
'   True when the row passes the checks; False when it is rejected.
'
' BEHAVIOR
'   Rejects, in this order:
'     - an unknown risk class
'     - a GIRR or FX bucket that CURRENCY_MAP gives to a commodity bucket, such as gold
'       (#640)
'   Then replaces a GIRR or FX code that CURRENCY_MAP reads as a currency with that
'   currency, such as CNH with CNY, and counts it (NoteMappedCode). Then rejects:
'     - a bucket that IsValidBucket does not accept for the risk class
'     - an FX bucket equal to the reporting currency
'
' ERROR POLICY
'   Does not raise. Each rejection is logged as ERROR with the text row skipped.
'
' DEPENDENCIES
'   IsValidBucket, ReportingCcy, MappedCurrency, MappedCommodityBucket (CORE_Params);
'   LogMessage (CORE_Util); NoteMappedCode.
'
' NOTES
'   A precious metal is a commodity (CRR Article 325as, Table 9): the row is skipped and
'   not moved to the commodity risk class, which the bank enters as a COM row. The
'   mapped currency is the one the risk weights, the specified currencies and the pairs
'   are read on. The qualifier of a GIRR row keeps its curve, so distinct curves of CNH
'   and CNY stay distinct risk factors.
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
    Const PROC_NAME             As String = "CORE_SBM.ValidateCommon"

    Dim CommodityBucket         As String       'Commodity bucket the map gives to the bucket, if any
    Dim MappedCcy               As String       'Currency the map gives to the bucket, if any

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Reject the row until every check has passed
        ValidateCommon = False

'-------------------------------------------------------------------------------
' VALIDATE RISK CLASS
'-------------------------------------------------------------------------------
    'Accept the implemented risk classes and reject the others
        Select Case rc
            Case RC_GIRR, RC_CSR, RC_CSR_SEC, RC_CSR_CTP, RC_EQ, RC_COM, RC_FX
                ' Implemented risk classes: no rejection here
            Case Else
                LogMessage "ERROR", src, "Unknown risk class '" & rc & "'; row skipped", _
                    findingReference:=ref, findingCode:="SBM-CLASS-UNKNOWN", findingField:="RiskClass"
                Exit Function
        End Select

'-------------------------------------------------------------------------------
' MAP THE CODE
'-------------------------------------------------------------------------------
    'Reject a GIRR or FX bucket that the map gives to a commodity bucket
        If rc = RC_GIRR Or rc = RC_FX Then CommodityBucket = MappedCommodityBucket(bucket)
        If Len(CommodityBucket) > 0 Then
            LogMessage "ERROR", src, bucket & " is a commodity of bucket " & CommodityBucket & _
                " (CURRENCY_MAP, " & SH_P_GENERAL & ", CRR Article 325as, Table 9): enter it as a COM row of bucket " & _
                CommodityBucket & "; row skipped", _
                findingReference:=ref, findingCode:="SBM-METAL-INVALID", findingField:="Bucket"
            Exit Function
        End If
    'Read a GIRR or FX code that the map gives to a currency as that currency
        If rc = RC_GIRR Or rc = RC_FX Then MappedCcy = MappedCurrency(bucket)
        If Len(MappedCcy) > 0 Then
            NoteMappedCode bucket, MappedCcy, rc, src
            bucket = MappedCcy
        End If

'-------------------------------------------------------------------------------
' VALIDATE BUCKET
'-------------------------------------------------------------------------------
    'Reject a bucket that is not valid for the risk class
        If Not IsValidBucket(rc, bucket) Then
            LogMessage "ERROR", src, "Invalid bucket '" & bucket & "' for " & rc & "; row skipped", _
                findingReference:=ref, findingCode:="SBM-BUCKET-INVALID", findingField:="Bucket"
            Exit Function
        End If
    'Reject an FX bucket equal to the reporting currency
        If rc = RC_FX And bucket = ReportingCcy() Then
            LogMessage "ERROR", src, "FX bucket equals the reporting currency " & bucket & "; row skipped", _
                findingReference:=ref, findingCode:="SBM-FX-REPORTING-CCY", findingField:="Bucket"
            Exit Function
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Accept the row
        ValidateCommon = True

End Function

Private Sub ResetMappedCodes()

'
'-------------------------------------------------------------------------------
'                            FORGET THE MAPPED CODES
'-------------------------------------------------------------------------------
' PURPOSE
'   Empties the list of the codes that CURRENCY_MAP read as a currency.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RESET
'-------------------------------------------------------------------------------
    'Start a new list of codes
        Set mMapCodes = New Collection
        mMapCodeN = 0

End Sub

Private Sub NoteMappedCode( _
    ByVal code As String, _
    ByVal ccy As String, _
    ByVal rc As String, _
    ByVal src As String)
'
'-------------------------------------------------------------------------------
'                     COUNT A ROW THAT NAMED A MAPPED CODE
'-------------------------------------------------------------------------------
' PURPOSE
'   Counts a GIRR or FX row whose bucket CURRENCY_MAP read as a currency, with the input
'   sheet of the row.
'
' WHY THIS EXISTS
'   The log says once per code, for a run or a validation, which currency the code was
'   read as and on how many rows (#640).
'
' INPUTS
'   code
'     Code read from the bucket of the row
'
'   ccy
'     Currency the map gives to the code
'
'   rc
'     Risk class of the row, GIRR or FX
'
'   src
'     Source reference of the row, the input sheet and the row
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Adds the code to the list the first time it is seen, then adds one row, the input
'   sheet when it is new for the code, and notes a GIRR row.
'
' ERROR POLICY
'   None of its own.
'
' DEPENDENCIES
'   KeyIndex, AddKey (CORE_Util); RC_GIRR (CORE_Config).
'
' NOTES
'   The list holds a few codes, so it grows by one entry at a time. A new
'   entry is cleared field by field: ReDim Preserve keeps the values of an
'   earlier run or validation in the same session.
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
    Const PROC_NAME             As String = "CORE_SBM.NoteMappedCode"

    Dim CodeIndex               As Long         'Position of the code in the list
    Dim SheetName               As String       'Input sheet of the row
    Dim RowPosition             As Long         'Position of " row " in the source reference

'-------------------------------------------------------------------------------
' FIND THE CODE
'-------------------------------------------------------------------------------
    'Add the code to the list the first time it is seen, with no rows yet
        CodeIndex = KeyIndex(mMapCodes, code)
        If CodeIndex = 0 Then
            mMapCodeN = mMapCodeN + 1
            CodeIndex = mMapCodeN
            ReDim Preserve mMapCode(1 To CodeIndex)
            ReDim Preserve mMapTo(1 To CodeIndex)
            ReDim Preserve mMapRows(1 To CodeIndex)
            ReDim Preserve mMapSheets(1 To CodeIndex)
            ReDim Preserve mMapGirr(1 To CodeIndex)
            mMapCode(CodeIndex) = code
            mMapTo(CodeIndex) = ccy
            mMapRows(CodeIndex) = 0
            mMapSheets(CodeIndex) = vbNullString
            mMapGirr(CodeIndex) = False
            AddKey mMapCodes, code, CodeIndex
        End If

'-------------------------------------------------------------------------------
' COUNT THE ROW
'-------------------------------------------------------------------------------
    'Read the input sheet of the row from its source reference
        SheetName = src
        RowPosition = InStr(1, src, " row ", BINARY_COMPARE)
        If RowPosition > 0 Then SheetName = Left$(src, RowPosition - 1)
    'Count the row, its sheet when it is new for the code and a GIRR row
        mMapRows(CodeIndex) = mMapRows(CodeIndex) + 1
        If Len(mMapSheets(CodeIndex)) = 0 Then
            mMapSheets(CodeIndex) = SheetName
        ElseIf InStr(1, ", " & mMapSheets(CodeIndex) & ", ", ", " & SheetName & ", ", BINARY_COMPARE) = 0 Then
            mMapSheets(CodeIndex) = mMapSheets(CodeIndex) & ", " & SheetName
        End If
        If rc = RC_GIRR Then mMapGirr(CodeIndex) = True

End Sub

Private Sub LogMappedCodes()

'
'-------------------------------------------------------------------------------
'                             LOG THE MAPPED CODES
'-------------------------------------------------------------------------------
' PURPOSE
'   Logs one INFO line per code that CURRENCY_MAP read as a currency in the run or the
'   validation, with the currency, the number of rows and their input sheets.
'
' WHY THIS EXISTS
'   A mapped code changes no figure of a row by itself, but it joins the risk factors of
'   the currency, so the log records it once per code rather than once per row (#640).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   For each code of the list, in the order the rows named them, logs SBM-CCY-MAPPED
'   with the code as reference. The line of a code that a GIRR row named adds that the
'   curves keep their qualifier.
'
' ERROR POLICY
'   None of its own.
'
' DEPENDENCIES
'   LogMessage (CORE_Util); SH_P_GENERAL (CORE_Config).
'
' NOTES
'   A mapped row is counted when its bucket is read, so a row that a later check skips
'   is counted too.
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
    Const PROC_NAME             As String = "CORE_SBM.LogMappedCodes"

    Dim CodeIndex               As Long         'Code being logged
    Dim CurveNote               As String       'Note on the GIRR curves, blank without a GIRR row

'-------------------------------------------------------------------------------
' LOG THE CODES
'-------------------------------------------------------------------------------
    'Log one line per code
        For CodeIndex = 1 To mMapCodeN
            CurveNote = vbNullString
            If mMapGirr(CodeIndex) Then CurveNote = "; GIRR curves keep their qualifier, so distinct curves stay distinct"
            LogMessage "INFO", mMapSheets(CodeIndex), mMapCode(CodeIndex) & " is read as " & mMapTo(CodeIndex) & _
                " (CURRENCY_MAP, " & SH_P_GENERAL & ") on " & mMapRows(CodeIndex) & " rows" & CurveNote, _
                findingReference:=mMapCode(CodeIndex), findingCode:="SBM-CCY-MAPPED", findingField:="Bucket"
        Next CodeIndex

End Sub

Private Sub LoadDelta( _
    ByRef inputRows As Variant, _
    ByVal rowCount As Long)
'
'-------------------------------------------------------------------------------
'                              LOAD THE DELTA ROWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Loads the delta sensitivities of In_Delta into the risk factor store and computes their
'   weighted sensitivities.
'
' WHY THIS EXISTS
'   The delta capital is calculated from netted, validated and weighted risk factors.
'
' INPUTS
'   inputRows
'     Rows of In_Delta as CORE_Input.ReadInputRows returns them: an array (1 To
'     rowCount, 1 To SBM_DELTA_COLUMNS); it is not read when rowCount is 0
'
'   rowCount
'     Number of rows of inputRows
'
' RETURNS
'   Nothing. The risk factors are left in the module store.
'
' BEHAVIOR
'   Resets the store, then reads the rows of inputRows; row 1 is the first data row of
'   the sheet. For each row:
'     - reads the risk class (column 2), bucket (3), qualifier (4) and sub-type (5), and
'       checks them with ValidateCommon
'     - rejects a sensitivity (column 7) that is not numeric and a tenor (column 6) that is
'       neither blank nor numeric
'     - per risk class: defaults and checks the sub-type, checks the tenor against the
'       regulatory vertices (GIRR yield, CSR and commodity) or sets it to 0 (GIRR inflation
'       and cross-currency basis, equity); FX takes no sub-type and uses the bucket as
'       qualifier
'     - GIRR inflation: uses the bucket as qualifier when the parameters set one inflation
'       risk factor per currency, so the rows of a currency net whatever their curve
'     - GIRR cross-currency basis: rejects a qualifier that is not an admitted basis
'     - CSR: rejects the number of a bucket that has sub-buckets (bucket 10 of CRR Article
'       325ah, Table 4), keeps the label of the row for the risk weight and aggregates the
'       row in its bucket (10A and 10B in bucket 10)
'     - CSR securitization (non-ACTP): checks the sub-type (BOND or CDS, the curve) and the
'       tenor as CSR does; the qualifier is the tranche (CRR Article 325n(5)(a))
'     - CSR securitization (ACTP): checks the sub-type and the tenor as CSR does; the
'       qualifier is the issuer of an underlying exposure (Article 325n(3)(a))
'     - commodity: moves a tenor of 0 to the vertex the parameters name for a spot
'       sensitivity, with a warning, before the tenor is checked
'     - rejects a row without a qualifier
'     - adds the valid row as a risk factor, which nets identical ones, and counts a
'       rejected row with CountRejectedRows (#640)
'   After the rows, sets the weighted sensitivity of each risk factor to its delta risk
'   weight times its amount.
'
' ERROR POLICY
'   Invalid rows are logged as ERROR, skipped and counted as rejected, never taken as
'   zero. Errors from the callees (for example a missing parameter) are not handled here.
'
' DEPENDENCIES
'   IsNumber, IsBlankOrNumber, ToText, ToDouble, BucketLabel, RowId, LogMessage,
'   CountRejectedRows (CORE_Util); LAYOUT_FIRST_DATA_ROW (CORE_Config); IsValidGirrTenor,
'   IsValidCsrTenor, IsValidComTenor, ComSpotVertex, CsrHasRiskWeight, CsrSubBuckets,
'   CsrBucketOf, GirrInflationPerCurrency, GirrXccyBaseAdmitted, GirrXccyBases
'   (CORE_Params); ResetStore, ValidateCommon, AddRiskFactor, DeltaRiskWeight.
'
' NOTES
'   The granularity of the inflation risk factor and the admitted bases are parameters of
'   P_GIRR; their CRR values follow Article 325l(5) and (6). The vertex of a commodity
'   spot sensitivity is a parameter of P_COM: Article 325p(2) has no 0-year vertex. Two
'   securitization rows with the same qualifier are the same tranche: the test of more
'   than 80% overlap in notional terms (Article 325an(1)) is the bank's when it fills the
'   qualifier.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-23
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_SBM.LoadDelta"

    Dim Index                   As Long          'Row of inputRows being read
    Dim RowIndex                As Long          'Sheet row being read, then risk factor index
    Dim Source                  As String        'Row reference for the Log
    Dim Reference               As String        'ID of the row, for the Log
    Dim RiskClass               As String        'Risk class of the row
    Dim Bucket                  As String        'Bucket of the row
    Dim Qualifier               As String        'Qualifier of the row
    Dim SubType                 As String        'Sub-type of the row
    Dim Tenor                   As Double        'Tenor of the row in years
    Dim RowIsValid              As Boolean       'True while the row is usable
    Dim RiskWeightKey           As String        'CSR: bucket or sub-bucket label of the risk weight

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Empty the risk factor store
        ResetStore

'-------------------------------------------------------------------------------
' READ AND VALIDATE ROWS
'-------------------------------------------------------------------------------
    'Validate each row; every finding names the sheet row and the ID of the row
        For Index = 1 To rowCount
            RowIndex = LAYOUT_FIRST_DATA_ROW + Index - 1
            Source = SH_IN_DELTA & " row " & RowIndex
            Reference = RowId(inputRows(Index, 1))
            RiskClass = ToText(inputRows(Index, 2))
            Bucket = BucketLabel(inputRows(Index, 3))
            Qualifier = ToText(inputRows(Index, 4))
            SubType = ToText(inputRows(Index, 5))
            RiskWeightKey = vbNullString
            RowIsValid = ValidateCommon(RiskClass, Bucket, Source, Reference)
            If RowIsValid And Not IsNumber(inputRows(Index, 7)) Then
                LogMessage "ERROR", Source, "Sensitivity is not numeric; row skipped", _
                    findingReference:=Reference, findingCode:="SBM-DELTA-NOT-NUMERIC", findingField:="Sensitivity"
                RowIsValid = False
            End If
            If RowIsValid And Not IsBlankOrNumber(inputRows(Index, 6)) Then
                LogMessage "ERROR", Source, "Tenor is not numeric; row skipped", _
                    findingReference:=Reference, findingCode:="SBM-TENOR-NOT-NUMERIC", findingField:="Tenor"
                RowIsValid = False
            End If
            If RowIsValid Then
                Tenor = ToDouble(inputRows(Index, 6), 0#)
                Select Case RiskClass
                    Case RC_GIRR
                        If SubType = vbNullString Then SubType = "YIELD"
                        Select Case SubType
                            Case "YIELD"
                                If Not IsValidGirrTenor(Tenor) Then
                                    LogMessage "ERROR", Source, "GIRR tenor " & Tenor & " is not a regulatory vertex; row skipped", _
                                        findingReference:=Reference, findingCode:="SBM-GIRR-TENOR", findingField:="Tenor"
                                    RowIsValid = False
                                End If
                            Case "INFLATION"
                                Tenor = 0#
                                ' One risk factor per currency: the curve name is not part of the key
                                If GirrInflationPerCurrency() Then Qualifier = Bucket
                            Case "XCCY"
                                Tenor = 0#
                                If Not GirrXccyBaseAdmitted(Qualifier) Then
                                    LogMessage "ERROR", Source, "GIRR cross-currency basis takes the currency its basis is over as qualifier (" & _
                                        GirrXccyBases() & "); row skipped", _
                                        findingReference:=Reference, findingCode:="SBM-GIRR-XCCY-BASE", findingField:="Qualifier"
                                    RowIsValid = False
                                ElseIf Qualifier = Bucket Then
                                    ' A basis of a currency over itself has no meaning
                                    LogMessage "ERROR", Source, "GIRR cross-currency basis of " & Bucket & " is over its own currency; row skipped", _
                                        findingReference:=Reference, findingCode:="SBM-GIRR-XCCY-OWN", findingField:="Qualifier"
                                    RowIsValid = False
                                End If
                            Case Else
                                LogMessage "ERROR", Source, "GIRR sub-type must be YIELD, INFLATION or XCCY; row skipped", _
                                    findingReference:=Reference, findingCode:="SBM-GIRR-SUBTYPE", findingField:="SubType"
                                RowIsValid = False
                        End Select
                    Case RC_CSR
                        If SubType = vbNullString Then SubType = "BOND"
                        If SubType <> "BOND" And SubType <> "CDS" Then
                            LogMessage "ERROR", Source, "CSR sub-type must be BOND or CDS; row skipped", _
                                findingReference:=Reference, findingCode:="SBM-CSR-SUBTYPE", findingField:="SubType"
                            RowIsValid = False
                        ElseIf Not IsValidCsrTenor(Tenor) Then
                            LogMessage "ERROR", Source, "CSR tenor " & Tenor & " is not a regulatory vertex; row skipped", _
                                findingReference:=Reference, findingCode:="SBM-CSR-TENOR", findingField:="Tenor"
                            RowIsValid = False
                        ElseIf Not CsrHasRiskWeight(Bucket) Then
                            LogMessage "ERROR", Source, "CSR bucket " & Bucket & " has one risk weight per credit " & _
                                "quality step: enter its sub-bucket (" & CsrSubBuckets(Bucket) & "); row skipped", _
                                findingReference:=Reference, findingCode:="SBM-CSR-SUBBUCKET", findingField:="Bucket"
                            RowIsValid = False
                        Else
                            RiskWeightKey = Bucket
                            Bucket = CsrBucketOf(Bucket)
                        End If
                    Case RC_CSR_SEC, RC_CSR_CTP
                        ' The qualifier is the tranche (non-ACTP) or the issuer of an underlying
                        ' exposure (ACTP); the risk weight is the same for every tenor
                        If SubType = vbNullString Then SubType = "BOND"
                        If SubType <> "BOND" And SubType <> "CDS" Then
                            LogMessage "ERROR", Source, "CSR sub-type must be BOND or CDS; row skipped", _
                                findingReference:=Reference, findingCode:="SBM-CSR-SUBTYPE", findingField:="SubType"
                            RowIsValid = False
                        ElseIf Not IsValidCsrTenor(Tenor) Then
                            LogMessage "ERROR", Source, "CSR tenor " & Tenor & " is not a regulatory vertex; row skipped", _
                                findingReference:=Reference, findingCode:="SBM-CSR-TENOR", findingField:="Tenor"
                            RowIsValid = False
                        End If
                    Case RC_EQ
                        If SubType = vbNullString Then SubType = "SPOT"
                        If SubType <> "SPOT" And SubType <> "REPO" Then
                            LogMessage "ERROR", Source, "Equity sub-type must be SPOT or REPO; row skipped", _
                                findingReference:=Reference, findingCode:="SBM-EQ-SUBTYPE", findingField:="SubType"
                            RowIsValid = False
                        End If
                        Tenor = 0#
                    Case RC_COM
                        ' A spot sensitivity takes the vertex the parameters name for it, or stays at 0
                        ' under the MAR treatment of COM_SPOT_TENOR (#669)
                        If Tenor = 0# And ComSpotVertex() <> 0# Then
                            Tenor = ComSpotVertex()
                            LogMessage "WARN", Source, "Commodity tenor 0 is assigned to the " & Tenor & "-year vertex", _
                                findingReference:=Reference, findingCode:="SBM-COM-SPOT-VERTEX", findingField:="Tenor"
                        End If
                        If Not IsValidComTenor(Tenor) Then
                            LogMessage "ERROR", Source, "Commodity tenor " & Tenor & " is not a regulatory vertex; row skipped", _
                                findingReference:=Reference, findingCode:="SBM-COM-TENOR", findingField:="Tenor"
                            RowIsValid = False
                        End If
                    Case RC_FX
                        If SubType <> vbNullString Then
                            LogMessage "ERROR", Source, "FX takes no sub-type; row skipped", _
                                findingReference:=Reference, findingCode:="SBM-FX-SUBTYPE", findingField:="SubType"
                            RowIsValid = False
                        End If
                        Qualifier = Bucket
                        SubType = vbNullString
                        Tenor = 0#
                    Case Else
                        ' Any other value: nothing is done
                End Select
                If RowIsValid And Qualifier = vbNullString Then
                    LogMessage "ERROR", Source, "Qualifier (curve, issuer or commodity) is required; row skipped", _
                        findingReference:=Reference, findingCode:="SBM-QUALIFIER-REQUIRED", findingField:="Qualifier"
                    RowIsValid = False
                End If
            End If
            If RowIsValid Then
                AddRiskFactor RiskClass, Bucket, Qualifier, SubType, Tenor, 0#, _
                    ToDouble(inputRows(Index, 7), 0#), 0#, RiskWeightKey
            Else
                CountRejectedRows 1
            End If
        Next Index

'-------------------------------------------------------------------------------
' WEIGHT SENSITIVITIES
'-------------------------------------------------------------------------------
    'Weight each risk factor by its delta risk weight
        For RowIndex = 1 To mN
            mWS(RowIndex) = DeltaRiskWeight(RowIndex) * mA1(RowIndex)
        Next RowIndex

End Sub

Private Function DeltaRiskWeight(ByVal i As Long) As Double

'
'-------------------------------------------------------------------------------
'                         RETURN THE DELTA RISK WEIGHT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the delta risk weight of one risk factor of the store.
'
' WHY THIS EXISTS
'   The weighted sensitivity of each risk factor needs its risk weight, which each risk
'   class reads from its own parameters.
'
' INPUTS
'   i
'     Index of the risk factor in the store
'
' RETURNS
'   The risk weight of the risk factor, from CORE_Params; 0 when its risk class is none of
'   the seven handled.
'
' BEHAVIOR
'   Selects the risk weight function by risk class: GirrRiskWeight (bucket, sub-type and
'   tenor), CsrRiskWeight (bucket or sub-bucket label of the row), CsrSecRiskWeight
'   (bucket), CsrCtpRiskWeight (bucket), EqRiskWeight (bucket and sub-type), ComRiskWeight, FxRiskWeight.
'
' ERROR POLICY
'   None of its own: an error of a risk weight function raises to the caller.
'
' DEPENDENCIES
'   GirrRiskWeight, CsrRiskWeight, CsrSecRiskWeight, CsrCtpRiskWeight, EqRiskWeight,
'   ComRiskWeight, FxRiskWeight (CORE_Params); RC_* (CORE_Config); the store of this module.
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
    'Pick the risk weight by risk class
        Select Case mRC(i)
            Case RC_GIRR
                DeltaRiskWeight = GirrRiskWeight(mBucket(i), mSub(i), mT1(i))
            Case RC_CSR
                DeltaRiskWeight = CsrRiskWeight(mRWKey(i))
            Case RC_CSR_SEC
                DeltaRiskWeight = CsrSecRiskWeight(mBucket(i))
            Case RC_CSR_CTP
                DeltaRiskWeight = CsrCtpRiskWeight(mBucket(i))
            Case RC_EQ
                DeltaRiskWeight = EqRiskWeight(mBucket(i), mSub(i))
            Case RC_COM
                DeltaRiskWeight = ComRiskWeight(mBucket(i))
            Case RC_FX
                DeltaRiskWeight = FxRiskWeight(mBucket(i))
            Case Else
                ' Any other value: nothing is done
        End Select

End Function

Private Function IsNameSubType( _
    ByVal rc As String, _
    ByVal subType As String, _
    ByVal src As String, _
    ByVal ref As String, _
    ByVal kind As String) As Boolean
'
'-------------------------------------------------------------------------------
'                     VALIDATE A VEGA OR CURVATURE SUB-TYPE
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks that the sub-type of a vega or curvature row is one the delta sub-types allow
'   for the same risk factor.
'
' WHY THIS EXISTS
'   Vega and curvature take the sub-types of the delta that are the same risk factor:
'   the bond or CDS curve of a CSR issuer, and the equity spot price. Equity repo
'   rates have no vega or curvature (CRR Article 325o(3) and (4)); a commodity sub-type is
'   the delivery location and stays free text.
'
' INPUTS
'   rc
'     Risk class code
'
'   subType
'     Sub-type read from the row
'
'   src
'     Source reference for the Log message
'
'   ref
'     ID of the row, for the Log message
'
'   kind
'     Component name used in the message (vega or curvature)
'
' RETURNS
'   True when the sub-type is accepted; False when the row is rejected.
'
' BEHAVIOR
'   For CSR and CSR securitization accepts a blank sub-type, BOND or CDS. For equity
'   accepts a blank sub-type or SPOT. Any other risk class is accepted.
'
' ERROR POLICY
'   Does not raise. A rejection is logged as ERROR with the text row skipped.
'
' DEPENDENCIES
'   LogMessage (CORE_Util).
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
' INITIALIZE
'-------------------------------------------------------------------------------
    'Accept the sub-type until a check rejects it
        IsNameSubType = True

'-------------------------------------------------------------------------------
' VALIDATE SUB-TYPE
'-------------------------------------------------------------------------------
    'Check the sub-type by risk class
        Select Case rc
            Case RC_CSR, RC_CSR_SEC, RC_CSR_CTP
                If subType <> vbNullString And subType <> "BOND" And subType <> "CDS" Then
                    LogMessage "ERROR", src, "CSR " & kind & " sub-type must be BOND, CDS or none; row skipped", _
                        findingReference:=ref, findingCode:="SBM-CSR-SUBTYPE", findingField:="SubType"
                    IsNameSubType = False
                End If
            Case RC_EQ
                If subType <> vbNullString And subType <> "SPOT" Then
                    LogMessage "ERROR", src, "Equity " & kind & " takes sub-type SPOT or none: repo rates have no " & _
                        kind & "; row skipped", _
                        findingReference:=ref, findingCode:="SBM-EQ-SUBTYPE", findingField:="SubType"
                    IsNameSubType = False
                End If
            Case Else
                ' Any other value: nothing is done
        End Select

End Function

Private Sub LoadVega( _
    ByRef inputRows As Variant, _
    ByVal rowCount As Long)
'
'-------------------------------------------------------------------------------
'                              LOAD THE VEGA ROWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Loads the vega sensitivities of In_Vega into the risk factor store and computes their
'   weighted sensitivities.
'
' WHY THIS EXISTS
'   The vega capital is calculated from netted, validated and weighted risk factors.
'
' INPUTS
'   inputRows
'     Rows of In_Vega as CORE_Input.ReadInputRows returns them: an array (1 To
'     rowCount, 1 To SBM_VEGA_COLUMNS); it is not read when rowCount is 0
'
'   rowCount
'     Number of rows of inputRows
'
' RETURNS
'   Nothing. The risk factors are left in the module store.
'
' BEHAVIOR
'   Resets the store, then reads the rows of inputRows; row 1 is the first data row of
'   the sheet. For each row:
'     - reads the risk class (column 2), bucket (3), qualifier (4) and sub-type (5), and
'       checks them with ValidateCommon; a CSR sub-bucket (10A, 10B) is read as its bucket
'     - rejects a vega sensitivity (column 8) that is not numeric, an option (6) or underlying
'       (7) maturity that is neither blank nor numeric, and an option maturity that is not
'       a regulatory vertex
'     - per risk class: GIRR yield keys the risk factor by option and underlying maturity
'       (checked against the vertices) and clears the qualifier; GIRR inflation and
'       cross-currency basis take the option maturity only, with the qualifier of the
'       delta risk factor (the bucket for one inflation risk factor per currency, an
'       admitted basis for the cross-currency basis); CSR, CSR securitization, equity and
'       commodity check the sub-type with IsNameSubType and drop it; FX takes no sub-type
'       and uses the bucket as qualifier
'     - rejects a row without a qualifier, except for GIRR
'     - adds the valid row as a risk factor, which nets identical ones, and counts a
'       rejected row with CountRejectedRows (#640)
'   After the rows, sets the weighted sensitivity of each risk factor to its vega risk
'   weight times its amount.
'
' ERROR POLICY
'   Invalid rows are logged as ERROR, skipped and counted as rejected, never taken as
'   zero. Errors from the callees (for example a missing parameter) are not handled here.
'
' DEPENDENCIES
'   IsBlank, IsNumber, IsBlankOrNumber, ToText, ToDouble, BucketLabel, RowId, LogMessage,
'   CountRejectedRows (CORE_Util); LAYOUT_FIRST_DATA_ROW (CORE_Config);
'   IsValidVegaMaturity, VegaRiskWeight, CsrBucketOf, GirrInflationPerCurrency,
'   GirrXccyBaseAdmitted, GirrXccyBases (CORE_Params); ResetStore, ValidateCommon,
'   IsNameSubType, AddRiskFactor.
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
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_SBM.LoadVega"

    Dim Index                   As Long          'Row of inputRows being read
    Dim RowIndex                As Long          'Sheet row being read, then risk factor index
    Dim Source                  As String        'Row reference for the Log
    Dim Reference               As String        'ID of the row, for the Log
    Dim RiskClass               As String        'Risk class of the row
    Dim Bucket                  As String        'Bucket of the row
    Dim Qualifier               As String        'Qualifier of the row
    Dim SubType                 As String        'Sub-type of the row
    Dim OptionMaturity          As Double        'Option maturity of the row in years
    Dim UnderlyingMaturity      As Double        'Underlying maturity of the row in years
    Dim RowIsValid              As Boolean       'True while the row is usable

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Empty the risk factor store
        ResetStore

'-------------------------------------------------------------------------------
' READ AND VALIDATE ROWS
'-------------------------------------------------------------------------------
    'Validate each row; every finding names the sheet row and the ID of the row
        For Index = 1 To rowCount
            RowIndex = LAYOUT_FIRST_DATA_ROW + Index - 1
            Source = SH_IN_VEGA & " row " & RowIndex
            Reference = RowId(inputRows(Index, 1))
            RiskClass = ToText(inputRows(Index, 2))
            Bucket = BucketLabel(inputRows(Index, 3))
            Qualifier = ToText(inputRows(Index, 4))
            SubType = ToText(inputRows(Index, 5))
            RowIsValid = ValidateCommon(RiskClass, Bucket, Source, Reference)
            ' A CSR sub-bucket (10A, 10B) differs only in its delta risk weight: use its bucket
            If RowIsValid And RiskClass = RC_CSR Then Bucket = CsrBucketOf(Bucket)
            If RowIsValid And Not IsNumber(inputRows(Index, 8)) Then
                LogMessage "ERROR", Source, "Vega sensitivity is not numeric; row skipped", _
                    findingReference:=Reference, findingCode:="SBM-VEGA-NOT-NUMERIC", findingField:="Sensitivity"
                RowIsValid = False
            End If
            If RowIsValid And Not (IsBlankOrNumber(inputRows(Index, 6)) And _
                IsBlankOrNumber(inputRows(Index, 7))) Then
                LogMessage "ERROR", Source, "Option or underlying maturity is not numeric; row skipped", _
                    findingReference:=Reference, findingCode:="SBM-MATURITY-NOT-NUMERIC", _
                    findingField:=IIf(IsBlankOrNumber(inputRows(Index, 6)), "UnderlyingMaturity", "OptionMaturity")
                RowIsValid = False
            End If
            If RowIsValid Then
                OptionMaturity = ToDouble(inputRows(Index, 6), 0#)
                UnderlyingMaturity = ToDouble(inputRows(Index, 7), 0#)
            End If
            If RowIsValid And Not IsValidVegaMaturity(OptionMaturity) Then
                LogMessage "ERROR", Source, "Option maturity " & OptionMaturity & " is not a regulatory vertex; row skipped", _
                    findingReference:=Reference, findingCode:="SBM-OPTION-MATURITY", findingField:="OptionMaturity"
                RowIsValid = False
            End If
            If RowIsValid Then
                Select Case RiskClass
                    Case RC_GIRR
                        If SubType = vbNullString Then SubType = "YIELD"
                        Select Case SubType
                            Case "YIELD"
                                ' One vega surface per currency: option x underlying maturity
                                If Not IsValidVegaMaturity(UnderlyingMaturity) Then
                                    LogMessage "ERROR", Source, "GIRR underlying maturity " & UnderlyingMaturity & " is not a regulatory vertex; row skipped", _
                                        findingReference:=Reference, findingCode:="SBM-UNDERLYING-MATURITY", findingField:="UnderlyingMaturity"
                                    RowIsValid = False
                                End If
                                Qualifier = vbNullString
                            Case "INFLATION", "XCCY"
                                ' Inflation and cross-currency basis vega: the option
                                ' maturity only, with the qualifier of the delta risk factor
                                If Not IsBlank(inputRows(Index, 7)) Then
                                    LogMessage "ERROR", Source, "GIRR " & SubType & " vega takes no underlying maturity; row skipped", _
                                        findingReference:=Reference, findingCode:="SBM-UNDERLYING-MATURITY", findingField:="UnderlyingMaturity"
                                    RowIsValid = False
                                End If
                                UnderlyingMaturity = 0#
                                If SubType = "INFLATION" Then
                                    If GirrInflationPerCurrency() Then Qualifier = Bucket
                                ElseIf RowIsValid Then
                                    If Not GirrXccyBaseAdmitted(Qualifier) Then
                                        LogMessage "ERROR", Source, "GIRR cross-currency basis takes the currency its basis is over as qualifier (" & _
                                            GirrXccyBases() & "); row skipped", _
                                            findingReference:=Reference, findingCode:="SBM-GIRR-XCCY-BASE", findingField:="Qualifier"
                                        RowIsValid = False
                                    ElseIf Qualifier = Bucket Then
                                        ' A basis of a currency over itself has no meaning
                                        LogMessage "ERROR", Source, "GIRR cross-currency basis of " & Bucket & " is over its own currency; row skipped", _
                                            findingReference:=Reference, findingCode:="SBM-GIRR-XCCY-OWN", findingField:="Qualifier"
                                        RowIsValid = False
                                    End If
                                End If
                            Case Else
                                LogMessage "ERROR", Source, "GIRR sub-type must be YIELD, INFLATION or XCCY; row skipped", _
                                    findingReference:=Reference, findingCode:="SBM-GIRR-SUBTYPE", findingField:="SubType"
                                RowIsValid = False
                        End Select
                    Case RC_CSR, RC_CSR_SEC, RC_CSR_CTP, RC_EQ, RC_COM
                        ' Vega risk factors are the underlying name and the option
                        ' maturity: no bond/CDS basis or delivery location (CRR Articles
                        ' 325m(2), 325o(3) and 325p(3))
                        If Not IsNameSubType(RiskClass, SubType, Source, Reference, "vega") Then RowIsValid = False
                        SubType = vbNullString
                        UnderlyingMaturity = 0#
                    Case RC_FX
                        If SubType <> vbNullString Then
                            LogMessage "ERROR", Source, "FX takes no sub-type; row skipped", _
                                findingReference:=Reference, findingCode:="SBM-FX-SUBTYPE", findingField:="SubType"
                            RowIsValid = False
                        End If
                        Qualifier = Bucket
                        SubType = vbNullString
                        UnderlyingMaturity = 0#
                    Case Else
                        ' Any other value: nothing is done
                End Select
                If RowIsValid And Qualifier = vbNullString And RiskClass <> RC_GIRR Then
                    LogMessage "ERROR", Source, "Qualifier (issuer or commodity) is required; row skipped", _
                        findingReference:=Reference, findingCode:="SBM-QUALIFIER-REQUIRED", findingField:="Qualifier"
                    RowIsValid = False
                End If
            End If
            If RowIsValid Then
                AddRiskFactor RiskClass, Bucket, Qualifier, SubType, OptionMaturity, UnderlyingMaturity, _
                    ToDouble(inputRows(Index, 8), 0#), 0#, vbNullString
            Else
                CountRejectedRows 1
            End If
        Next Index

'-------------------------------------------------------------------------------
' WEIGHT SENSITIVITIES
'-------------------------------------------------------------------------------
    'Weight each risk factor by its vega risk weight
        For RowIndex = 1 To mN
            mWS(RowIndex) = VegaRiskWeight(mRC(RowIndex), mBucket(RowIndex)) * mA1(RowIndex)
        Next RowIndex

End Sub

Private Sub LoadCurvature( _
    ByRef inputRows As Variant, _
    ByVal rowCount As Long)
'
'-------------------------------------------------------------------------------
'                            LOAD THE CURVATURE ROWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Loads the curvature risk positions (CVR up and CVR down) of In_Curvature into the risk
'   factor store.
'
' WHY THIS EXISTS
'   The curvature capital is calculated from netted and validated risk factors.
'
' INPUTS
'   inputRows
'     Rows of In_Curvature as CORE_Input.ReadInputRows returns them: an array (1 To
'     rowCount, 1 To SBM_CURV_COLUMNS); it is not read when rowCount is 0
'
'   rowCount
'     Number of rows of inputRows
'
' RETURNS
'   Nothing. The risk factors are left in the module store.
'
' BEHAVIOR
'   Resets the store, then reads the rows of inputRows; row 1 is the first data row of
'   the sheet. For each row:
'     - reads the risk class (column 2), bucket (3), qualifier (4) and sub-type (5), and
'       checks them with ValidateCommon; a CSR sub-bucket (10A, 10B) is read as its bucket
'     - rejects CVR up (column 6) or CVR down (7) that is not numeric, and a reporting
'       currency flag (8) that is not TRUE, FALSE or blank; the input layer has replaced
'       a number that shows TRUE or FALSE by that flag (#144)
'     - per risk class: GIRR takes sub-type YIELD or none and one risk factor per bucket;
'       CSR, CSR securitization, equity and commodity check the sub-type with
'       IsNameSubType and drop it; FX takes no sub-type, uses the bucket as qualifier and
'       divides both amounts by FxCurvatureDivisor
'     - rejects a row without a qualifier, except for GIRR
'     - adds the valid row as a risk factor, which nets identical ones, and counts a
'       rejected row with CountRejectedRows (#640)
'
' ERROR POLICY
'   Invalid rows are logged as ERROR, skipped and counted as rejected, never taken as
'   zero. Errors from the callees (for example a missing parameter) are not handled here.
'
' DEPENDENCIES
'   IsNumber, IsBlankOrBool, ToBool, ToText, ToDouble, BucketLabel, RowId, LogMessage,
'   CountRejectedRows (CORE_Util); LAYOUT_FIRST_DATA_ROW (CORE_Config);
'   FxCurvatureDivisor, CsrBucketOf (CORE_Params); ResetStore, ValidateCommon,
'   IsNameSubType, AddRiskFactor.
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
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_SBM.LoadCurvature"

    Dim Index                   As Long          'Row of inputRows being read
    Dim RowIndex                As Long          'Sheet row being read
    Dim Source                  As String        'Row reference for the Log
    Dim Reference               As String        'ID of the row, for the Log
    Dim RiskClass               As String        'Risk class of the row
    Dim Bucket                  As String        'Bucket of the row
    Dim Qualifier               As String        'Qualifier of the row
    Dim SubType                 As String        'Sub-type of the row
    Dim CvrUp                   As Double        'Curvature risk position, up shock
    Dim CvrDown                 As Double        'Curvature risk position, down shock
    Dim RowIsValid              As Boolean       'True while the row is usable
    Dim RefersToReportingCcy    As Boolean       'Reporting currency flag of the row

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Empty the risk factor store
        ResetStore

'-------------------------------------------------------------------------------
' READ AND VALIDATE ROWS
'-------------------------------------------------------------------------------
    'Validate each row; every finding names the sheet row and the ID of the row
        For Index = 1 To rowCount
            RowIndex = LAYOUT_FIRST_DATA_ROW + Index - 1
            Source = SH_IN_CURV & " row " & RowIndex
            Reference = RowId(inputRows(Index, 1))
            RiskClass = ToText(inputRows(Index, 2))
            Bucket = BucketLabel(inputRows(Index, 3))
            Qualifier = ToText(inputRows(Index, 4))
            SubType = ToText(inputRows(Index, 5))
            RowIsValid = ValidateCommon(RiskClass, Bucket, Source, Reference)
            ' A CSR sub-bucket (10A, 10B) differs only in its delta risk weight: use its bucket
            If RowIsValid And RiskClass = RC_CSR Then Bucket = CsrBucketOf(Bucket)
            If RowIsValid And (Not IsNumber(inputRows(Index, 6)) Or _
                Not IsNumber(inputRows(Index, 7))) Then
                LogMessage "ERROR", Source, "CVR up and CVR down must both be numeric; row skipped", _
                    findingReference:=Reference, findingCode:="SBM-CVR-NOT-NUMERIC", _
                    findingField:=IIf(IsNumber(inputRows(Index, 6)), "CVR_Down", "CVR_Up")
                RowIsValid = False
            End If
            If RowIsValid And Not IsBlankOrBool(inputRows(Index, 8)) Then
                LogMessage "ERROR", Source, "References reporting ccy (RefReportingCcy) must be TRUE, FALSE or blank; row skipped", _
                    findingReference:=Reference, findingCode:="SBM-REF-REPORTING-CCY", findingField:="RefReportingCcy"
                RowIsValid = False
            End If
            If RowIsValid Then
                CvrUp = ToDouble(inputRows(Index, 6), 0#)
                CvrDown = ToDouble(inputRows(Index, 7), 0#)
                RefersToReportingCcy = ToBool(inputRows(Index, 8), False)
                Select Case RiskClass
                    Case RC_GIRR
                        ' All curves of a currency are shifted together: one risk factor
                        ' per bucket, with no inflation or cross-currency basis curvature
                        ' (CRR Article 325l(8) and (9))
                        If SubType <> vbNullString And SubType <> "YIELD" Then
                            LogMessage "ERROR", Source, "GIRR curvature takes sub-type YIELD or none: inflation and cross-currency basis have no curvature; row skipped", _
                                findingReference:=Reference, findingCode:="SBM-GIRR-SUBTYPE", findingField:="SubType"
                            RowIsValid = False
                        End If
                        Qualifier = vbNullString
                        SubType = vbNullString
                    Case RC_CSR, RC_CSR_SEC, RC_CSR_CTP, RC_EQ, RC_COM
                        ' One curvature risk factor per issuer or commodity: bond and
                        ' CDS curves, and delivery locations, are not separate (CRR Articles
                        ' 325m(4), 325o(4) and 325p(4))
                        If Not IsNameSubType(RiskClass, SubType, Source, Reference, "curvature") Then RowIsValid = False
                        SubType = vbNullString
                    Case RC_FX
                        If SubType <> vbNullString Then
                            LogMessage "ERROR", Source, "FX takes no sub-type; row skipped", _
                                findingReference:=Reference, findingCode:="SBM-FX-SUBTYPE", findingField:="SubType"
                            RowIsValid = False
                        End If
                        Qualifier = Bucket
                        SubType = vbNullString
                        CvrUp = CvrUp / FxCurvatureDivisor(RefersToReportingCcy)
                        CvrDown = CvrDown / FxCurvatureDivisor(RefersToReportingCcy)
                    Case Else
                        ' Any other value: nothing is done
                End Select
                If RowIsValid And Qualifier = vbNullString And RiskClass <> RC_GIRR Then
                    LogMessage "ERROR", Source, "Qualifier (issuer or commodity) is required; row skipped", _
                        findingReference:=Reference, findingCode:="SBM-QUALIFIER-REQUIRED", findingField:="Qualifier"
                    RowIsValid = False
                End If
            End If
            If RowIsValid Then
                AddRiskFactor RiskClass, Bucket, Qualifier, SubType, 0#, 0#, CvrUp, CvrDown, vbNullString
            Else
                CountRejectedRows 1
            End If
        Next Index

End Sub

'
'-------------------------------------------------------------------------------
'
'                         CORRELATIONS WITHIN A BUCKET
'
'-------------------------------------------------------------------------------
'

Private Function DeltaCorrelation( _
    ByVal rc As String, _
    ByVal bucket As String, _
    ByVal i As Long, _
    ByVal j As Long) As Double
'
'-------------------------------------------------------------------------------
'                         RETURN THE DELTA CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the delta correlation of two risk factors of the same bucket, for the medium
'   scenario and before the scenario transform.
'
' WHY THIS EXISTS
'   The bucket aggregation of the delta component needs the correlation of every pair
'   of risk factors.
'
' INPUTS
'   rc
'     Risk class code
'
'   bucket
'     Bucket label
'
'   i, j
'     Indexes of the two risk factors in the store
'
' RETURNS
'   The correlation of the pair, before the scenario transform.
'
' BEHAVIOR
'   By risk class:
'     - GIRR: GirrRhoXccy when either is cross-currency basis; GirrRhoDiffCurve when both
'       are inflation; GirrRhoInflation when one is inflation; otherwise the tenor
'       correlation, times GirrRhoDiffCurve when the curves differ
'     - CSR: CsrIssuerCorrelation, times CsrRhoTenor when the tenors differ
'     - CSR securitization (non-ACTP): CsrSecRhoTranche when the tranches (qualifiers)
'       differ, times CsrSecRhoTenor when the tenors differ, times CsrSecRhoBasis when the
'       curves (sub-types) differ (CRR Article 325an(1))
'     - CSR securitization (ACTP): CsrCtpRhoName when the names (qualifiers) differ, times
'       CsrCtpRhoTenor when the tenors differ, times CsrCtpRhoBasis when the curves differ
'       (Article 325al(1), which takes Article 325ai)
'     - equity: EqIssuerCorrelation, times EqRhoSpotRepo when the sub-types differ
'     - commodity: ComUnderlyingCorrelation, times the ComRhoTenor of the bucket when the
'       tenors differ
'     - any other risk class: 1
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   CORE_Params correlation accessors (Girr*, Csr*, Eq*, Com*); CsrIssuerCorrelation,
'   EqIssuerCorrelation, ComUnderlyingCorrelation.
'
' NOTES
'   Tenors count as different when they differ by more than 0.000001.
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
    Const PROC_NAME             As String = "CORE_SBM.DeltaCorrelation"

    Dim Correlation             As Double        'Correlation of the pair

'-------------------------------------------------------------------------------
' CALCULATE
'-------------------------------------------------------------------------------
    'Select the correlation by risk class
        Select Case rc
            Case RC_GIRR
                If mSub(i) = "XCCY" Or mSub(j) = "XCCY" Then
                    Correlation = GirrRhoXccy()
                ElseIf mSub(i) = "INFLATION" And mSub(j) = "INFLATION" Then
                    Correlation = GirrRhoDiffCurve()
                ElseIf mSub(i) = "INFLATION" Or mSub(j) = "INFLATION" Then
                    Correlation = GirrRhoInflation()
                Else
                    Correlation = GirrTenorCorrelation(mT1(i), mT1(j))
                    If mQual(i) <> mQual(j) Then Correlation = Correlation * GirrRhoDiffCurve()
                End If
            Case RC_CSR
                Correlation = CsrIssuerCorrelation(bucket, i, j)
                If Abs(mT1(i) - mT1(j)) > 0.000001 Then Correlation = Correlation * CsrRhoTenor()
            Case RC_CSR_SEC
                ' Tranche, tenor and basis (CRR Article 325an(1)); the qualifier is the tranche
                Correlation = 1#
                If mQual(i) <> mQual(j) Then Correlation = CsrSecRhoTranche()
                If Abs(mT1(i) - mT1(j)) > 0.000001 Then Correlation = Correlation * CsrSecRhoTenor()
                If mSub(i) <> mSub(j) Then Correlation = Correlation * CsrSecRhoBasis()
            Case RC_CSR_CTP
                ' Name, tenor and basis (CRR Article 325al(1)); the qualifier is the issuer
                Correlation = 1#
                If mQual(i) <> mQual(j) Then Correlation = CsrCtpRhoName()
                If Abs(mT1(i) - mT1(j)) > 0.000001 Then Correlation = Correlation * CsrCtpRhoTenor()
                If mSub(i) <> mSub(j) Then Correlation = Correlation * CsrCtpRhoBasis()
            Case RC_EQ
                Correlation = EqIssuerCorrelation(bucket, i, j)
                If mSub(i) <> mSub(j) Then Correlation = Correlation * EqRhoSpotRepo()
            Case RC_COM
                Correlation = ComUnderlyingCorrelation(bucket, i, j)
                If Abs(mT1(i) - mT1(j)) > 0.000001 Then Correlation = Correlation * ComRhoTenor(bucket)
            Case Else
                Correlation = 1#
        End Select

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the correlation
        DeltaCorrelation = Correlation

End Function

Private Function CsrIssuerCorrelation( _
    ByVal bucket As String, _
    ByVal i As Long, _
    ByVal j As Long) As Double
'
'-------------------------------------------------------------------------------
'                       RETURN THE CSR ISSUER CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the name by basis correlation of two CSR risk factors, tenor excluded.
'
' INPUTS
'   bucket
'     Bucket label
'
'   i, j
'     Indexes of the two risk factors in the store
'
' RETURNS
'   1 for the same qualifier, otherwise CsrNameCorrelation; times CsrRhoBasis when the
'   sub-types differ.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_SBM.CsrIssuerCorrelation"

    Dim Correlation             As Double        'Correlation of the pair

'-------------------------------------------------------------------------------
' CALCULATE
'-------------------------------------------------------------------------------
    'Use 1 for the same qualifier, else the name correlation of the bucket
        If mQual(i) = mQual(j) Then
            Correlation = 1#
        Else
            Correlation = CsrNameCorrelation(bucket)
        End If
    'Apply the basis correlation when the sub-types differ
        If mSub(i) <> mSub(j) Then Correlation = Correlation * CsrRhoBasis()

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the correlation
        CsrIssuerCorrelation = Correlation

End Function

Private Function EqIssuerCorrelation( _
    ByVal bucket As String, _
    ByVal i As Long, _
    ByVal j As Long) As Double
'
'-------------------------------------------------------------------------------
'                     RETURN THE EQUITY ISSUER CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the issuer correlation of two equity risk factors.
'
' INPUTS
'   bucket
'     Bucket label
'
'   i, j
'     Indexes of the two risk factors in the store
'
' RETURNS
'   1 for the same qualifier, otherwise EqNameCorrelation.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return 1 for the same qualifier, else the name correlation of the bucket
        If mQual(i) = mQual(j) Then
            EqIssuerCorrelation = 1#
        Else
            EqIssuerCorrelation = EqNameCorrelation(bucket)
        End If

End Function

Private Function ComUnderlyingCorrelation( _
    ByVal bucket As String, _
    ByVal i As Long, _
    ByVal j As Long) As Double
'
'-------------------------------------------------------------------------------
'                       RETURN THE COMMODITY CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the commodity by delivery location correlation of two commodity risk factors,
'   tenor excluded.
'
' INPUTS
'   bucket
'     Bucket label
'
'   i, j
'     Indexes of the two risk factors in the store
'
' RETURNS
'   1 for the same qualifier, otherwise ComCommodityCorrelation; times ComRhoBasis when the
'   sub-types differ.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_SBM.ComUnderlyingCorrelation"

    Dim Correlation             As Double        'Correlation of the pair

'-------------------------------------------------------------------------------
' CALCULATE
'-------------------------------------------------------------------------------
    'Use 1 for the same qualifier, else the commodity correlation of the bucket
        If mQual(i) = mQual(j) Then
            Correlation = 1#
        Else
            Correlation = ComCommodityCorrelation(bucket)
        End If
    'Apply the basis correlation when the sub-types differ
        If mSub(i) <> mSub(j) Then Correlation = Correlation * ComRhoBasis()

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the correlation
        ComUnderlyingCorrelation = Correlation

End Function

Private Function MaturityCorrelation(ByVal ta As Double, ByVal tb As Double) As Double

'
'-------------------------------------------------------------------------------
'                        RETURN THE MATURITY CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the correlation of two maturities.
'
' INPUTS
'   ta, tb
'     The two maturities
'
' RETURNS
'   1 when the maturities differ by less than 0.000001, otherwise
'   Exp(-VegaAlpha() * Abs(ta - tb) / MinD(ta, tb)).
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the maturity correlation
        If Abs(ta - tb) < 0.000001 Then
            MaturityCorrelation = 1#
        Else
            MaturityCorrelation = Exp(-VegaAlpha() * Abs(ta - tb) / MinD(ta, tb))
        End If

End Function

Private Function UnderlyingCorrelation( _
    ByVal rc As String, _
    ByVal bucket As String, _
    ByVal i As Long, _
    ByVal j As Long) As Double
'
'-------------------------------------------------------------------------------
'                       RETURN THE UNDERLYING CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the delta correlation restricted to the dimension that vega and curvature risk
'   factors share with delta: the name for CSR, ACTP securitization and equity, the
'   tranche for non-ACTP securitization, the commodity for commodity (CRR Article 325ay(2) and (5); the reading
'   follows MAR21.94 and MAR21.100 with their FAQs).
'
' WHY THIS EXISTS
'   Vega and curvature correlations (VegaCorrelation, CurvatureCorrelation) start from
'   the correlation of the underlyings, which depends on the risk class.
'
' INPUTS
'   rc
'     Risk class code
'
'   bucket
'     Bucket label
'
'   i, j
'     Indexes of the two risk factors in the store
'
' RETURNS
'   1 for the same qualifier. Otherwise the name correlation of the bucket for CSR and
'   equity, the name correlation of the ACTP, the tranche correlation of non-ACTP
'   securitization, the commodity correlation for commodity, and 1 for any other risk
'   class.
'
' BEHAVIOR
'   Returns 1 when the two risk factors have the same qualifier, else the correlation of the
'   risk class, as RETURNS lists them.
'
' ERROR POLICY
'   None of its own: an error of a correlation function raises to the caller.
'
' DEPENDENCIES
'   CsrNameCorrelation, CsrSecRhoTranche, CsrCtpRhoName, EqNameCorrelation,
'   ComCommodityCorrelation (CORE_Params); RC_* (CORE_Config); the store of this module.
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
    'Return 1 for the same qualifier, else the correlation of the risk class
        If mQual(i) = mQual(j) Then
            UnderlyingCorrelation = 1#
        Else
            Select Case rc
                Case RC_CSR
                    UnderlyingCorrelation = CsrNameCorrelation(bucket)
                Case RC_CSR_SEC
                    UnderlyingCorrelation = CsrSecRhoTranche()
                Case RC_CSR_CTP
                    UnderlyingCorrelation = CsrCtpRhoName()
                Case RC_EQ
                    UnderlyingCorrelation = EqNameCorrelation(bucket)
                Case RC_COM
                    UnderlyingCorrelation = ComCommodityCorrelation(bucket)
                Case Else
                    UnderlyingCorrelation = 1#
            End Select
        End If

End Function

Private Function GirrVegaUnderlyingCorrelation(ByVal i As Long, ByVal j As Long) As Double

'
'-------------------------------------------------------------------------------
'                  RETURN THE GIRR VEGA UNDERLYING CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the correlation of the underlyings of two GIRR vega risk factors: the
'   underlying maturity correlation of CRR Article 325ay(1) between two yield surfaces,
'   and the delta correlations of Article 325af for the inflation and cross-currency basis
'   sub-types, which the CRR does not name (MAR21.8 FAQ4; docs/crr3-differences.md,
'   decision O2).
'
' INPUTS
'   i, j
'     Indexes of the two risk factors in the store
'
' RETURNS
'   The underlying maturity correlation between two yield surfaces; otherwise 1 for the same
'   sub-type and qualifier, GirrRhoXccy when either is cross-currency basis,
'   GirrRhoDiffCurve when both are inflation, and GirrRhoInflation in the remaining case.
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
    'Select the correlation by the sub-types and qualifiers of the pair
        If mSub(i) = "YIELD" And mSub(j) = "YIELD" Then
            GirrVegaUnderlyingCorrelation = MaturityCorrelation(mT2(i), mT2(j))
        ElseIf mSub(i) = mSub(j) And mQual(i) = mQual(j) Then
            GirrVegaUnderlyingCorrelation = 1#
        ElseIf mSub(i) = "XCCY" Or mSub(j) = "XCCY" Then
            GirrVegaUnderlyingCorrelation = GirrRhoXccy()
        ElseIf mSub(i) = "INFLATION" And mSub(j) = "INFLATION" Then
            GirrVegaUnderlyingCorrelation = GirrRhoDiffCurve()
        Else
            GirrVegaUnderlyingCorrelation = GirrRhoInflation()
        End If

End Function

Private Function VegaCorrelation( _
    ByVal rc As String, _
    ByVal bucket As String, _
    ByVal i As Long, _
    ByVal j As Long) As Double
'
'-------------------------------------------------------------------------------
'                          RETURN THE VEGA CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the vega correlation of two risk factors (CRR Article 325ay(1)-(2)):
'   min(rho_option_maturity x rho_underlying, 1).
'
' INPUTS
'   rc
'     Risk class code
'
'   bucket
'     Bucket label
'
'   i, j
'     Indexes of the two risk factors in the store
'
' RETURNS
'   The correlation, before the scenario transform.
'
' BEHAVIOR
'   Takes the underlying correlation from GirrVegaUnderlyingCorrelation for GIRR and from
'   UnderlyingCorrelation otherwise, multiplies it by the correlation of the option
'   maturities and caps the product at 1.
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
    Const PROC_NAME             As String = "CORE_SBM.VegaCorrelation"

    Dim UnderlyingRho           As Double        'Correlation of the underlyings

'-------------------------------------------------------------------------------
' CALCULATE
'-------------------------------------------------------------------------------
    'Resolve the correlation of the underlyings
        If rc = RC_GIRR Then
            UnderlyingRho = GirrVegaUnderlyingCorrelation(i, j)
        Else
            UnderlyingRho = UnderlyingCorrelation(rc, bucket, i, j)
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Multiply by the option maturity correlation and cap at 1
        VegaCorrelation = MinD(MaturityCorrelation(mT1(i), mT1(j)) * UnderlyingRho, 1#)

End Function

Private Function CurvatureCorrelation( _
    ByVal rc As String, _
    ByVal bucket As String, _
    ByVal i As Long, _
    ByVal j As Long) As Double
'
'-------------------------------------------------------------------------------
'                       RETURN THE CURVATURE CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the curvature correlation of two risk factors (CRR Article 325ay(5)): the
'   square of the underlying delta correlation.
'
' INPUTS
'   rc
'     Risk class code
'
'   bucket
'     Bucket label
'
'   i, j
'     Indexes of the two risk factors in the store
'
' RETURNS
'   The correlation, before the scenario transform.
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
    Const PROC_NAME             As String = "CORE_SBM.CurvatureCorrelation"

    Dim UnderlyingRho           As Double        'Delta correlation of the underlyings

'-------------------------------------------------------------------------------
' CALCULATE
'-------------------------------------------------------------------------------
    'Resolve the correlation of the underlyings
        UnderlyingRho = UnderlyingCorrelation(rc, bucket, i, j)

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return its square
        CurvatureCorrelation = UnderlyingRho * UnderlyingRho

End Function

Private Function PairCorrelation( _
    ByVal comp As Long, _
    ByVal rc As String, _
    ByVal bucket As String, _
    ByVal i As Long, _
    ByVal j As Long, _
    ByVal scen As Long) As Double
'
'-------------------------------------------------------------------------------
'                          RETURN THE PAIR CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the correlation of two risk factors of a bucket for a component and a scenario.
'
' INPUTS
'   comp
'     Component: COMP_DELTA, COMP_VEGA or COMP_CURV
'
'   rc
'     Risk class code
'
'   bucket
'     Bucket label
'
'   i, j
'     Indexes of the two risk factors in the store
'
'   scen
'     Scenario: SCEN_LOW, SCEN_MEDIUM or SCEN_HIGH
'
' RETURNS
'   The correlation of the component, transformed for the scenario.
'
' BEHAVIOR
'   Takes DeltaCorrelation, VegaCorrelation or CurvatureCorrelation by component, then
'   applies ScenarioCorrelation.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_SBM.PairCorrelation"

    Dim Correlation             As Double        'Correlation of the pair, medium scenario

'-------------------------------------------------------------------------------
' CALCULATE
'-------------------------------------------------------------------------------
    'Select the correlation by component
        Select Case comp
            Case COMP_DELTA
                Correlation = DeltaCorrelation(rc, bucket, i, j)
            Case COMP_VEGA
                Correlation = VegaCorrelation(rc, bucket, i, j)
            Case Else
                Correlation = CurvatureCorrelation(rc, bucket, i, j)
        End Select

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Transform the correlation for the scenario
        PairCorrelation = ScenarioCorrelation(Correlation, scen)

End Function

Private Function CrossBucketCorrelation( _
    ByVal comp As Long, _
    ByVal rc As String, _
    ByVal b As String, _
    ByVal c As String, _
    ByVal scen As Long) As Double
'
'-------------------------------------------------------------------------------
'                      RETURN THE CROSS-BUCKET CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the correlation between two buckets of a risk class for a component and a
'   scenario.
'
' INPUTS
'   comp
'     Component: COMP_DELTA, COMP_VEGA or COMP_CURV
'
'   rc
'     Risk class code
'
'   b, c
'     The two bucket labels
'
'   scen
'     Scenario: SCEN_LOW, SCEN_MEDIUM or SCEN_HIGH
'
' RETURNS
'   The bucket gamma, squared for curvature, transformed for the scenario.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_SBM.CrossBucketCorrelation"

    Dim Gamma                   As Double        'Gamma between the two buckets

'-------------------------------------------------------------------------------
' CALCULATE
'-------------------------------------------------------------------------------
    'Read the gamma between the two buckets
        Gamma = BucketGamma(rc, b, c)
    'Square it for curvature
        If comp = COMP_CURV Then Gamma = Gamma * Gamma

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Transform the correlation for the scenario
        CrossBucketCorrelation = ScenarioCorrelation(Gamma, scen)

End Function

Private Function Psi(ByVal x As Double, ByVal y As Double) As Double

'
'-------------------------------------------------------------------------------
'                       RETURN THE CURVATURE SIGN FACTOR
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns 0 when both values are negative, otherwise 1.
'
' INPUTS
'   x, y
'     The two values
'
' RETURNS
'   0 when x and y are both below zero, otherwise 1.
'
' NOTES
'   Used in the curvature terms, which are cut when both amounts are negative.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return 0 when both values are negative, else 1
        If x < 0# And y < 0# Then
            Psi = 0#
        Else
            Psi = 1#
        End If

End Function

'
'-------------------------------------------------------------------------------
'
'                                  AGGREGATION
'
'-------------------------------------------------------------------------------
'

Private Sub ComputeComponent(ByVal comp As Long)

'
'-------------------------------------------------------------------------------
'                              COMPUTE A COMPONENT
'-------------------------------------------------------------------------------
' PURPOSE
'   Computes one component for every risk class.
'
' INPUTS
'   comp
'     Component: COMP_DELTA, COMP_VEGA or COMP_CURV
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls ComputeRiskClass for each risk class, using the risk factors in the store.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_SBM.ComputeComponent"

    Dim ClassIndex              As Long          'Risk class being computed

'-------------------------------------------------------------------------------
' COMPUTE
'-------------------------------------------------------------------------------
    'Compute each risk class
        For ClassIndex = 1 To RC_COUNT
            ComputeRiskClass comp, ClassIndex
        Next ClassIndex

End Sub

Private Sub ComputeRiskClass(ByVal comp As Long, ByVal rcIdx As Long)

'
'-------------------------------------------------------------------------------
'                             COMPUTE A RISK CLASS
'-------------------------------------------------------------------------------
' PURPOSE
'   Computes the capital of one risk class for one component under the three correlation
'   scenarios: Kb and Sb per bucket, then the aggregation across buckets, and writes one
'   bucket row per bucket and scenario.
'
' WHY THIS EXISTS
'   Each risk class and component needs its bucket charges and its cross-bucket
'   aggregation for the three correlation scenarios.
'
' INPUTS
'   comp
'     Component: COMP_DELTA, COMP_VEGA or COMP_CURV
'
'   rcIdx
'     Risk class index (1 to RC_COUNT)
'
' RETURNS
'   Nothing. The capital, the alternative-Sb flags and the bucket count are stored in the
'   module results and the bucket rows are kept for Out_Buckets.
'
' BEHAVIOR
'   In order:
'     - lists the distinct buckets of the risk class among the stored risk factors and
'       sorts them; returns when there are none
'     - lists the risk factors of each bucket and flags the other-sector buckets
'       (IsOtherBucket)
'     - for each scenario and bucket: delta and vega take Sb as the sum of the weighted
'       sensitivities and Kb from the correlated sum of squares (the sum of the absolute
'       weighted sensitivities for an other bucket); curvature computes K for the up and
'       the down amounts, keeps the larger (CRR Article 325g(4); ties broken by the larger
'       sum, as in MAR21.5(3)) and takes the matching sum as Sb
'     - aggregates across buckets with AcrossBuckets; when the sum is negative for delta
'       or vega, repeats it with the alternative Sb = max(min(sum WS, Kb), -Kb)
'       (CRR Article 325f(8))
'     - stores the capital: the square root of the aggregate, floored at 0. The other
'       buckets are inside it like every bucket, with the gamma of the tables (0%,
'       CRR Articles 325aj and 325ar(b); #458), except a bucket that IsAddedBucket
'       flags (bucket 25 of non-ACTP securitizations, Article 325ao(2)): its Kb is
'       added to the square root, with no diversification or hedging
'     - keeps one row of Out_Buckets per bucket with Kb, Sb, the number of risk factors
'       and a note (UP, DOWN, OTHER, ADDED, ALT_SB)
'
' ERROR POLICY
'   Does not handle errors; errors from the callees (for example a missing parameter)
'   are not caught here.
'
' DEPENDENCIES
'   RiskClassCode (CORE_Config); SortLabels, MinD, MaxD, NearlyEqual (CORE_Util);
'   IsOtherBucket, IsAddedBucket (CORE_Params); PairCorrelation, AcrossBuckets,
'   KeepBucketRow.
'
' NOTES
'   Kb and Sb follow the notation of CRR Articles 325f and 325g. The alternative Sb does
'   not touch an added bucket, which is outside the aggregation it corrects.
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
    Const PROC_NAME             As String = "CORE_SBM.ComputeRiskClass"

    'Risk class and buckets
    Dim RiskClass               As String        'Risk class code
    Dim BucketCount             As Long          'Number of buckets
    Dim Labels()                As String        'Sorted bucket labels
    Dim Found                   As Boolean       'True when a bucket label is already listed
    Dim BucketIndex             As Long          'Bucket being processed

    'Risk factors per bucket
    Dim FactorIndex             As Long          'Risk factor being read
    Dim OtherFactorIndex        As Long          'Second risk factor of a pair
    Dim MemberIndex             As Long          'Position in the member list of the bucket
    Dim OtherMemberIndex        As Long          'Second member position of a pair
    Dim MemberCounts()          As Long          'Number of risk factors in each bucket
    Dim BucketMembers()         As Long          'Risk factor indexes of each bucket
    Dim MaxMemberCount          As Long          'Largest number of risk factors in a bucket
    Dim BucketIsOther()         As Boolean       'True for an other-sector bucket
    Dim BucketIsAdded()         As Boolean       'True for a bucket added outside the square root
    Dim AddedKb                 As Double        'Sum of the Kb of the added buckets

    'Bucket results
    Dim BucketKb()              As Double        'Kb of each bucket
    Dim BucketSb()              As Double        'Sb of each bucket
    Dim BucketNote()            As String        'Note of each bucket
    Dim KbUp                    As Double        'Curvature K, up amounts
    Dim KbDown                  As Double        'Curvature K, down amounts
    Dim SbUp                    As Double        'Curvature sum, up amounts
    Dim SbDown                  As Double        'Curvature sum, down amounts
    Dim Correlation             As Double        'Correlation of a pair of risk factors

    'Scenario results
    Dim ScenarioIndex           As Long          'Scenario being computed
    Dim SumSquares              As Double        'Aggregate under the square root
    Dim RiskClassCapital        As Double        'Capital of the risk class
    Dim AltSb                   As Double        'Alternative Sb of a bucket
    Dim AltUsed                 As Boolean       'True when the alternative Sb was used

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Resolve the code of the risk class
        RiskClass = RiskClassCode(rcIdx)

'-------------------------------------------------------------------------------
' LIST BUCKETS
'-------------------------------------------------------------------------------
    'Collect the distinct buckets of this risk class
        BucketCount = 0
        ReDim Labels(1 To 1)
        For FactorIndex = 1 To mN
            If mRC(FactorIndex) = RiskClass Then
                Found = False
                For BucketIndex = 1 To BucketCount
                    If Labels(BucketIndex) = mBucket(FactorIndex) Then
                        Found = True
                        Exit For
                    End If
                Next BucketIndex
                If Not Found Then
                    BucketCount = BucketCount + 1
                    ReDim Preserve Labels(1 To BucketCount)
                    Labels(BucketCount) = mBucket(FactorIndex)
                End If
            End If
        Next FactorIndex
    'Stop when the risk class has no risk factors
        If BucketCount = 0 Then Exit Sub
    'Sort the labels and store the bucket count
        SortLabels Labels, BucketCount
        mBucketCount(rcIdx, comp) = BucketCount

'-------------------------------------------------------------------------------
' INDEX BUCKET MEMBERS
'-------------------------------------------------------------------------------
    'Count the risk factors of each bucket
        ReDim MemberCounts(1 To BucketCount)
        MaxMemberCount = 0
        For BucketIndex = 1 To BucketCount
            For FactorIndex = 1 To mN
                If mRC(FactorIndex) = RiskClass And mBucket(FactorIndex) = Labels(BucketIndex) Then
                    MemberCounts(BucketIndex) = MemberCounts(BucketIndex) + 1
                End If
            Next FactorIndex
            If MemberCounts(BucketIndex) > MaxMemberCount Then MaxMemberCount = MemberCounts(BucketIndex)
        Next BucketIndex
    'List the risk factors of each bucket and flag the other buckets
        ReDim BucketMembers(1 To BucketCount, 1 To MaxMemberCount)
        ReDim BucketIsOther(1 To BucketCount)
        ReDim BucketIsAdded(1 To BucketCount)
        For BucketIndex = 1 To BucketCount
            MemberIndex = 0
            For FactorIndex = 1 To mN
                If mRC(FactorIndex) = RiskClass And mBucket(FactorIndex) = Labels(BucketIndex) Then
                    MemberIndex = MemberIndex + 1
                    BucketMembers(BucketIndex, MemberIndex) = FactorIndex
                End If
            Next FactorIndex
            BucketIsOther(BucketIndex) = IsOtherBucket(RiskClass, Labels(BucketIndex))
            BucketIsAdded(BucketIndex) = IsAddedBucket(RiskClass, Labels(BucketIndex))
        Next BucketIndex
    'Allocate the Kb, Sb and note arrays
        ReDim BucketKb(1 To BucketCount)
        ReDim BucketSb(1 To BucketCount)
        ReDim BucketNote(1 To BucketCount)

'-------------------------------------------------------------------------------
' COMPUTE SCENARIOS
'-------------------------------------------------------------------------------
    'For each scenario: Kb and Sb per bucket, then the capital across buckets
        For ScenarioIndex = 1 To SCEN_COUNT
            ' Bucket level
            For BucketIndex = 1 To BucketCount
                BucketNote(BucketIndex) = vbNullString
                If comp = COMP_CURV Then
                    KbUp = 0#
                    KbDown = 0#
                    SbUp = 0#
                    SbDown = 0#
                    For MemberIndex = 1 To MemberCounts(BucketIndex)
                        FactorIndex = BucketMembers(BucketIndex, MemberIndex)
                        SbUp = SbUp + mA1(FactorIndex)
                        SbDown = SbDown + mA2(FactorIndex)
                        If BucketIsOther(BucketIndex) Then
                            KbUp = KbUp + MaxD(mA1(FactorIndex), 0#)
                            KbDown = KbDown + MaxD(mA2(FactorIndex), 0#)
                        Else
                            KbUp = KbUp + MaxD(mA1(FactorIndex), 0#) ^ 2
                            KbDown = KbDown + MaxD(mA2(FactorIndex), 0#) ^ 2
                            For OtherMemberIndex = 1 To MemberCounts(BucketIndex)
                                If OtherMemberIndex <> MemberIndex Then
                                    OtherFactorIndex = BucketMembers(BucketIndex, OtherMemberIndex)
                                    Correlation = PairCorrelation(comp, RiskClass, Labels(BucketIndex), FactorIndex, _
                                        OtherFactorIndex, ScenarioIndex)
                                    KbUp = KbUp + Correlation * mA1(FactorIndex) * mA1(OtherFactorIndex) * _
                                        Psi(mA1(FactorIndex), mA1(OtherFactorIndex))
                                    KbDown = KbDown + Correlation * mA2(FactorIndex) * mA2(OtherFactorIndex) * _
                                        Psi(mA2(FactorIndex), mA2(OtherFactorIndex))
                                End If
                            Next OtherMemberIndex
                        End If
                    Next MemberIndex
                    If Not BucketIsOther(BucketIndex) Then
                        KbUp = Sqr(MaxD(KbUp, 0#))
                        KbDown = Sqr(MaxD(KbDown, 0#))
                    End If
                    ' Scenario selection (CRR Article 325g(4)): larger K; ties broken by the
                    ' larger sum, as in MAR21.5(3)
                    If NearlyEqual(KbUp, KbDown) Then
                        If SbUp > SbDown Then
                            BucketNote(BucketIndex) = "UP"
                        Else
                            BucketNote(BucketIndex) = "DOWN"
                        End If
                    ElseIf KbUp > KbDown Then
                        BucketNote(BucketIndex) = "UP"
                    Else
                        BucketNote(BucketIndex) = "DOWN"
                    End If
                    If BucketNote(BucketIndex) = "UP" Then
                        BucketKb(BucketIndex) = KbUp
                        BucketSb(BucketIndex) = SbUp
                    Else
                        BucketKb(BucketIndex) = KbDown
                        BucketSb(BucketIndex) = SbDown
                    End If
                Else
                    BucketKb(BucketIndex) = 0#
                    BucketSb(BucketIndex) = 0#
                    For MemberIndex = 1 To MemberCounts(BucketIndex)
                        FactorIndex = BucketMembers(BucketIndex, MemberIndex)
                        BucketSb(BucketIndex) = BucketSb(BucketIndex) + mWS(FactorIndex)
                        If BucketIsOther(BucketIndex) Then
                            BucketKb(BucketIndex) = BucketKb(BucketIndex) + Abs(mWS(FactorIndex))
                        Else
                            BucketKb(BucketIndex) = BucketKb(BucketIndex) + mWS(FactorIndex) ^ 2
                            For OtherMemberIndex = 1 To MemberCounts(BucketIndex)
                                If OtherMemberIndex <> MemberIndex Then
                                    OtherFactorIndex = BucketMembers(BucketIndex, OtherMemberIndex)
                                    BucketKb(BucketIndex) = BucketKb(BucketIndex) + PairCorrelation(comp, RiskClass, _
                                        Labels(BucketIndex), FactorIndex, OtherFactorIndex, ScenarioIndex) * _
                                        mWS(FactorIndex) * mWS(OtherFactorIndex)
                                End If
                            Next OtherMemberIndex
                        End If
                    Next MemberIndex
                    If Not BucketIsOther(BucketIndex) Then BucketKb(BucketIndex) = Sqr(MaxD(BucketKb(BucketIndex), 0#))
                End If
                If BucketIsOther(BucketIndex) Then
                    If BucketNote(BucketIndex) = vbNullString Then
                        BucketNote(BucketIndex) = "OTHER"
                    Else
                        BucketNote(BucketIndex) = BucketNote(BucketIndex) & ";OTHER"
                    End If
                End If
                If BucketIsAdded(BucketIndex) Then BucketNote(BucketIndex) = BucketNote(BucketIndex) & ";ADDED"
            Next BucketIndex
            ' Across buckets
            AltUsed = False
            SumSquares = AcrossBuckets(comp, RiskClass, BucketCount, Labels, BucketKb, BucketSb, BucketIsAdded, _
                ScenarioIndex, False)
            If SumSquares < 0# And comp <> COMP_CURV Then
                ' Alternative specification Sb = max(min(sum WS, Kb), -Kb) (CRR Article 325f(8))
                AltUsed = True
                SumSquares = AcrossBuckets(comp, RiskClass, BucketCount, Labels, BucketKb, BucketSb, _
                    BucketIsAdded, ScenarioIndex, True)
            End If
            ' Added buckets: their Kb is summed outside the square root (CRR Article 325ao(2))
            AddedKb = 0#
            For BucketIndex = 1 To BucketCount
                If BucketIsAdded(BucketIndex) Then AddedKb = AddedKb + BucketKb(BucketIndex)
            Next BucketIndex
            RiskClassCapital = Sqr(MaxD(SumSquares, 0#)) + AddedKb
            mCapital(rcIdx, comp, ScenarioIndex) = RiskClassCapital
            mAltUsed(rcIdx, comp, ScenarioIndex) = AltUsed
            For BucketIndex = 1 To BucketCount
                If AltUsed And Not BucketIsAdded(BucketIndex) Then
                    AltSb = MaxD(MinD(BucketSb(BucketIndex), BucketKb(BucketIndex)), -BucketKb(BucketIndex))
                    KeepBucketRow RiskClass, comp, ScenarioIndex, Labels(BucketIndex), BucketKb(BucketIndex), _
                        AltSb, MemberCounts(BucketIndex), _
                        IIf(BucketNote(BucketIndex) = vbNullString, "ALT_SB", BucketNote(BucketIndex) & ";ALT_SB")
                Else
                    KeepBucketRow RiskClass, comp, ScenarioIndex, Labels(BucketIndex), BucketKb(BucketIndex), _
                        BucketSb(BucketIndex), MemberCounts(BucketIndex), BucketNote(BucketIndex)
                End If
            Next BucketIndex
        Next ScenarioIndex

End Sub

Private Function AcrossBuckets( _
    ByVal comp As Long, _
    ByVal rc As String, _
    ByVal nB As Long, _
    ByRef labels() As String, _
    ByRef kb() As Double, _
    ByRef sb() As Double, _
    ByRef isAdded() As Boolean, _
    ByVal scen As Long, _
    ByVal useAlt As Boolean) As Double
'
'-------------------------------------------------------------------------------
'                           AGGREGATE ACROSS BUCKETS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the sum under the square root of the aggregation across the buckets of a risk
'   class: the squared Kb of each bucket plus the cross-bucket terms.
'
' WHY THIS EXISTS
'   The aggregation is done twice when the first sum is negative, with the Sb of the
'   buckets and with the alternative Sb.
'
' INPUTS
'   comp
'     Component: COMP_DELTA, COMP_VEGA or COMP_CURV
'
'   rc
'     Risk class code
'
'   nB
'     Number of buckets
'
'   labels
'     Bucket labels, indexed 1 to nB
'
'   kb, sb
'     Kb and Sb of each bucket, indexed 1 to nB
'
'   isAdded
'     True for a bucket added outside the square root, indexed 1 to nB
'
'   scen
'     Scenario: SCEN_LOW, SCEN_MEDIUM or SCEN_HIGH
'
'   useAlt
'     True to replace Sb by max(min(Sb, Kb), -Kb)
'
' RETURNS
'   The sum before the square root; it can be negative.
'
' BEHAVIOR
'   For each bucket adds Kb squared, then for each other bucket adds the cross-bucket
'   correlation times the two Sb values. For curvature the product is also multiplied by
'   Psi. The other-sector buckets are included: their gamma is 0% (#458). An added bucket
'   is left out: the caller adds its Kb outside the square root (CRR Article 325ao(2)).
'
' ERROR POLICY
'   Does not handle errors; errors from the callees are not caught here.
'
' DEPENDENCIES
'   MinD, MaxD (CORE_Util); CrossBucketCorrelation, Psi.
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
    Const PROC_NAME             As String = "CORE_SBM.AcrossBuckets"

    Dim BucketIndex             As Long          'First bucket of a pair
    Dim OtherBucketIndex        As Long          'Second bucket of a pair
    Dim Aggregate               As Double        'Running sum
    Dim SbOfBucket              As Double        'Sb of the first bucket, capped when useAlt is True
    Dim SbOfOther               As Double        'Sb of the second bucket, capped when useAlt is True

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the sum at zero
        Aggregate = 0#

'-------------------------------------------------------------------------------
' AGGREGATE
'-------------------------------------------------------------------------------
    'Add the Kb terms and the cross-bucket terms of every bucket
        For BucketIndex = 1 To nB
            If Not isAdded(BucketIndex) Then
                Aggregate = Aggregate + kb(BucketIndex) ^ 2
                For OtherBucketIndex = 1 To nB
                    If OtherBucketIndex <> BucketIndex And Not isAdded(OtherBucketIndex) Then
                        SbOfBucket = sb(BucketIndex)
                        SbOfOther = sb(OtherBucketIndex)
                        If useAlt Then
                            SbOfBucket = MaxD(MinD(SbOfBucket, kb(BucketIndex)), -kb(BucketIndex))
                            SbOfOther = MaxD(MinD(SbOfOther, kb(OtherBucketIndex)), -kb(OtherBucketIndex))
                        End If
                        If comp = COMP_CURV Then
                            Aggregate = Aggregate + CrossBucketCorrelation(comp, rc, labels(BucketIndex), _
                                labels(OtherBucketIndex), scen) * SbOfBucket * SbOfOther * Psi(SbOfBucket, SbOfOther)
                        Else
                            Aggregate = Aggregate + CrossBucketCorrelation(comp, rc, labels(BucketIndex), _
                                labels(OtherBucketIndex), scen) * SbOfBucket * SbOfOther
                        End If
                    End If
                Next OtherBucketIndex
            End If
        Next BucketIndex

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the sum
        AcrossBuckets = Aggregate

End Function

'
'-------------------------------------------------------------------------------
'
'                             ROWS OF THE LAST RUN
'
'-------------------------------------------------------------------------------
'

Private Sub KeepBucketRow( _
    ByVal rc As String, _
    ByVal comp As Long, _
    ByVal scen As Long, _
    ByVal bucket As String, _
    ByVal kb As Double, _
    ByVal sb As Double, _
    ByVal nRF As Long, _
    ByVal note As String)
'
'-------------------------------------------------------------------------------
'                               KEEP A BUCKET ROW
'-------------------------------------------------------------------------------
' PURPOSE
'   Keeps one row of Out_Buckets in memory.
'
' WHY THIS EXISTS
'   The calculation does not reach a worksheet (#475): it keeps its rows, and the
'   output layer writes them after the run.
'
' INPUTS
'   rc
'     Risk class code
'
'   comp
'     Component: COMP_DELTA, COMP_VEGA or COMP_CURV
'
'   scen
'     Scenario: SCEN_LOW, SCEN_MEDIUM or SCEN_HIGH
'
'   bucket
'     Bucket label
'
'   kb, sb
'     Kb and Sb of the bucket
'
'   nRF
'     Number of risk factors in the bucket
'
'   note
'     Note of the row
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Makes room for the row, then keeps the risk class, component name, scenario name,
'   bucket, Kb, Sb, number of risk factors and note. A blank note is kept as Empty, so
'   that its cell stays empty.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   ComponentName, ScenarioName (CORE_Config).
'
' NOTES
'   The rows are the last dimension of mOutRows, the only one ReDim Preserve can grow;
'   the capacity doubles, so a run does not copy the array at every row.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-13
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' MAKE ROOM
'-------------------------------------------------------------------------------
    'Make room for the row: the first block, then twice as many rows each time
        If mOutCapacity = 0 Then
            mOutCapacity = BUCKET_FIRST_ROWS
            ReDim mOutRows(1 To SBM_BUCKET_COLUMNS, 1 To mOutCapacity)
        ElseIf mOutCount = mOutCapacity Then
            mOutCapacity = 2 * mOutCapacity
            ReDim Preserve mOutRows(1 To SBM_BUCKET_COLUMNS, 1 To mOutCapacity)
        End If

'-------------------------------------------------------------------------------
' KEEP ROW
'-------------------------------------------------------------------------------
    'Keep the eight columns of the row
        mOutCount = mOutCount + 1
        mOutRows(1, mOutCount) = rc
        mOutRows(2, mOutCount) = ComponentName(comp)
        mOutRows(3, mOutCount) = ScenarioName(scen)
        mOutRows(4, mOutCount) = bucket
        mOutRows(5, mOutCount) = kb
        mOutRows(6, mOutCount) = sb
        mOutRows(7, mOutCount) = nRF
        If note = vbNullString Then
            mOutRows(8, mOutCount) = Empty
        Else
            mOutRows(8, mOutCount) = note
        End If

End Sub

Public Function SbmBucketRows(ByRef rowCount As Long) As Variant

'
'-------------------------------------------------------------------------------
'                          RETURN THE LAST BUCKET ROWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the bucket rows of the last RunSBM call, for Out_Buckets.
'
' WHY THIS EXISTS
'   RunSBM does not reach a worksheet (#475); the output layer reads the rows here
'   and writes them.
'
' INPUTS
'   rowCount
'     Receives the number of bucket rows
'
' RETURNS
'   An array (1 To rowCount, 1 To SBM_BUCKET_COLUMNS) of the risk class, the
'   component, the scenario, the bucket, Kb, Sb, the number of risk factors and the
'   note of each row, in the order the run calculated them. Empty when there is no
'   row.
'
' BEHAVIOR
'   Copies the rows the module keeps to an array with the rows first. There is none
'   before the first run and when no sensitivity row is valid.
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
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_SBM.SbmBucketRows"

    Dim BucketRows()            As Variant       'Rows to return
    Dim RowIndex                As Long          'Row being copied
    Dim ColumnIndex             As Long          'Column being copied

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the count and, when there are rows, the rows
        rowCount = mOutCount
        If mOutCount = 0 Then Exit Function
        ReDim BucketRows(1 To mOutCount, 1 To SBM_BUCKET_COLUMNS)
        For RowIndex = 1 To mOutCount
            For ColumnIndex = 1 To SBM_BUCKET_COLUMNS
                BucketRows(RowIndex, ColumnIndex) = mOutRows(ColumnIndex, RowIndex)
            Next ColumnIndex
        Next RowIndex
        SbmBucketRows = BucketRows

End Function

Public Function SbmRiskClassRows(ByRef rowCount As Long) As Variant

'
'-------------------------------------------------------------------------------
'                        RETURN THE LAST RISK CLASS ROWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the capital of every risk class, component and scenario of the last
'   RunSBM call, for Out_RiskClass.
'
' WHY THIS EXISTS
'   The risk class table shows the result of the last run by risk class, component and
'   scenario, with the number of buckets and whether the alternative Sb was used.
'   RunSBM does not reach a worksheet (#475); the output layer reads the rows here.
'
' INPUTS
'   rowCount
'     Receives the number of rows: one per risk class, component and scenario
'
' RETURNS
'   An array (1 To rowCount, 1 To SBM_CLASS_COLUMNS) of the risk class, the component,
'   the scenario, the capital, the number of buckets and a Y or N flag for the
'   alternative Sb.
'
' BEHAVIOR
'   Builds one row per risk class, component and scenario, in this order, from the
'   results the module keeps.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   RiskClassCode, ComponentName, ScenarioName, RC_COUNT, COMP_COUNT, SCEN_COUNT
'   (CORE_Config).
'
' NOTES
'   Before the first run every capital is 0.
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
    Const PROC_NAME             As String = "CORE_SBM.SbmRiskClassRows"

    Dim ClassRows()             As Variant       'Rows to return
    Dim ClassIndex              As Long          'Risk class of the row
    Dim ComponentIndex          As Long          'Component of the row
    Dim ScenarioIndex           As Long          'Scenario of the row

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Build one row per risk class, component and scenario
        rowCount = 0
        ReDim ClassRows(1 To RC_COUNT * COMP_COUNT * SCEN_COUNT, 1 To SBM_CLASS_COLUMNS)
        For ClassIndex = 1 To RC_COUNT
            For ComponentIndex = 1 To COMP_COUNT
                For ScenarioIndex = 1 To SCEN_COUNT
                    rowCount = rowCount + 1
                    ClassRows(rowCount, 1) = RiskClassCode(ClassIndex)
                    ClassRows(rowCount, 2) = ComponentName(ComponentIndex)
                    ClassRows(rowCount, 3) = ScenarioName(ScenarioIndex)
                    ClassRows(rowCount, 4) = mCapital(ClassIndex, ComponentIndex, ScenarioIndex)
                    ClassRows(rowCount, 5) = mBucketCount(ClassIndex, ComponentIndex)
                    ClassRows(rowCount, 6) = IIf(mAltUsed(ClassIndex, ComponentIndex, ScenarioIndex), "Y", "N")
                Next ScenarioIndex
            Next ComponentIndex
        Next ClassIndex
        SbmRiskClassRows = ClassRows

End Function
