Attribute VB_Name = "CORE_Params"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: CORE_Params
'-------------------------------------------------------------------------------
' PURPOSE
'   Loads the run settings (Control sheet) and every regulatory parameter table (P_*
'   sheets) into module storage, and exposes typed accessors: risk weights, correlation
'   building blocks, cross-bucket correlations, vega risk weights, DRC and RRAO
'   parameters.
'
' WHY THIS EXISTS
'   The P_* sheets are the source of the parameters. The module loads them at each run
'   from the tables the input layer read, and the engines read them through typed
'   accessors.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   LoadAllParameters loads the settings, the general tables, the GIRR, CSR, CSR
'   securitization, equity, commodity and FX tables, and the DRC and RRAO tables into module variables, from
'   the tables it is given. ParameterTableNames names those tables for the input layer,
'   with the columns that key and that matter in each row, and DeliveredTableNames names
'   their delivered copies on the hidden sheet Delivered. CompareDeliveredParameters
'   logs one warning for each key or row that differs from its delivered copy and keeps
'   the result for ParametersStatus (#534). The accessors return the values, and the
'   validity and classification checks answer from them.
'
' ERROR POLICY
'   A missing table, or a required key, table value or vertex list entry that is blank or
'   not a number, raises (CORE_Util); an unknown tenor or a missing vega risk weight raises
'   vbObjectError + ERR_APP. The run stops before any capital is written.
'
' DEPENDENCIES
'   CORE_Config, CORE_Util.
'
' NOTES
'   Each ParameterKeyValues(tables, SH_*, "TAG") and ParameterTable(tables, SH_*, "TAG",
'   ...) call stays on one line, exactly as written: the workbook tools read these
'   calls by pattern to list the tables.
'
'   The module does not reach a worksheet (#475): CORE_Input reads the tables, and
'   the caller passes them to LoadAllParameters.
'
'   The module also runs in LibreOffice Calc with VBA support for the automated tests. It
'   needs no references beyond the defaults.
'
' PUBLIC SURFACE
'   LoadAllParameters; ParameterTableNames, DeliveredTableNames;
'   CompareDeliveredParameters, ParametersStatus; ReportingCcy, FxCurvatureDivisor,
'   MarketRiskMultiplier, ComSpotTenor, OffshoreCcyMapOn, TreatmentNote (#669),
'   ScenarioCorrelation, SbmMultiplier, VegaAlpha, VegaRiskWeight; MappedCurrency,
'   MappedCommodityBucket; IsValid* vertex and
'   bucket checks, IsOtherBucket, IsAddedBucket; *RiskWeight; correlation accessors; BucketGamma; Drc*,
'   RraoRiskWeight and RraoMultiplier.
'
' STATE OWNERSHIP
'   Owns the parameters of the current run (module variables m*), replaced by every
'   LoadAllParameters call, and the result of the last comparison with the delivered
'   values (mParametersStatus). Parameters are never hard-coded here: the P_* sheets are the
'   source, and M_Setup only writes their defaults.
'
' UPDATED
'   2026-12-23
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const PARAMETER_TABLES          As Long = 38                'Tables that LoadAllParameters loads
    Private Const PARAMETERS_AS_DELIVERED   As String = "AS DELIVERED"  'Every compared value as delivered
    Private Const PARAMETERS_MODIFIED       As String = "MODIFIED"      'A key or row differs from the delivered table
    Private Const PARAMETERS_NOT_COMPARED   As String = "NOT COMPARED"  'A table has no delivered copy
    Private Const BINARY_COMPARE            As Long = 0                 'vbBinaryCompare: the codes match exactly

'-------------------------------------------------------------------------------
' PRIVATE STATE
'-------------------------------------------------------------------------------
    'Comparison with the delivered tables (#534)
    Private mParametersStatus   As String   'Result of the last CompareDeliveredParameters call

    'Settings
    Private mReportingCcy       As String   'Reporting currency, upper case
    Private mGirrSpecifiedOn    As Boolean  'True when the GIRR specified-currency discretion is on
    Private mFxSpecifiedOn      As Boolean  'True when the FX specified-pair discretion is on
    Private mFxCurvDivisorOn    As Boolean  'True when the FX curvature divisor applies to options not referencing the reporting currency
    Private mFxCurvDivisorAllOn As Boolean  'True when the FX curvature divisor applies to all FX instruments
    Private mMarketRiskMult     As Double   'Multiplier of the total requirement (MARKET_RISK_MULTIPLIER)
    Private mComSpotTenor       As String   'Treatment of a commodity tenor of 0: COM_SPOT_CRR or COM_SPOT_MAR (COM_SPOT_TENOR)
    Private mOffshoreCcyMapOn   As Boolean  'True when the currency rows of CURRENCY_MAP apply (OFFSHORE_CCY_MAP)

    'General
    Private mHighMult       As Double       'Multiplier of the high correlation scenario
    Private mLowMult        As Double       'Multiplier of the low correlation scenario
    Private mSbmMult        As Double       'Multiplier of the sensitivities-based method (SBM_MULTIPLIER)
    Private mCurrencies     As Collection   'Currencies of CURRENCIES, the GIRR and FX buckets a run accepts
    Private mMapN           As Long         'Rows of CURRENCY_MAP
    Private mMapIdx         As Collection   'Row of each source code of CURRENCY_MAP, keyed by the code
    Private mMapCcy()       As String       'Regulatory currency of each row of CURRENCY_MAP, blank for a commodity
    Private mMapBucket()    As String       'Commodity bucket of each row of CURRENCY_MAP, blank for a currency
    Private mVegaAlpha      As Double       'Vega alpha
    Private mVegaRWCount    As Long         'Number of vega risk weight rows
    Private mVegaRWClass()  As String       'Risk class of each vega risk weight row
    Private mVegaRWBucket() As String       'Bucket label of each vega risk weight row, * for every other bucket
    Private mVegaRWValue()  As Double       'Vega risk weight of each row
    Private mGirrTenors()   As Double       'GIRR vertex tenors
    Private mGirrTenorN     As Long         'Number of GIRR vertex tenors
    Private mCsrTenors()    As Double       'CSR vertex tenors
    Private mCsrTenorN      As Long         'Number of CSR vertex tenors
    Private mComTenors()    As Double       'Commodity vertex tenors
    Private mComTenorN      As Long         'Number of commodity vertex tenors
    Private mVegaMats()     As Double       'Vega vertex maturities
    Private mVegaMatN       As Long         'Number of vega vertex maturities

    'GIRR
    Private mGirrRWTenor()      As Double       'Tenor of each GIRR risk weight row
    Private mGirrRWValue()      As Double       'Risk weight of each GIRR risk weight row
    Private mGirrRWCount        As Long         'Number of GIRR risk weight rows
    Private mGirrTheta          As Double       'Theta of the tenor correlation (THETA)
    Private mGirrRhoFloor       As Double       'Floor of the tenor correlation (RHO_FLOOR)
    Private mGirrRhoDiffCurve   As Double       'Correlation between different curves (RHO_DIFF_CURVE)
    Private mGirrRhoInflation   As Double       'Correlation of the inflation risk factor (RHO_INFLATION)
    Private mGirrRhoXccy        As Double       'Correlation of the cross-currency basis risk factor (RHO_XCCY)
    Private mGirrRWInflation    As Double       'Inflation risk weight (RW_INFLATION)
    Private mGirrRWXccy         As Double       'Cross-currency basis risk weight (RW_XCCY)
    Private mGirrGamma          As Double       'Gamma between GIRR buckets (GAMMA)
    Private mGirrSpecDivisor    As Double       'Divisor of the specified-currency discretion (SPECIFIED_DIVISOR)
    Private mGirrSpecCcy        As Collection   'Specified currencies, keyed by currency
    Private mGirrInflPerCcy     As Boolean      'True when inflation is one risk factor per currency (INFLATION_RISK_FACTOR)
    Private mGirrXccyBases      As Collection   'Admitted cross-currency bases, keyed by currency; none admits every basis
    Private mGirrXccyBaseList   As String       'Admitted cross-currency bases as text, for the log
    Private mGirrGammaPairIdx   As Collection   'Row of each currency pair with a gamma of its own, keyed A|B in both orders
    Private mGirrGammaPairN     As Long         'Number of rows of GIRR_GAMMA_PAIRS
    Private mGirrGammaPair()    As Double       'Gamma of each row of GIRR_GAMMA_PAIRS

    'CSR non-securitization
    Private mCsrN               As Long         'Highest CSR bucket number
    Private mCsrRating()        As String       'Rating group of each bucket
    Private mCsrGroup()         As String       'Sector group of each bucket
    Private mCsrType()          As String       'Type of each bucket
    Private mCsrSubLabels()     As String       'Sub-bucket labels of each bucket with one risk weight per step
    Private mCsrRWIdx           As Collection   'Row of each risk weight label (bucket or sub-bucket)
    Private mCsrRowRW()         As Double       'Risk weight of each row of CSR_BUCKETS
    Private mCsrRhoName         As Double       'Name correlation (RHO_NAME)
    Private mCsrRhoNameIndex    As Double       'Name correlation of index buckets (RHO_NAME_INDEX)
    Private mCsrRhoTenor        As Double       'Tenor correlation (RHO_TENOR)
    Private mCsrRhoBasis        As Double       'Basis correlation (RHO_BASIS)
    Private mCsrGroupIdx        As Collection   'Row of each sector group in the sector matrix
    Private mCsrSector()        As Double       'Sector gamma matrix
    Private mCsrRatingIdx       As Collection   'Row of each rating group in the rating matrix
    Private mCsrRatingGamma()   As Double       'Rating factor matrix

    'CSR securitization not included in the ACTP
    Private mCsrSecN            As Long         'Number of rows of CSR_SEC_NCTP_BUCKETS
    Private mCsrSecIdx          As Collection   'Row of each bucket, keyed by bucket label
    Private mCsrSecType()       As String       'Type of each row: TRANCHE or OTHER
    Private mCsrSecRW()         As Double       'Risk weight of each row
    Private mCsrSecRhoTranche   As Double       'Correlation between different tranches (RHO_TRANCHE)
    Private mCsrSecRhoTenor     As Double       'Tenor correlation (RHO_TENOR)
    Private mCsrSecRhoBasis     As Double       'Basis correlation (RHO_BASIS)
    Private mCsrSecGamma        As Double       'Gamma between buckets (GAMMA)
    Private mCsrSecOtherAdded   As Boolean      'True when an OTHER bucket is added outside the square root (OTHER_ADDED)

    'CSR securitization included in the ACTP
    Private mCsrCtpN                As Long         'Number of rows of CSR_SEC_CTP_BUCKETS
    Private mCsrCtpIdx              As Collection   'Row of each bucket, keyed by bucket label
    Private mCsrCtpLabel()          As String       'Bucket label of each row
    Private mCsrCtpRating()         As String       'Rating group of each row
    Private mCsrCtpGroup()          As String       'Sector group of each row, a group of CSR_GAMMA_SECTOR
    Private mCsrCtpType()           As String       'Type of each row: NAME or OTHER
    Private mCsrCtpRW()             As Double       'Risk weight of each row
    Private mCsrCtpRhoName          As Double       'Name correlation (RHO_NAME)
    Private mCsrCtpRhoTenor         As Double       'Tenor correlation (RHO_TENOR)
    Private mCsrCtpRhoBasis         As Double       'Basis correlation (RHO_BASIS)
    Private mCsrCtpRatingIdx        As Collection   'Row of each rating group in the rating matrix
    Private mCsrCtpRatingGamma()    As Double       'Rating factor matrix

    'Equity
    Private mEqN            As Long     'Highest equity bucket number
    Private mEqType()       As String   'Type of each bucket
    Private mEqRWSpot()     As Double   'Spot risk weight of each bucket
    Private mEqRWRepo()     As Double   'Repo risk weight of each bucket
    Private mEqRhoName()    As Double   'Name correlation of each bucket
    Private mEqRhoSpotRepo  As Double   'Spot-repo correlation (RHO_SPOT_REPO)
    Private mEqGamma()      As Double   'Cross-bucket gamma matrix

    'Commodity
    Private mComN           As Long         'Number of rows of COM_BUCKETS
    Private mComIdx         As Collection   'Row of each bucket in COM_BUCKETS, keyed by bucket label
    Private mComLastLabel   As String       'Bucket label of the last row lookup
    Private mComLastRow     As Long         'Row of the last row lookup, 0 before the first one
    Private mComRW()        As Double       'Risk weight of each bucket row
    Private mComRhoCty()    As Double       'Commodity correlation of each bucket row
    Private mComTenorDiv()  As Double       'Divisor of the tenor correlation of each bucket row (RHO_TENOR_DIVISOR)
    Private mComRhoTenor    As Double       'Tenor correlation (RHO_TENOR)
    Private mComRhoBasis    As Double       'Basis correlation (RHO_BASIS)
    Private mComSpotVertex  As Double       'Vertex that takes a sensitivity with a tenor of 0; 0 leaves it there (SPOT_VERTEX)
    Private mComGammaRow()  As Long         'Row of each bucket row in COM_GAMMA
    Private mComGamma()     As Double       'Cross-bucket gamma matrix, by row of COM_GAMMA

    'FX
    Private mFxRW           As Double       'FX risk weight (RW)
    Private mFxGamma        As Double       'Gamma between FX buckets (GAMMA)
    Private mFxSpecDivisor  As Double       'Divisor of the specified-pair discretion (SPECIFIED_DIVISOR)
    Private mFxCurvDivisor  As Double       'Divisor of the curvature discretion (CURVATURE_DIVISOR)
    Private mFxSpecPairs    As Collection   'Specified currency pairs, keyed by pair
    Private mFxCrossesOn    As Boolean      'True when a first-order cross of two listed pairs counts as listed (FIRST_ORDER_CROSSES)
    Private mFxPairIdx      As Collection   'Row of each currency pair with a risk weight of its own, keyed A/B in both orders
    Private mFxPairN        As Long         'Number of rows of FX_RW_PAIRS
    Private mFxPairIsRW()   As Boolean      'True when the row gives the risk weight, False when it gives a divisor
    Private mFxPairValue()  As Double       'Risk weight or divisor of each row of FX_RW_PAIRS

    'DRC
    Private mDrcRW              As Collection   'Risk weight by credit quality
    Private mDrcLGD             As Collection   'Loss given default by seniority
    Private mDrcRank            As Collection   'Rank by seniority
    Private mDrcBuckets         As Collection   'Position of each bucket, keyed by bucket name
    Private mDrcBucketNames()   As String       'Bucket names in table order
    Private mDrcMinMat          As Double       'Minimum maturity (MIN_MATURITY)
    Private mDrcMaxMat          As Double       'Maximum maturity (MAX_MATURITY)
    Private mDrcEquityAnyMat    As Boolean      'True when a cash equity may take any maturity (EQUITY_ANY_MATURITY)

    'DRC of the securitizations
    Private mDrcSecRwFactor         As Double       'Factor of the non-trading book risk weight (RW_FACTOR)
    Private mDrcSecNegFactor        As Double       'Factor of a negative ACTP bucket (ACTP_NEGATIVE_FACTOR)
    Private mDrcSecBuckets          As Collection   'Position of each bucket not in the ACTP, keyed by bucket name
    Private mDrcSecBucketNames()    As String       'Bucket names in table order

    'RRAO
    Private mRraoRW     As Collection   'Risk weight by category
    Private mRraoMult   As Collection   'Multiplier by category


'
'-------------------------------------------------------------------------------
'
'                                    LOADING
'
'-------------------------------------------------------------------------------
'

Public Sub LoadAllParameters(ByRef tables As Variant)

'
'-------------------------------------------------------------------------------
'                              LOAD ALL PARAMETERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Loads the run settings and every parameter table into module storage.
'
' WHY THIS EXISTS
'   Every run starts from the current content of the Control and P_* sheets, so the
'   parameters are loaded again at each call and replace those of the previous run.
'
' INPUTS
'   tables
'     Parameter tables that the input layer read for this run
'     (CORE_Input.ReadParameterTables on the tables of ParameterTableNames)
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls the loaders in order:
'     - LoadSettings
'     - LoadGeneral
'     - LoadGirr
'     - LoadCsr
'     - LoadCsrSec
'     - LoadCsrCtp
'     - LoadEquity
'     - LoadCommodity
'     - LoadCurrencyMap, after the currencies and the commodity buckets it checks
'     - LoadFx
'     - LoadDrc
'     - LoadDrcSec
'     - LoadRrao
'
' ERROR POLICY
'   Does not handle errors: a missing table or an invalid value raises from the loaders
'   (CORE_Util).
'
' DEPENDENCIES
'   LoadSettings, LoadGeneral, LoadGirr, LoadCsr, LoadCsrSec, LoadCsrCtp, LoadEquity,
'   LoadCommodity, LoadCurrencyMap, LoadFx, LoadDrc, LoadDrcSec, LoadRrao.
'
' NOTES
'   The module does not reach a worksheet (#475): the caller reads the tables and
'   passes them.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' LOAD PARAMETERS
'-------------------------------------------------------------------------------
    'Read the run settings of the Control sheet
        LoadSettings tables
    'Read the general parameters
        LoadGeneral tables
    'Read the GIRR parameters
        LoadGirr tables
    'Read the CSR parameters
        LoadCsr tables
    'Read the CSR securitization (non-ACTP) parameters
        LoadCsrSec tables
    'Read the CSR securitization (ACTP) parameters, after the CSR sector matrix they share
        LoadCsrCtp tables
    'Read the equity parameters
        LoadEquity tables
    'Read the commodity parameters
        LoadCommodity tables
    'Read the map of the codes of the bank's systems, after the currencies and buckets it names
        LoadCurrencyMap tables
    'Read the FX parameters
        LoadFx tables
    'Read the DRC parameters
        LoadDrc tables
    'Read the DRC parameters of the securitizations
        LoadDrcSec tables
    'Read the RRAO parameters
        LoadRrao tables

End Sub

Public Function ParameterTableNames() As Variant

'
'-------------------------------------------------------------------------------
'                           NAME THE PARAMETER TABLES
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the sheet and the tag of every table that LoadAllParameters loads.
'
' WHY THIS EXISTS
'   The loaders do not reach a worksheet (#475). The input layer reads the tables
'   before the load, and this list tells it which ones.
'
' INPUTS
'   None
'
' RETURNS
'   An array (1 To PARAMETER_TABLES, 1 To 4) with the sheet name in column 1, the tag,
'   without brackets, in column 2, the key columns in column 3 and the columns that
'   CompareDeliveredParameters compares in column 4, in the order the loaders take the
'   tables. Columns are numbered from 1 and separated by commas; * stands for every
'   column after the first (a matrix), and an empty text for none (a list).
'
' BEHAVIOR
'   Names the table of Control and the tables of the nine P_* sheets.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   NameTable; SH_CONTROL and the SH_P_* sheet names (CORE_Config).
'
' NOTES
'   A table that a loader takes and this list does not name stops the run
'   (CORE_Util.ParameterTable); a repository test compares the two.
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
    Const PROC_NAME             As String = "CORE_Params.ParameterTableNames"

    Dim TableNames()            As Variant  'Sheet and tag of each table
    Dim TableCount              As Long     'Tables named so far

'-------------------------------------------------------------------------------
' NAME TABLES
'-------------------------------------------------------------------------------
    'Name each table by its sheet and its tag
        ReDim TableNames(1 To PARAMETER_TABLES, 1 To 4)
        NameTable TableNames, TableCount, SH_CONTROL, "SETTINGS", "1", "2"
        NameTable TableNames, TableCount, SH_P_GENERAL, "CORR_SCENARIOS", "1", "2"
        NameTable TableNames, TableCount, SH_P_GENERAL, "VEGA", "1", "2"
        NameTable TableNames, TableCount, SH_P_GENERAL, "VEGA_RW", "1,2", "3"
        NameTable TableNames, TableCount, SH_P_GENERAL, "VERTICES", "1", "2"
        NameTable TableNames, TableCount, SH_P_GENERAL, "AGGREGATION", "1", "2"
        NameTable TableNames, TableCount, SH_P_GENERAL, "CURRENCIES", "1", ""
        NameTable TableNames, TableCount, SH_P_GIRR, "GIRR_RW", "1", "2"
        NameTable TableNames, TableCount, SH_P_GIRR, "GIRR_PARAMS", "1", "2"
        NameTable TableNames, TableCount, SH_P_GIRR, "GIRR_SPECIFIED_CCY", "1", ""
        NameTable TableNames, TableCount, SH_P_GIRR, "GIRR_XCCY_BASES", "1", ""
        NameTable TableNames, TableCount, SH_P_GIRR, "GIRR_GAMMA_PAIRS", "1,2", "3"
        NameTable TableNames, TableCount, SH_P_CSR, "CSR_BUCKETS", "1", "3,4,5,6"
        NameTable TableNames, TableCount, SH_P_CSR, "CSR_PARAMS", "1", "2"
        NameTable TableNames, TableCount, SH_P_CSR, "CSR_GAMMA_SECTOR", "1", "*"
        NameTable TableNames, TableCount, SH_P_CSR, "CSR_GAMMA_RATING", "1", "*"
        NameTable TableNames, TableCount, SH_P_CSR_SEC, "CSR_SEC_NCTP_BUCKETS", "1", "4,5"
        NameTable TableNames, TableCount, SH_P_CSR_SEC, "CSR_SEC_NCTP_PARAMS", "1", "2"
        NameTable TableNames, TableCount, SH_P_CSR_SEC, "CSR_SEC_CTP_BUCKETS", "1", "3,4,5,6"
        NameTable TableNames, TableCount, SH_P_CSR_SEC, "CSR_SEC_CTP_PARAMS", "1", "2"
        NameTable TableNames, TableCount, SH_P_CSR_SEC, "CSR_SEC_CTP_GAMMA_RATING", "1", "*"
        NameTable TableNames, TableCount, SH_P_EQ, "EQ_BUCKETS", "1", "3,4,5,6"
        NameTable TableNames, TableCount, SH_P_EQ, "EQ_GAMMA", "1", "*"
        NameTable TableNames, TableCount, SH_P_EQ, "EQ_PARAMS", "1", "2"
        NameTable TableNames, TableCount, SH_P_COM, "COM_BUCKETS", "1", "3,4,5"
        NameTable TableNames, TableCount, SH_P_COM, "COM_PARAMS", "1", "2"
        NameTable TableNames, TableCount, SH_P_COM, "COM_GAMMA", "1", "*"
        NameTable TableNames, TableCount, SH_P_GENERAL, "CURRENCY_MAP", "1", "2,3"
        NameTable TableNames, TableCount, SH_P_FX, "FX_PARAMS", "1", "2"
        NameTable TableNames, TableCount, SH_P_FX, "FX_RW_PAIRS", "1", "2,3"
        NameTable TableNames, TableCount, SH_P_FX, "FX_SPECIFIED_PAIRS", "1", ""
        NameTable TableNames, TableCount, SH_P_DRC, "DRC_RW", "1", "2"
        NameTable TableNames, TableCount, SH_P_DRC, "DRC_SENIORITY", "1", "2,3"
        NameTable TableNames, TableCount, SH_P_DRC, "DRC_BUCKETS", "1", ""
        NameTable TableNames, TableCount, SH_P_DRC, "DRC_PARAMS", "1", "2"
        NameTable TableNames, TableCount, SH_P_DRC, "DRC_SEC_PARAMS", "1", "2"
        NameTable TableNames, TableCount, SH_P_DRC, "DRC_SEC_BUCKETS", "1", ""
        NameTable TableNames, TableCount, SH_P_RRAO, "RRAO_RW", "1", "2,3"

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the names
        ParameterTableNames = TableNames

End Function

Private Sub NameTable( _
    ByRef tableNames As Variant, _
    ByRef tableCount As Long, _
    ByVal sheetName As String, _
    ByVal tag As String, _
    ByVal keyColumns As String, _
    ByVal comparedColumns As String)
'
'-------------------------------------------------------------------------------
'                            NAME A PARAMETER TABLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Adds the sheet and the tag of a table to the list of ParameterTableNames.
'
' INPUTS
'   tableNames
'     List being filled
'
'   tableCount
'     Tables named so far; receives the new count
'
'   sheetName, tag
'     Sheet and tag of the table
'
'   keyColumns, comparedColumns
'     Columns that name a row and columns the run reads in a row, as
'     CompareDeliveredParameters compares them (#534); a repository test checks them
'     against the read columns of docs/contracts.json
'
' RETURNS
'   Nothing
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ADD NAME
'-------------------------------------------------------------------------------
    'Add the sheet and the tag in the next row
        tableCount = tableCount + 1
        tableNames(tableCount, 1) = sheetName
        tableNames(tableCount, 2) = tag
        tableNames(tableCount, 3) = keyColumns
        tableNames(tableCount, 4) = comparedColumns

End Sub

Public Function DeliveredTableNames() As Variant

'
'-------------------------------------------------------------------------------
'                    NAME THE DELIVERED COPIES OF THE TABLES
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the list of ParameterTableNames with the hidden sheet Delivered in place of
'   the sheet of each table.
'
' WHY THIS EXISTS
'   The build of the template copies every parameter table, under its own tag, to the
'   hidden sheet Delivered (#534). The input layer reads the copies with this list, and
'   CompareDeliveredParameters compares them with the tables of the run.
'
' INPUTS
'   None
'
' RETURNS
'   An array with the bounds and the columns of ParameterTableNames, column 1 holding
'   SH_DELIVERED.
'
' BEHAVIOR
'   Takes ParameterTableNames and writes SH_DELIVERED in the sheet column of each row.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   ParameterTableNames; SH_DELIVERED (CORE_Config).
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Params.DeliveredTableNames"

    Dim TableNames              As Variant  'Sheet, tag and columns of each table
    Dim TableIndex              As Long     'Table being renamed

'-------------------------------------------------------------------------------
' NAME COPIES
'-------------------------------------------------------------------------------
    'Name the hidden sheet in place of the sheet of each table
        TableNames = ParameterTableNames()
        For TableIndex = LBound(TableNames, 1) To UBound(TableNames, 1)
            TableNames(TableIndex, 1) = SH_DELIVERED
        Next TableIndex
        DeliveredTableNames = TableNames

End Function

Public Function CompareDeliveredParameters( _
    ByRef tables As Variant, _
    ByRef delivered As Variant) As String
'
'-------------------------------------------------------------------------------
'               COMPARE THE PARAMETERS WITH THE DELIVERED VALUES
'-------------------------------------------------------------------------------
' PURPOSE
'   Compares every setting and parameter table of the run with its delivered copy,
'   logs one warning for each key or row that differs, and returns whether the
'   parameters are as delivered.
'
' WHY THIS EXISTS
'   Every regulatory value is an editable parameter, so a run can leave the delivered
'   CRR3 treatment without any sign in its outputs. The comparison makes each change
'   visible on Log and Out_Summary (#534). A modified profile is a legitimate use:
'   the run goes on.
'
' INPUTS
'   tables
'     Tables of the run, as CORE_Input.ReadParameterTables returned them for
'     ParameterTableNames
'
'   delivered
'     Delivered copies, as CORE_Input.ReadParameterTables returned them for
'     DeliveredTableNames
'
' RETURNS
'   PARAMETERS_MODIFIED when a key or row differs, else PARAMETERS_NOT_COMPARED when
'   a table has no delivered copy, else PARAMETERS_AS_DELIVERED.
'
' BEHAVIOR
'   For each table, in the order of ParameterTableNames, compares the rows by their
'   key columns and, in each row, the columns the run reads, as ParameterTableNames
'   lists them:
'     - a row whose compared values differ: one warning naming the key, each column,
'       its value and the delivered value
'     - a row that the delivered copy does not have: one warning
'     - a row of the delivered copy that the table does not have: one warning
'   A key on two rows counts once, at its first row. REPORTING_CCY on SETTINGS is a
'   choice of the run and is not compared. A table without a delivered copy is
'   logged and not compared; when no table has one, one warning says so.
'   Keeps the result for ParametersStatus.
'
' ERROR POLICY
'   None: a difference is a warning (PARAM-MODIFIED, PARAM-ADDED, PARAM-REMOVED,
'   PARAM-TABLE-NOT-DELIVERED, PARAM-DELIVERED-MISSING).
'
' DEPENDENCIES
'   ParameterTableNames, CompareTable; LogMessage (CORE_Util); TABLE_FIELD_* (CORE_Util);
'   SH_DELIVERED (CORE_Config).
'
' NOTES
'   The tables of the run are valid: the caller compares them after LoadAllParameters.
'   The values are compared as the run reads them: numbers by value, flags by their
'   meaning, texts in upper case without the spaces around them.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Params.CompareDeliveredParameters"

    Dim TableNames              As Variant  'Sheet, tag and columns of each table
    Dim TableIndex              As Long     'Table being compared
    Dim Modified                As Long     'Keys and rows that differ
    Dim Missing                 As Long     'Tables without a delivered copy

'-------------------------------------------------------------------------------
' COMPARE TABLES
'-------------------------------------------------------------------------------
    'Compare each table that has a delivered copy, and count the tables that have none
        TableNames = ParameterTableNames()
        For TableIndex = LBound(TableNames, 1) To UBound(TableNames, 1)
            If delivered(TableIndex, TABLE_FIELD_ERROR) <> 0 Then
                Missing = Missing + 1
            Else
                Modified = Modified + CompareTable(tables, delivered, TableIndex, _
                    CStr(TableNames(TableIndex, 3)), CStr(TableNames(TableIndex, 4)))
            End If
        Next TableIndex
    'Log the tables without a delivered copy: one warning when no table has one
        If Missing = UBound(TableNames, 1) - LBound(TableNames, 1) + 1 Then
            LogMessage "WARN", SH_DELIVERED, "The workbook keeps no delivered parameters (sheet " & SH_DELIVERED & _
                "); the parameters were not compared", findingCode:="PARAM-DELIVERED-MISSING", findingField:=SH_DELIVERED
        ElseIf Missing > 0 Then
            For TableIndex = LBound(TableNames, 1) To UBound(TableNames, 1)
                If delivered(TableIndex, TABLE_FIELD_ERROR) <> 0 Then
                    LogMessage "WARN", CStr(TableNames(TableIndex, 1)), "[" & TableNames(TableIndex, 2) & _
                        "] has no delivered copy on " & SH_DELIVERED & "; not compared", _
                        findingReference:=TableNames(TableIndex, 2), findingCode:="PARAM-TABLE-NOT-DELIVERED", _
                        findingField:=SH_DELIVERED
                End If
            Next TableIndex
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Keep and return the result
        If Modified > 0 Then
            mParametersStatus = PARAMETERS_MODIFIED
        ElseIf Missing > 0 Then
            mParametersStatus = PARAMETERS_NOT_COMPARED
        Else
            mParametersStatus = PARAMETERS_AS_DELIVERED
        End If
        CompareDeliveredParameters = mParametersStatus

End Function

Public Function ParametersStatus() As String

'
'-------------------------------------------------------------------------------
'                 TELL WHETHER THE PARAMETERS ARE AS DELIVERED
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the result of the last CompareDeliveredParameters call.
'
' INPUTS
'   None
'
' RETURNS
'   PARAMETERS_AS_DELIVERED, PARAMETERS_MODIFIED or PARAMETERS_NOT_COMPARED; the last
'   one before any comparison.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the result kept by the last comparison
        If mParametersStatus = vbNullString Then
            ParametersStatus = PARAMETERS_NOT_COMPARED
        Else
            ParametersStatus = mParametersStatus
        End If

End Function

Private Function CompareTable( _
    ByRef tables As Variant, _
    ByRef delivered As Variant, _
    ByVal tableIndex As Long, _
    ByVal keyColumns As String, _
    ByVal comparedColumns As String) As Long
'
'-------------------------------------------------------------------------------
'                   COMPARE ONE TABLE WITH ITS DELIVERED COPY
'-------------------------------------------------------------------------------
' PURPOSE
'   Logs one warning for each row of a table that differs from its delivered copy, is
'   not in it, or is missing from the table, and returns their number.
'
' WHY THIS EXISTS
'   CompareDeliveredParameters compares each parameter table with its delivered copy;
'   this function does it for one table, so that each row that changed has its own warning.
'
' INPUTS
'   tables, delivered
'     Tables of the run and their delivered copies, in the same order
'
'   tableIndex
'     Row of the table in both arrays
'
'   keyColumns
'     Columns that name a row, separated by commas
'
'   comparedColumns
'     Columns compared in each row, separated by commas; * for every column after the
'     first (a matrix); empty for a list, whose rows are only present or missing
'
' RETURNS
'   The number of warnings logged.
'
' BEHAVIOR
'   Takes the rows of the table and of its copy, and indexes the rows of the copy by their
'   key, the first row of a key only. Logs a warning for each row of the table that differs
'   from the copy or is not in it, then one for each row of the copy that the table does not
'   have.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   DeliveredRowKey, RowDifferences, ColumnCaption; KeyExists, LogMessage, TABLE_FIELD_* (CORE_Util).
'
' NOTES
'   The field of a warning is the caption of the first column that differs, or of the
'   first key column for a row that is added or missing.
'
'   A matrix gives the column of each group by the position of its row (LoadCsr,
'   LoadCsrCtp, LoadCommodity), so a row of a matrix at another position than in the
'   delivered copy differs too: its warning starts with the two positions, and its field
'   is the first key column.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Params.CompareTable"

    Dim SheetName               As String       'Sheet of the table
    Dim Tag                     As String       'Tag of the table
    Dim Current                 As Variant      'Rows of the table
    Dim CurrentRows             As Long         'Number of rows of the table
    Dim CurrentColumns          As Long         'Number of columns of the table
    Dim CopyData                As Variant      'Rows of the delivered copy
    Dim CopyRows                As Long         'Number of rows of the delivered copy
    Dim CopyColumns             As Long         'Number of columns of the delivered copy
    Dim Captions                As Variant      'Captions of the header of the delivered copy
    Dim Keys                    As Variant      'Key columns
    Dim CopyIndex               As Collection   'Row of the delivered copy by key
    Dim Seen                    As Collection   'Keys of the table met so far
    Dim RowIndex                As Long         'Row being compared
    Dim KeyText                 As String       'Key of the row, to match the rows
    Dim KeyShown                As String       'Key of the row, as the Log shows it
    Dim Detail                  As String       'Differences of the row
    Dim DetailField             As String       'Caption of the first column that differs
    Dim KeyField                As String       'Caption of the first key column
    Dim Logged                  As Long         'Warnings logged

'-------------------------------------------------------------------------------
' READ TABLES
'-------------------------------------------------------------------------------
    'Take the rows of the table and of its copy
        SheetName = CStr(tables(tableIndex, TABLE_FIELD_SHEET))
        Tag = CStr(tables(tableIndex, TABLE_FIELD_TAG))
        Current = tables(tableIndex, TABLE_FIELD_DATA)
        CurrentRows = CLng(tables(tableIndex, TABLE_FIELD_ROWS))
        CurrentColumns = CLng(tables(tableIndex, TABLE_FIELD_COLUMNS))
        CopyData = delivered(tableIndex, TABLE_FIELD_DATA)
        CopyRows = CLng(delivered(tableIndex, TABLE_FIELD_ROWS))
        CopyColumns = CLng(delivered(tableIndex, TABLE_FIELD_COLUMNS))
        Captions = delivered(tableIndex, TABLE_FIELD_HEADER)
        Keys = Split(keyColumns, ",")
        KeyField = ColumnCaption(Captions, CLng(Keys(0)))
    'Index the rows of the copy by their key, the first row of a key only
        Set CopyIndex = New Collection
        For RowIndex = 1 To CopyRows
            KeyText = DeliveredRowKey(CopyData, RowIndex, CopyColumns, Keys, False)
            If Not KeyExists(CopyIndex, KeyText) Then CopyIndex.Add RowIndex, KeyText
        Next RowIndex

'-------------------------------------------------------------------------------
' COMPARE ROWS
'-------------------------------------------------------------------------------
    'Log each row of the table that differs from the copy or is not in it
        Set Seen = New Collection
        For RowIndex = 1 To CurrentRows
            KeyText = DeliveredRowKey(Current, RowIndex, CurrentColumns, Keys, False)
            If Not KeyExists(Seen, KeyText) And Not IsExcludedKey(Tag, KeyText) Then
                Seen.Add RowIndex, KeyText
                KeyShown = DeliveredRowKey(Current, RowIndex, CurrentColumns, Keys, True)
                If Not KeyExists(CopyIndex, KeyText) Then
                    LogMessage "WARN", SheetName, "[" & Tag & "] row " & KeyShown & " is not in the delivered table", _
                        findingReference:=KeyShown, findingCode:="PARAM-ADDED", findingField:=KeyField
                    Logged = Logged + 1
                Else
                    Detail = RowDifferences(Current, RowIndex, CurrentColumns, CopyData, _
                        CLng(CopyIndex.Item(KeyText)), _
                        CopyColumns, Captions, comparedColumns, DetailField)
                    'A matrix gives the column of each group by the position of its row: a moved row counts
                    If comparedColumns = "*" And CLng(CopyIndex.Item(KeyText)) <> RowIndex Then
                        If Detail <> vbNullString Then Detail = "; " & Detail
                        Detail = "position is " & RowIndex & " (delivered " & CLng(CopyIndex.Item(KeyText)) & ")" & Detail
                        DetailField = KeyField
                    End If
                    If Detail <> vbNullString Then
                        LogMessage "WARN", SheetName, "[" & Tag & "] row " & KeyShown & ": " & Detail, _
                            findingReference:=KeyShown, findingCode:="PARAM-MODIFIED", findingField:=DetailField
                        Logged = Logged + 1
                    End If
                End If
            End If
        Next RowIndex
    'Log each row of the copy that the table does not have
        For RowIndex = 1 To CopyRows
            KeyText = DeliveredRowKey(CopyData, RowIndex, CopyColumns, Keys, False)
            If CLng(CopyIndex.Item(KeyText)) = RowIndex And Not KeyExists(Seen, KeyText) And _
                Not IsExcludedKey(Tag, KeyText) Then
                KeyShown = DeliveredRowKey(CopyData, RowIndex, CopyColumns, Keys, True)
                LogMessage "WARN", SheetName, "[" & Tag & "] row " & KeyShown & " of the delivered table is missing", _
                    findingReference:=KeyShown, findingCode:="PARAM-REMOVED", findingField:=KeyField
                Logged = Logged + 1
            End If
        Next RowIndex

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the number of warnings
        CompareTable = Logged
    'Release the object references
        Set CopyIndex = Nothing
        Set Seen = Nothing

End Function

Private Function IsExcludedKey(ByVal tag As String, ByVal keyText As String) As Boolean

'
'-------------------------------------------------------------------------------
'                        TELL A KEY THAT IS NOT COMPARED
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True for REPORTING_CCY on SETTINGS: a choice of the run, not a parameter.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Leave out the reporting currency
        IsExcludedKey = (tag = "SETTINGS" And keyText = "REPORTING_CCY")

End Function

Private Function DeliveredRowKey( _
    ByRef tableData As Variant, _
    ByVal rowIndex As Long, _
    ByVal columnCount As Long, _
    ByRef keys As Variant, _
    ByVal shown As Boolean) As String
'
'-------------------------------------------------------------------------------
'                             NAME A ROW BY ITS KEY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the key of a row: the values of its key columns, separated by a comma and
'   a space.
'
' INPUTS
'   tableData, rowIndex, columnCount
'     Rows of a table, the row and the number of columns
'
'   keys
'     Key columns, as texts
'
'   shown
'     True for the key as the Log shows it, False for the key that matches the rows
'
' RETURNS
'   The key.
'
' DEPENDENCIES
'   CellOf, ValueKey, ValueShown
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim KeyIndex                As Long     'Key column being read
    Dim Part                    As String   'Value of the key column

'-------------------------------------------------------------------------------
' BUILD KEY
'-------------------------------------------------------------------------------
    'Join the values of the key columns
        For KeyIndex = LBound(keys) To UBound(keys)
            If shown Then
                Part = ValueShown(CellOf(tableData, rowIndex, CLng(keys(KeyIndex)), columnCount))
            Else
                Part = ValueKey(CellOf(tableData, rowIndex, CLng(keys(KeyIndex)), columnCount))
            End If
            If KeyIndex > LBound(keys) Then DeliveredRowKey = DeliveredRowKey & ", "
            DeliveredRowKey = DeliveredRowKey & Part
        Next KeyIndex

End Function

Private Function RowDifferences( _
    ByRef tableRows As Variant, _
    ByVal tableRow As Long, _
    ByVal tableColumns As Long, _
    ByRef copyRows As Variant, _
    ByVal copyRow As Long, _
    ByVal copyColumns As Long, _
    ByRef captions As Variant, _
    ByVal comparedColumns As String, _
    ByRef firstField As String) As String
'
'-------------------------------------------------------------------------------
'                   DESCRIBE HOW A ROW DIFFERS FROM ITS COPY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns, for each compared column whose value differs from the delivered one, the
'   column, the value and the delivered value; an empty text when none differs.
'
' WHY THIS EXISTS
'   CompareTable logs one warning per row; this function writes the part of the warning
'   that names the values that differ.
'
' INPUTS
'   tableRows, tableRow, tableColumns
'     Rows of the table, the row and the number of columns
'
'   copyRows, copyRow, copyColumns
'     Rows of the delivered copy, the row with the same key and the number of columns
'
'   captions
'     Captions of the header of the copy
'
'   comparedColumns
'     Columns compared, separated by commas; * for every column after the first
'
'   firstField
'     Set to the caption of the first column that differs, the field of the warning;
'     empty when none differs
'
' RETURNS
'   "<column> is <value> (delivered <value>)" for each column that differs, separated
'   by a semicolon and a space; a column of a matrix is named "column <caption>".
'
' BEHAVIOR
'   Lists the compared columns, every column after the first for a matrix, then describes
'   each column whose value is not the delivered one (SameParameterValue).
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   CellOf, ColumnCaption, SameParameterValue, ValueShown
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Params.RowDifferences"

    Dim ComparedList            As Variant  'Columns compared
    Dim ListIndex               As Long     'Position in the list
    Dim LastColumn              As Long     'Last column of a matrix
    Dim ColumnNumber            As Long     'Number of the column
    Dim ColumnName              As String   'Name of the column
    Dim TableValue              As Variant  'Value of the table
    Dim CopyValue               As Variant  'Value of the copy

'-------------------------------------------------------------------------------
' LIST COLUMNS
'-------------------------------------------------------------------------------
    'Take every column after the first for a matrix, none for a list
        firstField = vbNullString
        If comparedColumns = vbNullString Then Exit Function
        If comparedColumns = "*" Then
            LastColumn = tableColumns
            If copyColumns > LastColumn Then LastColumn = copyColumns
            If LastColumn < 2 Then Exit Function
            ReDim ComparedList(2 To LastColumn)
            For ColumnNumber = 2 To LastColumn
                ComparedList(ColumnNumber) = ColumnNumber
            Next ColumnNumber
        Else
            ComparedList = Split(comparedColumns, ",")
        End If

'-------------------------------------------------------------------------------
' COMPARE COLUMNS
'-------------------------------------------------------------------------------
    'Describe each column whose value differs
        For ListIndex = LBound(ComparedList) To UBound(ComparedList)
            ColumnNumber = CLng(ComparedList(ListIndex))
            TableValue = CellOf(tableRows, tableRow, ColumnNumber, tableColumns)
            CopyValue = CellOf(copyRows, copyRow, ColumnNumber, copyColumns)
            If Not SameParameterValue(CopyValue, TableValue) Then
                ColumnName = ColumnCaption(captions, ColumnNumber)
                If firstField = vbNullString Then firstField = ColumnName
                If comparedColumns = "*" Then ColumnName = "column " & ColumnName
                If RowDifferences <> vbNullString Then RowDifferences = RowDifferences & "; "
                RowDifferences = RowDifferences & ColumnName & " is " & ValueShown(TableValue) & _
                    " (delivered " & ValueShown(CopyValue) & ")"
            End If
        Next ListIndex

End Function

Private Function ColumnCaption(ByRef captions As Variant, ByVal columnNumber As Long) As String

'
'-------------------------------------------------------------------------------
'                           NAME A COLUMN OF A TABLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the caption of a column of the delivered header, or its number when the
'   header has no such column.
'
' DEPENDENCIES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Take the caption, else the number
        ColumnCaption = CStr(columnNumber)
        If IsArray(captions) Then
            If columnNumber >= LBound(captions) And columnNumber <= UBound(captions) Then
                ColumnCaption = CStr(captions(columnNumber))
            End If
        End If

End Function

Private Function CellOf( _
    ByRef tableData As Variant, _
    ByVal rowIndex As Long, _
    ByVal columnNumber As Long, _
    ByVal columnCount As Long) As Variant
'
'-------------------------------------------------------------------------------
'                           TAKE ONE CELL OF A TABLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the value of a cell of a table, or Empty for a column the table does not have.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return Empty beyond the last column
        If columnNumber <= columnCount And IsArray(tableData) Then
            CellOf = tableData(rowIndex, columnNumber)
        Else
            CellOf = Empty
        End If

End Function

Private Function SameParameterValue(ByVal deliveredValue As Variant, ByVal currentValue As Variant) As Boolean

'
'-------------------------------------------------------------------------------
'                   TELL WHETHER A VALUE IS THE DELIVERED ONE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when a value means what the delivered value means, as the run reads it.
'
' WHY THIS EXISTS
'   A value written in another form that the run reads in the same way, such as YES for
'   TRUE, is not a change of the parameters.
'
' INPUTS
'   deliveredValue
'     Value of the delivered copy
'
'   currentValue
'     Value of the table
'
' RETURNS
'   True when both are blank; when the delivered value is a flag and the value reads
'   as the same flag (TRUE, YES, Y, 1 or -1; FALSE, NO, N or 0); when the delivered
'   value is a number and the value is the same number within a relative 1E-12; else
'   when both have the same text in upper case without the spaces around it.
'
' BEHAVIOR
'   Compares blanks first, then flags, numbers and texts, as RETURNS lists them.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   IsBlank, IsNumber, ToDouble, ToText (CORE_Util)
'
' NOTES
'   A text that is neither flag leaves the flag empty, so it differs from a delivered flag.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Params.SameParameterValue"

    Dim Flag                    As String   'Value read as a flag: TRUE, FALSE or empty
    Dim DeliveredNumber         As Double   'Delivered number
    Dim CurrentNumber           As Double   'Number of the table
    Dim Magnitude               As Double   'Magnitude for the tolerance

'-------------------------------------------------------------------------------
' COMPARE
'-------------------------------------------------------------------------------
    'Compare blanks, then flags, numbers and texts
        If IsError(deliveredValue) Or IsError(currentValue) Then
            SameParameterValue = False
        ElseIf IsBlank(deliveredValue) Or IsBlank(currentValue) Then
            SameParameterValue = (IsBlank(deliveredValue) And IsBlank(currentValue))
        ElseIf VarType(deliveredValue) = vbBoolean Then
            If VarType(currentValue) = vbBoolean Then
                Flag = IIf(CBool(currentValue), "TRUE", "FALSE")
            Else
                Select Case ToText(currentValue)
                    Case "TRUE", "YES", "Y", "1", "-1"
                        Flag = "TRUE"
                    Case "FALSE", "NO", "N", "0"
                        Flag = "FALSE"
                    Case Else
                        'Any other text is neither flag: Flag stays empty and the values differ
                End Select
            End If
            SameParameterValue = (Flag = IIf(CBool(deliveredValue), "TRUE", "FALSE"))
        ElseIf IsNumber(deliveredValue) And IsNumber(currentValue) And VarType(currentValue) <> vbBoolean Then
            DeliveredNumber = ToDouble(deliveredValue, 0#)
            CurrentNumber = ToDouble(currentValue, 0#)
            Magnitude = Abs(DeliveredNumber)
            If Abs(CurrentNumber) > Magnitude Then Magnitude = Abs(CurrentNumber)
            If Magnitude < 1# Then Magnitude = 1#
            SameParameterValue = (Abs(CurrentNumber - DeliveredNumber) <= 0.000000000001 * Magnitude)
        Else
            SameParameterValue = (ToText(deliveredValue) = ToText(currentValue))
        End If

End Function

Private Function ValueKey(ByVal v As Variant) As String

'
'-------------------------------------------------------------------------------
'                        WRITE A VALUE AS PART OF A KEY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the text that matches a key value: a number by its value, a flag as TRUE or
'   FALSE, any other value in upper case without the spaces around it.
'
' DEPENDENCIES
'   IsNumber, ToDouble, ToText (CORE_Util)
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Write the value
        If IsError(v) Then
            ValueKey = "#ERROR"
        ElseIf VarType(v) = vbBoolean Then
            ValueKey = IIf(CBool(v), "TRUE", "FALSE")
        ElseIf IsNumber(v) Then
            ValueKey = CStr(ToDouble(v, 0#))
        Else
            ValueKey = ToText(v)
        End If

End Function

Private Function ValueShown(ByVal v As Variant) As String

'
'-------------------------------------------------------------------------------
'                           WRITE A VALUE FOR THE LOG
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns a value as a warning shows it: (blank), TRUE or FALSE, a number as text, or
'   the text without the spaces around it.
'
' BEHAVIOR
'   A number keeps up to 15 significant digits and a dot as decimal mark, whatever the
'   regional settings, so that the Log reads the same on every computer.
'
' DEPENDENCIES
'   IsBlank (CORE_Util)
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Write the value
        If IsError(v) Then
            ValueShown = "(error)"
        ElseIf IsBlank(v) Then
            ValueShown = "(blank)"
        ElseIf VarType(v) = vbBoolean Then
            ValueShown = IIf(CBool(v), "TRUE", "FALSE")
        ElseIf VarType(v) <> vbString And VarType(v) <> vbDate And IsNumeric(v) Then
            ValueShown = Replace(CStr(CDbl(v)), Mid$(CStr(1.5), 2, 1), ".")
        Else
            ValueShown = Trim$(CStr(v))
        End If

End Function

Private Sub RequireCurrency( _
    ByVal ccy As String, _
    ByVal source As String, _
    ByVal tableName As String, _
    ByVal sheetName As String, _
    ByVal rowIndex As Long)
'
'-------------------------------------------------------------------------------
'                   REQUIRE A CURRENCY OF THE CURRENCY TABLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Stops the run when a currency that a parameter table names is not in CURRENCIES.
'
' WHY THIS EXISTS
'   A GIRR or FX row whose bucket is not in CURRENCIES is skipped, so a parameter that
'   names such a currency would never apply; a mistyped code stops the run instead (#532).
'
' INPUTS
'   ccy
'     Currency to test, upper case
'
'   source
'     Source of the error, the loader that reads the table
'
'   tableName, sheetName
'     Tag and sheet of the table that names the currency
'
'   rowIndex
'     Data row of the table, 0 for a key of a Code | Value table
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP when the currency is not in CURRENCIES.
'
' DEPENDENCIES
'   KeyExists (CORE_Util); SH_P_GENERAL (CORE_Config); ERR_APP (CORE_Util).
'
' NOTES
'   LoadGeneral reads CURRENCIES before the loaders that call this procedure.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Params.RequireCurrency"

    Dim Place                   As String   'Table, row and sheet that name the currency

'-------------------------------------------------------------------------------
' TEST THE CURRENCY
'-------------------------------------------------------------------------------
    'Stop the run when the table of currencies does not list the currency
        If Not KeyExists(mCurrencies, ccy) Then
            If rowIndex > 0 Then
                Place = "[" & tableName & "] data row " & rowIndex & " (" & sheetName & ")"
            Else
                Place = "[" & tableName & "] (" & sheetName & ")"
            End If
            Err.Raise vbObjectError + ERR_APP, source, _
                Place & ": the currency " & ccy & " is not in CURRENCIES (" & SH_P_GENERAL & ")" 'style-ignore: RaiseSource
        End If

End Sub

Private Sub LoadSettings(ByRef tables As Variant)

'
'-------------------------------------------------------------------------------
'                             LOAD THE RUN SETTINGS
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the run settings of the Control sheet: the reporting currency, the discretion
'   switches, the multiplier of the total requirement and the two switches of treatment
'   (#669).
'
' WHY THIS EXISTS
'   The reporting currency and the switches decide how the specified-currency and
'   specified-pair weights and the FX curvature divisor are applied; the multiplier scales
'   the total that M_Main writes.
'
' INPUTS
'   tables
'     Parameter tables that the input layer read (CORE_Input.ReadParameterTables)
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads the SETTINGS table of Control as key and value pairs, then stores:
'     - REPORTING_CCY in upper case, EUR when the key is absent
'     - GIRR_SPECIFIED_CCY_DISCRETION, FX_SPECIFIED_PAIR_DISCRETION, FX_CURVATURE_DIVISOR
'       and FX_CURVATURE_DIVISOR_ALL, each False when the key is absent or its value is
'       blank
'     - MARKET_RISK_MULTIPLIER, a required number greater than zero
'     - COM_SPOT_TENOR in upper case, CRR when the key is absent or its value is blank
'     - OFFSHORE_CCY_MAP, True when the key is absent or its value is blank
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP when REPORTING_CCY has a row and a blank value,
'   MARKET_RISK_MULTIPLIER is zero or negative, or COM_SPOT_TENOR is neither CRR nor MAR.
'   ParameterKeyValues raises when the SETTINGS table is missing, KVBool when a switch is
'   neither blank nor a flag, and KVNumber when MARKET_RISK_MULTIPLIER is missing, blank or
'   not a number.
'
' DEPENDENCIES
'   ParameterKeyValues, KVText, KVBool, KVNumber (CORE_Util); SH_CONTROL, ERR_APP,
'   COM_SPOT_CRR, COM_SPOT_MAR (CORE_Config).
'
' NOTES
'   A workbook built before #669 has neither switch: the run reads their defaults, which
'   keep the treatment of the earlier releases. MARKET_RISK_MULTIPLIER is 1 unless the
'   institution applies the multiplier of Article 495v of Delegated Regulation (EU)
'   2026/1221, which it calibrates outside the workbook.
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
    Const PROC_NAME             As String = "CORE_Params.LoadSettings"

    Dim KeyValues               As Collection   'Key and value pairs of the SETTINGS table

'-------------------------------------------------------------------------------
' READ SETTINGS
'-------------------------------------------------------------------------------
    'Read the SETTINGS table of the Control sheet
        Set KeyValues = ParameterKeyValues(tables, SH_CONTROL, "SETTINGS")
    'Store the reporting currency in upper case and reject a blank one
        mReportingCcy = UCase$(KVText(KeyValues, "REPORTING_CCY", "EUR"))
        If mReportingCcy = vbNullString Then
            Err.Raise vbObjectError + ERR_APP, "LoadSettings", _
                "[SETTINGS] (" & SH_CONTROL & "): REPORTING_CCY is blank"
        End If
    'Store the discretion and divisor switches
        mGirrSpecifiedOn = KVBool(KeyValues, "GIRR_SPECIFIED_CCY_DISCRETION", False, SH_CONTROL)
        mFxSpecifiedOn = KVBool(KeyValues, "FX_SPECIFIED_PAIR_DISCRETION", False, SH_CONTROL)
        mFxCurvDivisorOn = KVBool(KeyValues, "FX_CURVATURE_DIVISOR", False, SH_CONTROL)
        mFxCurvDivisorAllOn = KVBool(KeyValues, "FX_CURVATURE_DIVISOR_ALL", False, SH_CONTROL)
    'Store the multiplier of the total requirement and reject zero or a negative number
        mMarketRiskMult = KVNumber(KeyValues, "MARKET_RISK_MULTIPLIER", SH_CONTROL)
        If mMarketRiskMult <= 0# Then
            Err.Raise vbObjectError + ERR_APP, "LoadSettings", _
                "[SETTINGS] (" & SH_CONTROL & "): MARKET_RISK_MULTIPLIER must be greater than zero"
        End If
    'Store the treatment of a commodity tenor of 0 and reject any other value (#669)
        mComSpotTenor = UCase$(KVText(KeyValues, "COM_SPOT_TENOR", COM_SPOT_CRR))
        If mComSpotTenor = vbNullString Then mComSpotTenor = COM_SPOT_CRR
        If mComSpotTenor <> COM_SPOT_CRR And mComSpotTenor <> COM_SPOT_MAR Then
            Err.Raise vbObjectError + ERR_APP, "LoadSettings", _
                "[SETTINGS] (" & SH_CONTROL & "): COM_SPOT_TENOR must be CRR or MAR"
        End If
    'Store whether an offshore code is read as its currency (#669)
        mOffshoreCcyMapOn = KVBool(KeyValues, "OFFSHORE_CCY_MAP", True, SH_CONTROL)
    'Release the object reference
        Set KeyValues = Nothing

End Sub

Private Sub LoadGeneral(ByRef tables As Variant)

'
'-------------------------------------------------------------------------------
'                          LOAD THE GENERAL PARAMETERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the general parameters of P_General: the correlation scenario multipliers, the
'   vega parameters, the vega risk weights, the vertex lists, the multiplier of the
'   sensitivities-based method and the currencies a run accepts.
'
' WHY THIS EXISTS
'   ScenarioCorrelation, VegaRiskWeight, SbmMultiplier, the vertex checks
'   (IsValidGirrTenor, IsValidCsrTenor, IsValidComTenor, IsValidVegaMaturity) and the
'   GIRR and FX bucket check (IsValidBucket) answer from these values.
'
' INPUTS
'   tables
'     Parameter tables that the input layer read (CORE_Input.ReadParameterTables)
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - reads HIGH_MULTIPLIER and LOW_MULTIPLIER from CORR_SCENARIOS
'     - reads ALPHA from VEGA
'     - reads the VEGA_RW table into one array per column: risk class, bucket label and
'       risk weight
'     - reads the GIRR, CSR and commodity tenor lists and the vega maturity list from
'       VERTICES
'     - reads SBM_MULTIPLIER from AGGREGATION
'     - rebuilds the currencies from CURRENCIES, adding each code once, and checks that
'       the reporting currency is one of them
'
' ERROR POLICY
'   Raises (CORE_Util) when a table or a required key is missing, a value is blank or not
'   a number, or a vertex list is empty or has a blank or non-numeric entry. Raises
'   vbObjectError + ERR_APP when a risk class and bucket are on two rows of VEGA_RW,
'   SBM_MULTIPLIER is zero or negative, a code of CURRENCIES is not three letters, or
'   REPORTING_CCY is not in CURRENCIES.
'
' DEPENDENCIES
'   ParameterKeyValues, ParameterTable, KVNumber, KVText, TableNumber, ToText, BucketLabel,
'   KeyExists, AddKey, ParseNumberList (CORE_Util); RequireCurrency; SH_P_GENERAL,
'   SH_CONTROL, ERR_APP (CORE_Config).
'
' NOTES
'   LoadSettings runs first: the reporting currency is the one it read.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Params.LoadGeneral"

    Dim KeyValues               As Collection   'Key and value pairs of the table being read
    Dim TableData               As Variant      'Rows of the VEGA_RW table
    Dim RowCount                As Long         'Rows of the table
    Dim ColumnCount             As Long         'Columns of the table
    Dim RowIndex                As Long         'Row being read
    Dim SeenRows                As Collection   'Row of each risk class and bucket read so far
    Dim RowKey                  As String       'Risk class and bucket of the row
    Dim Ccy                     As String       'Currency code of a row of CURRENCIES
    Dim CharIndex               As Long         'Character of the code being tested

'-------------------------------------------------------------------------------
' READ CORRELATION SCENARIOS
'-------------------------------------------------------------------------------
    'Read the multipliers of the high and low correlation scenarios
        Set KeyValues = ParameterKeyValues(tables, SH_P_GENERAL, "CORR_SCENARIOS")
        mHighMult = KVNumber(KeyValues, "HIGH_MULTIPLIER", SH_P_GENERAL)
        mLowMult = KVNumber(KeyValues, "LOW_MULTIPLIER", SH_P_GENERAL)

'-------------------------------------------------------------------------------
' READ VEGA PARAMETERS
'-------------------------------------------------------------------------------
    'Read the vega alpha
        Set KeyValues = ParameterKeyValues(tables, SH_P_GENERAL, "VEGA")
        mVegaAlpha = KVNumber(KeyValues, "ALPHA", SH_P_GENERAL)

'-------------------------------------------------------------------------------
' READ VEGA RISK WEIGHTS
'-------------------------------------------------------------------------------
    'Read the vega risk weight table and size one array per column
        TableData = ParameterTable(tables, SH_P_GENERAL, "VEGA_RW", RowCount, ColumnCount)
        mVegaRWCount = RowCount
        If RowCount > 0 Then
            ReDim mVegaRWClass(1 To RowCount)
            ReDim mVegaRWBucket(1 To RowCount)
            ReDim mVegaRWValue(1 To RowCount)
        End If
    'Store the risk class, bucket label and risk weight of each row and reject a risk class and bucket on two rows
        Set SeenRows = New Collection
        For RowIndex = 1 To RowCount
            mVegaRWClass(RowIndex) = ToText(TableData(RowIndex, 1))
            mVegaRWBucket(RowIndex) = BucketLabel(TableData(RowIndex, 2))
            RowKey = mVegaRWClass(RowIndex) & "|" & mVegaRWBucket(RowIndex)
            If KeyExists(SeenRows, RowKey) Then
                Err.Raise vbObjectError + ERR_APP, "LoadGeneral", _
                    "[VEGA_RW] data row " & RowIndex & " (" & SH_P_GENERAL & "): the risk class " & _
                    mVegaRWClass(RowIndex) & " and bucket " & mVegaRWBucket(RowIndex) & " repeat"
            End If
            AddKey SeenRows, RowKey, RowIndex
            mVegaRWValue(RowIndex) = TableNumber(TableData, RowIndex, 3, SH_P_GENERAL, "VEGA_RW")
        Next RowIndex

'-------------------------------------------------------------------------------
' READ VERTEX LISTS
'-------------------------------------------------------------------------------
    'Read the tenor lists of the GIRR, CSR and commodity risk classes and the vega maturities
        Set KeyValues = ParameterKeyValues(tables, SH_P_GENERAL, "VERTICES")
        mGirrTenorN = ParseNumberList(KVText(KeyValues, "GIRR_TENORS", vbNullString), mGirrTenors, _
            "GIRR_TENORS (" & SH_P_GENERAL & ")")
        mCsrTenorN = ParseNumberList(KVText(KeyValues, "CSR_TENORS", vbNullString), mCsrTenors, _
            "CSR_TENORS (" & SH_P_GENERAL & ")")
        mComTenorN = ParseNumberList(KVText(KeyValues, "COM_TENORS", vbNullString), mComTenors, _
            "COM_TENORS (" & SH_P_GENERAL & ")")
        mVegaMatN = ParseNumberList(KVText(KeyValues, "VEGA_MATURITIES", vbNullString), mVegaMats, _
            "VEGA_MATURITIES (" & SH_P_GENERAL & ")")

'-------------------------------------------------------------------------------
' READ AGGREGATION
'-------------------------------------------------------------------------------
    'Read the multiplier of the sensitivities-based method and reject zero or a negative number
        Set KeyValues = ParameterKeyValues(tables, SH_P_GENERAL, "AGGREGATION")
        mSbmMult = KVNumber(KeyValues, "SBM_MULTIPLIER", SH_P_GENERAL)
        If mSbmMult <= 0# Then
            Err.Raise vbObjectError + ERR_APP, "LoadGeneral", _
                "[AGGREGATION] (" & SH_P_GENERAL & "): SBM_MULTIPLIER must be greater than zero"
        End If

'-------------------------------------------------------------------------------
' READ CURRENCIES
'-------------------------------------------------------------------------------
    'Rebuild the currencies, keeping each code once and rejecting a code that is not three letters
        Set mCurrencies = New Collection
        TableData = ParameterTable(tables, SH_P_GENERAL, "CURRENCIES", RowCount, ColumnCount)
        For RowIndex = 1 To RowCount
            Ccy = ToText(TableData(RowIndex, 1))
            For CharIndex = 1 To Len(Ccy)
                If Mid$(Ccy, CharIndex, 1) < "A" Or Mid$(Ccy, CharIndex, 1) > "Z" Then Exit For
            Next CharIndex
            If Len(Ccy) <> 3 Or CharIndex <= Len(Ccy) Then
                Err.Raise vbObjectError + ERR_APP, "LoadGeneral", _
                    "[CURRENCIES] data row " & RowIndex & " (" & SH_P_GENERAL & "): the code '" & Ccy & _
                    "' is not three letters"
            End If
            If Not KeyExists(mCurrencies, Ccy) Then AddKey mCurrencies, Ccy, True
        Next RowIndex
    'Stop the run when the reporting currency is not one of them
        RequireCurrency mReportingCcy, "LoadGeneral", "SETTINGS", SH_CONTROL, 0
    'Release the object references
        Set KeyValues = Nothing
        Set SeenRows = Nothing

End Sub

Private Sub LoadGirr(ByRef tables As Variant)

'
'-------------------------------------------------------------------------------
'                           LOAD THE GIRR PARAMETERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the GIRR parameters of P_GIRR: the risk weights by tenor, the correlation and
'   weight parameters, the specified currencies, the admitted cross-currency bases and the
'   currency pairs with a gamma of their own.
'
' WHY THIS EXISTS
'   GirrRiskWeight, GirrTenorCorrelation, BucketGamma, the GIRR correlation accessors and
'   the inflation and cross-currency basis accessors answer from these values.
'
' INPUTS
'   tables
'     Parameter tables that the input layer read (CORE_Input.ReadParameterTables)
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - reads the GIRR_RW table into a tenor array and a risk weight array, and checks
'       that every vertex of GIRR_TENORS has a row
'     - reads THETA, RHO_FLOOR, RHO_DIFF_CURVE, RHO_INFLATION, RHO_XCCY, RW_INFLATION,
'       RW_XCCY, GAMMA and SPECIFIED_DIVISOR from GIRR_PARAMS
'     - reads INFLATION_RISK_FACTOR from GIRR_PARAMS: CURRENCY for one inflation risk
'       factor per currency, CURVE for one per inflation curve
'     - rebuilds the specified currencies from GIRR_SPECIFIED_CCY, adding each currency
'       once
'     - rebuilds the admitted cross-currency bases from GIRR_XCCY_BASES, adding each
'       currency once; a table without rows admits every basis
'     - rebuilds the currency pairs of GIRR_GAMMA_PAIRS, each with the gamma that replaces
'       GAMMA between its two currencies
'     - checks that each currency of the three tables is in CURRENCIES
'
' ERROR POLICY
'   Raises (CORE_Util) when a table or a required key is missing or a value is blank or
'   not a number. Raises vbObjectError + ERR_APP, with the source "LoadGirr", when
'   GIRR_RW has no rows, a negative risk weight or a tenor on two rows, or leaves a
'   vertex of GIRR_TENORS without a row; when INFLATION_RISK_FACTOR is neither CURRENCY
'   nor CURVE; or when a row of GIRR_GAMMA_PAIRS does not name two different currencies
'   or repeats a pair. RequireCurrency raises when a currency of GIRR_SPECIFIED_CCY,
'   GIRR_XCCY_BASES or GIRR_GAMMA_PAIRS is not in CURRENCIES.
'
' DEPENDENCIES
'   ParameterKeyValues, ParameterTable, KVNumber, KVText, TableNumber, ToText, KeyExists, AddKey,
'   InNumberList (CORE_Util); RequireCurrency; SH_P_GIRR (CORE_Config); ERR_APP (CORE_Util).
'
' NOTES
'   The tables carry the CRR values as parameters: Article 325l(5) and (6) for the
'   inflation and cross-currency basis risk factors, Article 325ag(2) for the pair gamma.
'
'   LoadGeneral runs first: the vertices of GIRR_TENORS are those it read. Two tenors
'   are the same when they differ by less than 0.000001, as in GirrRiskWeight.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Params.LoadGirr"

    Dim KeyValues               As Collection   'Key and value pairs of the GIRR_PARAMS table
    Dim TableData               As Variant      'Rows of the table being read
    Dim RowCount                As Long         'Rows of the table
    Dim ColumnCount             As Long         'Columns of the table
    Dim RowIndex                As Long         'Row being read
    Dim OtherIndex              As Long         'Earlier risk weight row, or vertex, being compared
    Dim CcyA                    As String       'First currency of a pair
    Dim CcyB                    As String       'Second currency of a pair

'-------------------------------------------------------------------------------
' READ RISK WEIGHTS
'-------------------------------------------------------------------------------
    'Read the risk weight table and reject one without rows
        TableData = ParameterTable(tables, SH_P_GIRR, "GIRR_RW", RowCount, ColumnCount)
        If RowCount = 0 Then
            Err.Raise vbObjectError + ERR_APP, "LoadGirr", "[GIRR_RW] (" & SH_P_GIRR & "): the table has no rows"
        End If
    'Size the tenor and weight arrays
        mGirrRWCount = RowCount
        ReDim mGirrRWTenor(1 To RowCount)
        ReDim mGirrRWValue(1 To RowCount)
    'Store the tenor and the risk weight of each row; reject a negative risk weight and a tenor on two rows
        For RowIndex = 1 To RowCount
            mGirrRWTenor(RowIndex) = TableNumber(TableData, RowIndex, 1, SH_P_GIRR, "GIRR_RW")
            mGirrRWValue(RowIndex) = TableNumber(TableData, RowIndex, 2, SH_P_GIRR, "GIRR_RW")
            If mGirrRWValue(RowIndex) < 0# Then
                Err.Raise vbObjectError + ERR_APP, "LoadGirr", _
                    "[GIRR_RW] data row " & RowIndex & " (" & SH_P_GIRR & "): the risk weight is negative"
            End If
            For OtherIndex = 1 To RowIndex - 1
                If Abs(mGirrRWTenor(OtherIndex) - mGirrRWTenor(RowIndex)) < 0.000001 Then
                    Err.Raise vbObjectError + ERR_APP, "LoadGirr", _
                        "[GIRR_RW] data row " & RowIndex & " (" & SH_P_GIRR & "): the tenor " & _
                        mGirrRWTenor(RowIndex) & " repeats"
                End If
            Next OtherIndex
        Next RowIndex
    'Reject a vertex of GIRR_TENORS without a risk weight row
        For OtherIndex = 1 To mGirrTenorN
            If Not InNumberList(mGirrTenors(OtherIndex), mGirrRWTenor, mGirrRWCount) Then
                Err.Raise vbObjectError + ERR_APP, "LoadGirr", _
                    "[GIRR_RW] (" & SH_P_GIRR & "): the vertex " & mGirrTenors(OtherIndex) & _
                    " of GIRR_TENORS has no row"
            End If
        Next OtherIndex

'-------------------------------------------------------------------------------
' READ PARAMETERS
'-------------------------------------------------------------------------------
    'Read the correlation, weight, gamma and divisor parameters
        Set KeyValues = ParameterKeyValues(tables, SH_P_GIRR, "GIRR_PARAMS")
        mGirrTheta = KVNumber(KeyValues, "THETA", SH_P_GIRR)
        mGirrRhoFloor = KVNumber(KeyValues, "RHO_FLOOR", SH_P_GIRR)
        mGirrRhoDiffCurve = KVNumber(KeyValues, "RHO_DIFF_CURVE", SH_P_GIRR)
        mGirrRhoInflation = KVNumber(KeyValues, "RHO_INFLATION", SH_P_GIRR)
        mGirrRhoXccy = KVNumber(KeyValues, "RHO_XCCY", SH_P_GIRR)
        mGirrRWInflation = KVNumber(KeyValues, "RW_INFLATION", SH_P_GIRR)
        mGirrRWXccy = KVNumber(KeyValues, "RW_XCCY", SH_P_GIRR)
        mGirrGamma = KVNumber(KeyValues, "GAMMA", SH_P_GIRR)
        mGirrSpecDivisor = KVNumber(KeyValues, "SPECIFIED_DIVISOR", SH_P_GIRR)
    'Read the granularity of the inflation risk factor
        Select Case UCase$(KVText(KeyValues, "INFLATION_RISK_FACTOR", vbNullString))
            Case "CURRENCY"
                mGirrInflPerCcy = True
            Case "CURVE"
                mGirrInflPerCcy = False
            Case Else
                Err.Raise vbObjectError + ERR_APP, "LoadGirr", _
                    "[GIRR_PARAMS] (" & SH_P_GIRR & "): INFLATION_RISK_FACTOR must be CURRENCY or CURVE"
        End Select

'-------------------------------------------------------------------------------
' READ SPECIFIED CURRENCIES
'-------------------------------------------------------------------------------
    'Rebuild the specified currencies, keeping each currency once
        Set mGirrSpecCcy = New Collection
        TableData = ParameterTable(tables, SH_P_GIRR, "GIRR_SPECIFIED_CCY", RowCount, ColumnCount)
        For RowIndex = 1 To RowCount
            RequireCurrency ToText(TableData(RowIndex, 1)), "LoadGirr", "GIRR_SPECIFIED_CCY", SH_P_GIRR, RowIndex
            If Not KeyExists(mGirrSpecCcy, ToText(TableData(RowIndex, 1))) Then
                AddKey mGirrSpecCcy, ToText(TableData(RowIndex, 1)), True
            End If
        Next RowIndex

'-------------------------------------------------------------------------------
' READ CROSS-CURRENCY BASES
'-------------------------------------------------------------------------------
    'Rebuild the admitted bases, keeping each currency once; a table without rows admits every basis
        Set mGirrXccyBases = New Collection
        mGirrXccyBaseList = vbNullString
        TableData = ParameterTable(tables, SH_P_GIRR, "GIRR_XCCY_BASES", RowCount, ColumnCount)
        For RowIndex = 1 To RowCount
            CcyA = ToText(TableData(RowIndex, 1))
            RequireCurrency CcyA, "LoadGirr", "GIRR_XCCY_BASES", SH_P_GIRR, RowIndex
            If Not KeyExists(mGirrXccyBases, CcyA) Then
                AddKey mGirrXccyBases, CcyA, True
                If mGirrXccyBaseList <> vbNullString Then mGirrXccyBaseList = mGirrXccyBaseList & ", "
                mGirrXccyBaseList = mGirrXccyBaseList & CcyA
            End If
        Next RowIndex

'-------------------------------------------------------------------------------
' READ PAIR GAMMAS
'-------------------------------------------------------------------------------
    'Rebuild the currency pairs with a gamma of their own, keyed in both orders
        Set mGirrGammaPairIdx = New Collection
        TableData = ParameterTable(tables, SH_P_GIRR, "GIRR_GAMMA_PAIRS", RowCount, ColumnCount)
        mGirrGammaPairN = RowCount
        If RowCount > 0 Then ReDim mGirrGammaPair(1 To RowCount)
        For RowIndex = 1 To RowCount
            CcyA = ToText(TableData(RowIndex, 1))
            CcyB = ToText(TableData(RowIndex, 2))
            If CcyB = vbNullString Or CcyA = CcyB Then
                Err.Raise vbObjectError + ERR_APP, "LoadGirr", _
                    "[GIRR_GAMMA_PAIRS] data row " & RowIndex & " (" & SH_P_GIRR & "): a row names two different currencies"
            End If
            RequireCurrency CcyA, "LoadGirr", "GIRR_GAMMA_PAIRS", SH_P_GIRR, RowIndex
            RequireCurrency CcyB, "LoadGirr", "GIRR_GAMMA_PAIRS", SH_P_GIRR, RowIndex
            If KeyExists(mGirrGammaPairIdx, CcyA & "|" & CcyB) Then
                Err.Raise vbObjectError + ERR_APP, "LoadGirr", _
                    "[GIRR_GAMMA_PAIRS] data row " & RowIndex & " (" & SH_P_GIRR & "): the pair " & CcyA & _
                    " and " & CcyB & " repeats"
            End If
            mGirrGammaPair(RowIndex) = TableNumber(TableData, RowIndex, 3, SH_P_GIRR, "GIRR_GAMMA_PAIRS")
            AddKey mGirrGammaPairIdx, CcyA & "|" & CcyB, RowIndex
            AddKey mGirrGammaPairIdx, CcyB & "|" & CcyA, RowIndex
        Next RowIndex
    'Release the object reference
        Set KeyValues = Nothing

End Sub

Private Sub LoadCsr(ByRef tables As Variant)

'
'-------------------------------------------------------------------------------
'                            LOAD THE CSR PARAMETERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the CSR non-securitization parameters of P_CSR: the bucket table, the
'   correlation parameters and the sector matrix.
'
' WHY THIS EXISTS
'   CsrRiskWeight, CsrNameCorrelation, BucketGamma, IsValidBucket and IsOtherBucket answer
'   from these values.
'
' INPUTS
'   tables
'     Parameter tables that the input layer read (CORE_Input.ReadParameterTables)
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - reads CSR_BUCKETS: the label of a row is a bucket number, or a sub-bucket (the
'       bucket number followed by letters, such as 10A) when the bucket has one risk weight
'       per credit quality step (CRR Article 325ah, Table 4, bucket 10); the highest bucket
'       number sets the array size
'     - stores the rating group, sector group and type by bucket number, the risk weight
'       by label, and the sub-bucket labels of each bucket
'     - reads RHO_NAME, RHO_NAME_INDEX, RHO_TENOR and RHO_BASIS from CSR_PARAMS
'     - reads the CSR_GAMMA_SECTOR and CSR_GAMMA_RATING matrices: the first column is the
'       group of each row, and the groups are indexed by row
'     - checks that the sector group and the rating group of every bucket have a row in
'       their matrix
'
' ERROR POLICY
'   Raises (CORE_Util) when a table or a required key is missing or a value is blank or
'   not a number. Raises vbObjectError + ERR_APP, with the source "LoadCsr", when
'   CSR_BUCKETS has no rows, when a bucket label is neither a number nor a number followed
'   by letters, when a label repeats, when a bucket has both a plain row and sub-bucket
'   rows, when the sub-bucket rows of a bucket differ in rating group, sector group or
'   type, when a matrix has no rows, fewer columns than its rows need or a group on two
'   rows, or when a bucket's sector group or rating group has no row in its matrix.
'
' DEPENDENCIES
'   ParameterKeyValues, ParameterTable, KVNumber, TableNumber, ToText, BucketLabel, AddKey, KeyIndex,
'   ERR_APP (CORE_Util); CsrBucketNumber; SH_P_CSR (CORE_Config).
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
    Const PROC_NAME             As String = "CORE_Params.LoadCsr"

    Dim KeyValues               As Collection   'Key and value pairs of the CSR_PARAMS table
    Dim TableData               As Variant      'Rows of the table being read
    Dim RowCount                As Long         'Rows of the table
    Dim ColumnCount             As Long         'Columns of the table
    Dim RowIndex                As Long         'Row being read
    Dim ColumnIndex             As Long         'Column of the sector matrix being read
    Dim BucketNumber            As Long         'Bucket number of the row
    Dim Label                   As String       'Bucket or sub-bucket label of the row, or group of a matrix row
    Dim IsSubBucket             As Boolean      'True when the label is a sub-bucket
    Dim HasPlainRow()           As Boolean      'True when a bucket has a row labeled by its number

'-------------------------------------------------------------------------------
' READ BUCKETS
'-------------------------------------------------------------------------------
    'Read the bucket table and reject one without rows
        TableData = ParameterTable(tables, SH_P_CSR, "CSR_BUCKETS", RowCount, ColumnCount)
        If RowCount = 0 Then
            Err.Raise vbObjectError + ERR_APP, "LoadCsr", "[CSR_BUCKETS] (" & SH_P_CSR & "): the table has no rows"
        End If
    'Check every label and find the highest bucket number
        mCsrN = 0
        For RowIndex = 1 To RowCount
            Label = BucketLabel(TableData(RowIndex, 1))
            BucketNumber = CsrBucketNumber(Label)
            If BucketNumber < 1 Then
                Err.Raise vbObjectError + ERR_APP, "LoadCsr", _
                    "[CSR_BUCKETS] data row " & RowIndex & " (" & SH_P_CSR & "): bucket '" & Label & _
                    "' is neither a bucket number nor a bucket number followed by letters"
            End If
            If BucketNumber > mCsrN Then mCsrN = BucketNumber
        Next RowIndex
    'Size the bucket arrays
        ReDim mCsrRating(1 To mCsrN)
        ReDim mCsrGroup(1 To mCsrN)
        ReDim mCsrType(1 To mCsrN)
        ReDim mCsrSubLabels(1 To mCsrN)
        ReDim HasPlainRow(1 To mCsrN)
        ReDim mCsrRowRW(1 To RowCount)
        Set mCsrRWIdx = New Collection
    'Store the rating group, sector group and type by bucket number and the risk weight by label
        For RowIndex = 1 To RowCount
            Label = BucketLabel(TableData(RowIndex, 1))
            BucketNumber = CsrBucketNumber(Label)
            IsSubBucket = (Label <> CStr(BucketNumber))
            If KeyIndex(mCsrRWIdx, Label) > 0 Then
                Err.Raise vbObjectError + ERR_APP, "LoadCsr", _
                    "[CSR_BUCKETS] data row " & RowIndex & " (" & SH_P_CSR & "): bucket '" & Label & "' repeats"
            End If
            If (IsSubBucket And HasPlainRow(BucketNumber)) Or _
                (Not IsSubBucket And mCsrSubLabels(BucketNumber) <> vbNullString) Then
                Err.Raise vbObjectError + ERR_APP, "LoadCsr", _
                    "[CSR_BUCKETS] data row " & RowIndex & " (" & SH_P_CSR & "): bucket " & BucketNumber & _
                    " has both a row of its own and sub-bucket rows"
            End If
            If mCsrType(BucketNumber) <> vbNullString And _
                (mCsrRating(BucketNumber) <> ToText(TableData(RowIndex, 3)) Or _
                mCsrGroup(BucketNumber) <> BucketLabel(TableData(RowIndex, 4)) Or _
                mCsrType(BucketNumber) <> ToText(TableData(RowIndex, 5))) Then
                Err.Raise vbObjectError + ERR_APP, "LoadCsr", _
                    "[CSR_BUCKETS] data row " & RowIndex & " (" & SH_P_CSR & "): the sub-buckets of bucket " & _
                    BucketNumber & " differ in rating group, sector group or type"
            End If
            mCsrRating(BucketNumber) = ToText(TableData(RowIndex, 3))
            mCsrGroup(BucketNumber) = BucketLabel(TableData(RowIndex, 4))
            mCsrType(BucketNumber) = ToText(TableData(RowIndex, 5))
            mCsrRowRW(RowIndex) = TableNumber(TableData, RowIndex, 6, SH_P_CSR, "CSR_BUCKETS")
            AddKey mCsrRWIdx, Label, RowIndex
            If IsSubBucket Then
                If mCsrSubLabels(BucketNumber) <> vbNullString Then
                    mCsrSubLabels(BucketNumber) = mCsrSubLabels(BucketNumber) & ", "
                End If
                mCsrSubLabels(BucketNumber) = mCsrSubLabels(BucketNumber) & Label
            Else
                HasPlainRow(BucketNumber) = True
            End If
        Next RowIndex

'-------------------------------------------------------------------------------
' READ PARAMETERS
'-------------------------------------------------------------------------------
    'Read the correlation parameters
        Set KeyValues = ParameterKeyValues(tables, SH_P_CSR, "CSR_PARAMS")
        mCsrRhoName = KVNumber(KeyValues, "RHO_NAME", SH_P_CSR)
        mCsrRhoNameIndex = KVNumber(KeyValues, "RHO_NAME_INDEX", SH_P_CSR)
        mCsrRhoTenor = KVNumber(KeyValues, "RHO_TENOR", SH_P_CSR)
        mCsrRhoBasis = KVNumber(KeyValues, "RHO_BASIS", SH_P_CSR)

'-------------------------------------------------------------------------------
' READ SECTOR MATRIX
'-------------------------------------------------------------------------------
    'Sector matrix: first column holds the row group, header holds the column groups
        TableData = ParameterTable(tables, SH_P_CSR, "CSR_GAMMA_SECTOR", RowCount, ColumnCount)
    'Reject a matrix without rows, or with fewer columns than its rows need
        If RowCount = 0 Then
            Err.Raise vbObjectError + ERR_APP, "LoadCsr", _
                "[CSR_GAMMA_SECTOR] (" & SH_P_CSR & "): the table has no rows"
        End If
        If ColumnCount < RowCount + 1 Then
            Err.Raise vbObjectError + ERR_APP, "LoadCsr", _
                "[CSR_GAMMA_SECTOR] (" & SH_P_CSR & "): the matrix has " & RowCount & " rows and fewer columns"
        End If
    'Index the sector groups by row and reject a group on two rows
        Set mCsrGroupIdx = New Collection
        For RowIndex = 1 To RowCount
            Label = BucketLabel(TableData(RowIndex, 1))
            If KeyIndex(mCsrGroupIdx, Label) > 0 Then
                Err.Raise vbObjectError + ERR_APP, "LoadCsr", _
                    "[CSR_GAMMA_SECTOR] data row " & RowIndex & " (" & SH_P_CSR & "): the group " & Label & " repeats"
            End If
            AddKey mCsrGroupIdx, Label, RowIndex
        Next RowIndex
    'Store the gamma of each pair of sector groups
        ReDim mCsrSector(1 To RowCount, 1 To RowCount)
        For RowIndex = 1 To RowCount
            For ColumnIndex = 1 To RowCount
                mCsrSector(RowIndex, ColumnIndex) = TableNumber(TableData, RowIndex, ColumnIndex + 1, SH_P_CSR, _
                    "CSR_GAMMA_SECTOR")
            Next ColumnIndex
        Next RowIndex

'-------------------------------------------------------------------------------
' READ RATING MATRIX
'-------------------------------------------------------------------------------
    'Rating matrix: first column holds the row group, header holds the column groups
        TableData = ParameterTable(tables, SH_P_CSR, "CSR_GAMMA_RATING", RowCount, ColumnCount)
    'Reject a matrix without rows, or with fewer columns than its rows need
        If RowCount = 0 Then
            Err.Raise vbObjectError + ERR_APP, "LoadCsr", _
                "[CSR_GAMMA_RATING] (" & SH_P_CSR & "): the table has no rows"
        End If
        If ColumnCount < RowCount + 1 Then
            Err.Raise vbObjectError + ERR_APP, "LoadCsr", _
                "[CSR_GAMMA_RATING] (" & SH_P_CSR & "): the matrix has " & RowCount & " rows and fewer columns"
        End If
    'Index the rating groups by row and reject a group on two rows
        Set mCsrRatingIdx = New Collection
        For RowIndex = 1 To RowCount
            Label = ToText(TableData(RowIndex, 1))
            If KeyIndex(mCsrRatingIdx, Label) > 0 Then
                Err.Raise vbObjectError + ERR_APP, "LoadCsr", _
                    "[CSR_GAMMA_RATING] data row " & RowIndex & " (" & SH_P_CSR & "): the group " & Label & " repeats"
            End If
            AddKey mCsrRatingIdx, Label, RowIndex
        Next RowIndex
    'Store the rating factor of each pair of rating groups
        ReDim mCsrRatingGamma(1 To RowCount, 1 To RowCount)
        For RowIndex = 1 To RowCount
            For ColumnIndex = 1 To RowCount
                mCsrRatingGamma(RowIndex, ColumnIndex) = TableNumber(TableData, RowIndex, ColumnIndex + 1, SH_P_CSR, _
                    "CSR_GAMMA_RATING")
            Next ColumnIndex
        Next RowIndex

'-------------------------------------------------------------------------------
' CHECK GROUPS
'-------------------------------------------------------------------------------
    'Every bucket's sector group and rating group needs a row in its matrix
        For BucketNumber = 1 To mCsrN
            If mCsrType(BucketNumber) <> vbNullString Then
                If KeyIndex(mCsrGroupIdx, mCsrGroup(BucketNumber)) = 0 Then
                    Err.Raise vbObjectError + ERR_APP, "LoadCsr", _
                        "[CSR_BUCKETS] (" & SH_P_CSR & "): bucket " & BucketNumber & " has sector group '" & _
                        mCsrGroup(BucketNumber) & "', which has no row in CSR_GAMMA_SECTOR"
                End If
                If KeyIndex(mCsrRatingIdx, mCsrRating(BucketNumber)) = 0 Then
                    Err.Raise vbObjectError + ERR_APP, "LoadCsr", _
                        "[CSR_BUCKETS] (" & SH_P_CSR & "): bucket " & BucketNumber & " has rating group '" & _
                        mCsrRating(BucketNumber) & "', which has no row in CSR_GAMMA_RATING"
                End If
            End If
        Next BucketNumber
    'Release the object reference
        Set KeyValues = Nothing

End Sub

Private Sub LoadCsrSec(ByRef tables As Variant)

'
'-------------------------------------------------------------------------------
'               LOAD THE CSR SECURITIZATION (NON-ACTP) PARAMETERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the parameters of securitization positions not included in the ACTP from
'   P_CSR_SEC: the bucket table and the correlations.
'
' WHY THIS EXISTS
'   CsrSecRiskWeight, CsrSecRhoTranche, CsrSecRhoTenor, CsrSecRhoBasis, BucketGamma,
'   IsValidBucket, IsOtherBucket and IsAddedBucket answer from these values.
'
' INPUTS
'   tables
'     Parameter tables that the input layer read (CORE_Input.ReadParameterTables)
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - reads CSR_SEC_NCTP_BUCKETS: the label of a row is a whole bucket number; the type
'       is TRANCHE or OTHER; the risk weight is the same for every tenor (CRR Article
'       325am(1), Table 7)
'     - reads RHO_TRANCHE, RHO_TENOR, RHO_BASIS and GAMMA from CSR_SEC_NCTP_PARAMS
'       (Articles 325an(1) and 325ao(1))
'     - reads OTHER_ADDED: TRUE adds the requirement of an OTHER bucket to the risk class
'       requirement outside the square root (Article 325ao(2)); FALSE keeps it inside
'
' ERROR POLICY
'   Raises (CORE_Util) when a table or a required key is missing or a value is blank or
'   not a number. Raises vbObjectError + ERR_APP, with the source "LoadCsrSec", when
'   CSR_SEC_NCTP_BUCKETS has no rows, a bucket that is not a whole number from 1 to
'   999999999, a bucket on two rows or a type other than TRANCHE and OTHER, or when
'   OTHER_ADDED is missing.
'
' DEPENDENCIES
'   ParameterKeyValues, ParameterTable, KVNumber, KVBool, KeyExists, TableNumber,
'   ToText, BucketLabel, AddKey, KeyIndex (CORE_Util); SH_P_CSR_SEC, ERR_APP
'   (CORE_Config).
'
' NOTES
'   The rows are kept by row and found by bucket label through a collection, so a large
'   bucket number sizes no array.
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
    Const PROC_NAME             As String = "CORE_Params.LoadCsrSec"

    Dim KeyValues               As Collection   'Key and value pairs of the CSR_SEC_NCTP_PARAMS table
    Dim TableData               As Variant      'Rows of the bucket table
    Dim RowCount                As Long         'Rows of the bucket table
    Dim ColumnCount             As Long         'Columns of the bucket table
    Dim RowIndex                As Long         'Row being read
    Dim BucketValue             As Double       'Bucket number of the row, as read
    Dim Label                   As String       'Bucket label of the row

'-------------------------------------------------------------------------------
' READ BUCKETS
'-------------------------------------------------------------------------------
    'Read the bucket table and reject one without rows
        TableData = ParameterTable(tables, SH_P_CSR_SEC, "CSR_SEC_NCTP_BUCKETS", RowCount, ColumnCount)
        If RowCount = 0 Then
            Err.Raise vbObjectError + ERR_APP, "LoadCsrSec", _
                "[CSR_SEC_NCTP_BUCKETS] (" & SH_P_CSR_SEC & "): the table has no rows"
        End If
    'Size the row arrays and rebuild the index
        mCsrSecN = RowCount
        ReDim mCsrSecType(1 To RowCount)
        ReDim mCsrSecRW(1 To RowCount)
        Set mCsrSecIdx = New Collection
    'Store the type and the risk weight of each row; reject a bucket that is not a whole number, a
    'bucket on two rows and an unknown type
        For RowIndex = 1 To RowCount
            BucketValue = TableNumber(TableData, RowIndex, 1, SH_P_CSR_SEC, "CSR_SEC_NCTP_BUCKETS")
            If BucketValue < 1# Or BucketValue > 999999999# Or BucketValue <> Fix(BucketValue) Then
                Err.Raise vbObjectError + ERR_APP, "LoadCsrSec", _
                    "[CSR_SEC_NCTP_BUCKETS] data row " & RowIndex & " (" & SH_P_CSR_SEC & "): the bucket '" & _
                    ToText(TableData(RowIndex, 1)) & "' is not a whole number from 1 to 999999999"
            End If
            Label = BucketLabel(TableData(RowIndex, 1))
            If KeyIndex(mCsrSecIdx, Label) > 0 Then
                Err.Raise vbObjectError + ERR_APP, "LoadCsrSec", _
                    "[CSR_SEC_NCTP_BUCKETS] data row " & RowIndex & " (" & SH_P_CSR_SEC & "): the bucket " & Label & " repeats"
            End If
            mCsrSecType(RowIndex) = ToText(TableData(RowIndex, 4))
            If mCsrSecType(RowIndex) <> "TRANCHE" And mCsrSecType(RowIndex) <> "OTHER" Then
                Err.Raise vbObjectError + ERR_APP, "LoadCsrSec", _
                    "[CSR_SEC_NCTP_BUCKETS] data row " & RowIndex & " (" & SH_P_CSR_SEC & "): the type of bucket " & _
                    Label & " must be TRANCHE or OTHER"
            End If
            mCsrSecRW(RowIndex) = TableNumber(TableData, RowIndex, 5, SH_P_CSR_SEC, "CSR_SEC_NCTP_BUCKETS")
            AddKey mCsrSecIdx, Label, RowIndex
        Next RowIndex

'-------------------------------------------------------------------------------
' READ PARAMETERS
'-------------------------------------------------------------------------------
    'Read the correlations
        Set KeyValues = ParameterKeyValues(tables, SH_P_CSR_SEC, "CSR_SEC_NCTP_PARAMS")
        mCsrSecRhoTranche = KVNumber(KeyValues, "RHO_TRANCHE", SH_P_CSR_SEC)
        mCsrSecRhoTenor = KVNumber(KeyValues, "RHO_TENOR", SH_P_CSR_SEC)
        mCsrSecRhoBasis = KVNumber(KeyValues, "RHO_BASIS", SH_P_CSR_SEC)
        mCsrSecGamma = KVNumber(KeyValues, "GAMMA", SH_P_CSR_SEC)
    'Read whether an other-sector bucket is added outside the square root
        If Not KeyExists(KeyValues, "OTHER_ADDED") Then
            Err.Raise vbObjectError + ERR_APP, "LoadCsrSec", _
                "[CSR_SEC_NCTP_PARAMS] (" & SH_P_CSR_SEC & "): OTHER_ADDED is missing"
        End If
        mCsrSecOtherAdded = KVBool(KeyValues, "OTHER_ADDED", False, SH_P_CSR_SEC)
    'Release the object reference
        Set KeyValues = Nothing

End Sub

Private Sub LoadCsrCtp(ByRef tables As Variant)

'
'-------------------------------------------------------------------------------
'                 LOAD THE CSR SECURITIZATION (ACTP) PARAMETERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the parameters of securitization positions included in the ACTP from
'   P_CSR_SEC: the bucket table, the correlations and the rating factor matrix.
'
' WHY THIS EXISTS
'   CsrCtpRiskWeight, CsrCtpRhoName, CsrCtpRhoTenor, CsrCtpRhoBasis, BucketGamma,
'   IsValidBucket and IsOtherBucket answer from these values.
'
' INPUTS
'   tables
'     Parameter tables that the input layer read (CORE_Input.ReadParameterTables)
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - reads CSR_SEC_CTP_BUCKETS: the label of a row is a whole bucket number; the
'       rating group, the sector group, the type (NAME or OTHER) and a risk weight that is
'       the same for every tenor (CRR Article 325ak, Table 6)
'     - reads RHO_NAME, RHO_TENOR and RHO_BASIS from CSR_SEC_CTP_PARAMS (Article
'       325al(1), which takes Article 325ai with a basis correlation of its own)
'     - reads the CSR_SEC_CTP_GAMMA_RATING matrix: the first column is the group of each
'       row, and the groups are indexed by row
'     - checks that the rating group of every bucket has a row in that matrix and that
'       its sector group has a row in CSR_GAMMA_SECTOR of P_CSR, which LoadCsr has read:
'       the gamma across buckets follows Article 325aj (Article 325al(2))
'
' ERROR POLICY
'   Raises (CORE_Util) when a table or a required key is missing or a value is blank or
'   not a number. Raises vbObjectError + ERR_APP, with the source "LoadCsrCtp", when
'   CSR_SEC_CTP_BUCKETS has no rows, a bucket that is not a whole number from 1 to
'   999999999, a bucket on two rows or a type other than NAME and OTHER, when the rating
'   matrix has no rows, fewer columns than its rows need or a group on two rows, or when
'   a bucket's rating group or sector group has no row in its matrix.
'
' DEPENDENCIES
'   ParameterKeyValues, ParameterTable, KVNumber, TableNumber, ToText, BucketLabel,
'   AddKey, KeyIndex (CORE_Util); SH_P_CSR_SEC, SH_P_CSR, ERR_APP (CORE_Config);
'   mCsrGroupIdx from LoadCsr.
'
' NOTES
'   Runs after LoadCsr, whose sector matrix it shares.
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
    Const PROC_NAME             As String = "CORE_Params.LoadCsrCtp"

    Dim KeyValues               As Collection   'Key and value pairs of the CSR_SEC_CTP_PARAMS table
    Dim TableData               As Variant      'Rows of the table being read
    Dim RowCount                As Long         'Rows of the table
    Dim ColumnCount             As Long         'Columns of the table
    Dim RowIndex                As Long         'Row being read
    Dim ColumnIndex             As Long         'Column of the rating matrix being read
    Dim BucketValue             As Double       'Bucket number of the row, as read
    Dim Label                   As String       'Bucket label of the row, or group of a matrix row

'-------------------------------------------------------------------------------
' READ BUCKETS
'-------------------------------------------------------------------------------
    'Read the bucket table and reject one without rows
        TableData = ParameterTable(tables, SH_P_CSR_SEC, "CSR_SEC_CTP_BUCKETS", RowCount, ColumnCount)
        If RowCount = 0 Then
            Err.Raise vbObjectError + ERR_APP, "LoadCsrCtp", _
                "[CSR_SEC_CTP_BUCKETS] (" & SH_P_CSR_SEC & "): the table has no rows"
        End If
    'Size the row arrays and rebuild the index
        mCsrCtpN = RowCount
        ReDim mCsrCtpLabel(1 To RowCount)
        ReDim mCsrCtpRating(1 To RowCount)
        ReDim mCsrCtpGroup(1 To RowCount)
        ReDim mCsrCtpType(1 To RowCount)
        ReDim mCsrCtpRW(1 To RowCount)
        Set mCsrCtpIdx = New Collection
    'Store the groups, the type and the risk weight of each row; reject a bucket that is not a whole
    'number, a bucket on two rows and an unknown type
        For RowIndex = 1 To RowCount
            BucketValue = TableNumber(TableData, RowIndex, 1, SH_P_CSR_SEC, "CSR_SEC_CTP_BUCKETS")
            If BucketValue < 1# Or BucketValue > 999999999# Or BucketValue <> Fix(BucketValue) Then
                Err.Raise vbObjectError + ERR_APP, "LoadCsrCtp", _
                    "[CSR_SEC_CTP_BUCKETS] data row " & RowIndex & " (" & SH_P_CSR_SEC & "): the bucket '" & _
                    ToText(TableData(RowIndex, 1)) & "' is not a whole number from 1 to 999999999"
            End If
            Label = BucketLabel(TableData(RowIndex, 1))
            If KeyIndex(mCsrCtpIdx, Label) > 0 Then
                Err.Raise vbObjectError + ERR_APP, "LoadCsrCtp", _
                    "[CSR_SEC_CTP_BUCKETS] data row " & RowIndex & " (" & SH_P_CSR_SEC & "): the bucket " & Label & " repeats"
            End If
            mCsrCtpLabel(RowIndex) = Label
            mCsrCtpRating(RowIndex) = ToText(TableData(RowIndex, 3))
            mCsrCtpGroup(RowIndex) = BucketLabel(TableData(RowIndex, 4))
            mCsrCtpType(RowIndex) = ToText(TableData(RowIndex, 5))
            If mCsrCtpType(RowIndex) <> "NAME" And mCsrCtpType(RowIndex) <> "OTHER" Then
                Err.Raise vbObjectError + ERR_APP, "LoadCsrCtp", _
                    "[CSR_SEC_CTP_BUCKETS] data row " & RowIndex & " (" & SH_P_CSR_SEC & "): the type of bucket " & _
                    Label & " must be NAME or OTHER"
            End If
            mCsrCtpRW(RowIndex) = TableNumber(TableData, RowIndex, 6, SH_P_CSR_SEC, "CSR_SEC_CTP_BUCKETS")
            AddKey mCsrCtpIdx, Label, RowIndex
        Next RowIndex

'-------------------------------------------------------------------------------
' READ PARAMETERS
'-------------------------------------------------------------------------------
    'Read the correlations
        Set KeyValues = ParameterKeyValues(tables, SH_P_CSR_SEC, "CSR_SEC_CTP_PARAMS")
        mCsrCtpRhoName = KVNumber(KeyValues, "RHO_NAME", SH_P_CSR_SEC)
        mCsrCtpRhoTenor = KVNumber(KeyValues, "RHO_TENOR", SH_P_CSR_SEC)
        mCsrCtpRhoBasis = KVNumber(KeyValues, "RHO_BASIS", SH_P_CSR_SEC)

'-------------------------------------------------------------------------------
' READ RATING MATRIX
'-------------------------------------------------------------------------------
    'Rating matrix: first column holds the row group, header holds the column groups
        TableData = ParameterTable(tables, SH_P_CSR_SEC, "CSR_SEC_CTP_GAMMA_RATING", RowCount, ColumnCount)
    'Reject a matrix without rows, or with fewer columns than its rows need
        If RowCount = 0 Then
            Err.Raise vbObjectError + ERR_APP, "LoadCsrCtp", _
                "[CSR_SEC_CTP_GAMMA_RATING] (" & SH_P_CSR_SEC & "): the table has no rows"
        End If
        If ColumnCount < RowCount + 1 Then
            Err.Raise vbObjectError + ERR_APP, "LoadCsrCtp", _
                "[CSR_SEC_CTP_GAMMA_RATING] (" & SH_P_CSR_SEC & "): the matrix has " & RowCount & " rows and fewer columns"
        End If
    'Index the rating groups by row and reject a group on two rows
        Set mCsrCtpRatingIdx = New Collection
        For RowIndex = 1 To RowCount
            Label = ToText(TableData(RowIndex, 1))
            If KeyIndex(mCsrCtpRatingIdx, Label) > 0 Then
                Err.Raise vbObjectError + ERR_APP, "LoadCsrCtp", _
                    "[CSR_SEC_CTP_GAMMA_RATING] data row " & RowIndex & " (" & SH_P_CSR_SEC & "): the group " & Label & " repeats"
            End If
            AddKey mCsrCtpRatingIdx, Label, RowIndex
        Next RowIndex
    'Store the rating factor of each pair of rating groups
        ReDim mCsrCtpRatingGamma(1 To RowCount, 1 To RowCount)
        For RowIndex = 1 To RowCount
            For ColumnIndex = 1 To RowCount
                mCsrCtpRatingGamma(RowIndex, ColumnIndex) = TableNumber(TableData, RowIndex, ColumnIndex + 1, _
                    SH_P_CSR_SEC, _
                    "CSR_SEC_CTP_GAMMA_RATING")
            Next ColumnIndex
        Next RowIndex

'-------------------------------------------------------------------------------
' CHECK GROUPS
'-------------------------------------------------------------------------------
    'Every bucket's rating group needs a row in the rating matrix, and its sector group a row in CSR_GAMMA_SECTOR
        For RowIndex = 1 To mCsrCtpN
            If KeyIndex(mCsrCtpRatingIdx, mCsrCtpRating(RowIndex)) = 0 Then
                Err.Raise vbObjectError + ERR_APP, "LoadCsrCtp", _
                    "[CSR_SEC_CTP_BUCKETS] (" & SH_P_CSR_SEC & "): bucket " & mCsrCtpLabel(RowIndex) & _
                    " has rating group '" & mCsrCtpRating(RowIndex) & "', which has no row in CSR_SEC_CTP_GAMMA_RATING"
            End If
            If KeyIndex(mCsrGroupIdx, mCsrCtpGroup(RowIndex)) = 0 Then
                Err.Raise vbObjectError + ERR_APP, "LoadCsrCtp", _
                    "[CSR_SEC_CTP_BUCKETS] (" & SH_P_CSR_SEC & "): bucket " & mCsrCtpLabel(RowIndex) & _
                    " has sector group '" & mCsrCtpGroup(RowIndex) & "', which has no row in CSR_GAMMA_SECTOR (" & SH_P_CSR & ")"
            End If
        Next RowIndex
    'Release the object reference
        Set KeyValues = Nothing

End Sub

Private Sub LoadEquity(ByRef tables As Variant)

'
'-------------------------------------------------------------------------------
'                          LOAD THE EQUITY PARAMETERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the equity parameters of P_EQ: the bucket table, the spot-repo correlation and
'   the cross-bucket gamma matrix.
'
' WHY THIS EXISTS
'   EqRiskWeight, EqNameCorrelation, EqRhoSpotRepo, BucketGamma, IsValidBucket and
'   IsOtherBucket answer from these values.
'
' INPUTS
'   tables
'     Parameter tables that the input layer read (CORE_Input.ReadParameterTables)
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - reads EQ_BUCKETS and finds the highest bucket number
'     - reads the EQ_GAMMA matrix and checks that it has a column per bucket number, so
'       the highest bucket number is at most the columns a sheet has when the arrays
'       are sized by it
'     - stores the type, spot risk weight, repo risk weight and name correlation of each
'       bucket by bucket number
'     - reads RHO_SPOT_REPO from EQ_PARAMS
'     - stores the EQ_GAMMA matrix, one row per bucket number in its first column, and
'       checks that every bucket of EQ_BUCKETS has a row
'
' ERROR POLICY
'   Raises (CORE_Util) when a table or a required key is missing or a value is blank or
'   not a number. Raises vbObjectError + ERR_APP, with the source "LoadEquity", when
'   EQ_BUCKETS has no rows, a bucket that is not a whole number from 1 to 999999999 or a
'   bucket on two rows; when EQ_GAMMA has fewer columns than the bucket numbers need, a
'   row for a bucket without a row in EQ_BUCKETS or a bucket on two rows; or when a bucket
'   of EQ_BUCKETS has no row in EQ_GAMMA.
'
' DEPENDENCIES
'   ParameterKeyValues, ParameterTable, KVNumber, TableNumber, ToText (CORE_Util); SH_P_EQ, ERR_APP
'   (CORE_Config).
'
' NOTES
'   The bucket numbers index the arrays, so the largest one sets their size. The limit of
'   nine digits is the one the bucket labels of the other risk classes have; the columns
'   of EQ_GAMMA are checked before the arrays are sized, so a bucket number above them
'   stops the run with the message of the matrix and not with the host's out of memory.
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
    Const PROC_NAME             As String = "CORE_Params.LoadEquity"

    Dim KeyValues               As Collection   'Key and value pairs of the EQ_PARAMS table
    Dim TableData               As Variant      'Rows of the bucket table
    Dim RowCount                As Long         'Rows of the bucket table
    Dim ColumnCount             As Long         'Columns of the bucket table
    Dim GammaData               As Variant      'Rows of the gamma matrix
    Dim GammaRowCount           As Long         'Rows of the gamma matrix
    Dim GammaColumnCount        As Long         'Columns of the gamma matrix
    Dim RowIndex                As Long         'Row being read
    Dim ColumnIndex             As Long         'Gamma column being read
    Dim BucketValue             As Double       'Bucket number of the row, as read
    Dim BucketNumber            As Long         'Bucket number of the row
    Dim HasRow()                As Boolean      'True when a bucket number has a row in EQ_BUCKETS
    Dim HasGammaRow()           As Boolean      'True when a bucket number has a row in EQ_GAMMA

'-------------------------------------------------------------------------------
' READ BUCKETS
'-------------------------------------------------------------------------------
    'Read the bucket table and reject one without rows
        TableData = ParameterTable(tables, SH_P_EQ, "EQ_BUCKETS", RowCount, ColumnCount)
        If RowCount = 0 Then
            Err.Raise vbObjectError + ERR_APP, "LoadEquity", "[EQ_BUCKETS] (" & SH_P_EQ & "): the table has no rows"
        End If
    'Check every bucket number and find the highest
        mEqN = 0
        For RowIndex = 1 To RowCount
            BucketValue = TableNumber(TableData, RowIndex, 1, SH_P_EQ, "EQ_BUCKETS")
            If BucketValue < 1# Or BucketValue > 999999999# Or BucketValue <> Fix(BucketValue) Then
                Err.Raise vbObjectError + ERR_APP, "LoadEquity", _
                    "[EQ_BUCKETS] data row " & RowIndex & " (" & SH_P_EQ & "): the bucket '" & _
                    ToText(TableData(RowIndex, 1)) & "' is not a whole number from 1 to 999999999"
            End If
            If CLng(BucketValue) > mEqN Then mEqN = CLng(BucketValue)
        Next RowIndex
    'Read the gamma matrix and reject one with fewer columns than the bucket numbers need, before any array is sized
        GammaData = ParameterTable(tables, SH_P_EQ, "EQ_GAMMA", GammaRowCount, GammaColumnCount)
        If GammaColumnCount < mEqN + 1 Then
            Err.Raise vbObjectError + ERR_APP, "LoadEquity", _
                "[EQ_GAMMA] (" & SH_P_EQ & "): the matrix needs one column per bucket number up to " & mEqN & _
                " and has fewer"
        End If
    'Size the bucket arrays
        ReDim mEqType(1 To mEqN)
        ReDim mEqRWSpot(1 To mEqN)
        ReDim mEqRWRepo(1 To mEqN)
        ReDim mEqRhoName(1 To mEqN)
        ReDim HasRow(1 To mEqN)
    'Store the type, risk weights and name correlation of each bucket and reject a bucket on two rows
        For RowIndex = 1 To RowCount
            BucketNumber = CLng(TableNumber(TableData, RowIndex, 1, SH_P_EQ, "EQ_BUCKETS"))
            If HasRow(BucketNumber) Then
                Err.Raise vbObjectError + ERR_APP, "LoadEquity", _
                    "[EQ_BUCKETS] data row " & RowIndex & " (" & SH_P_EQ & "): the bucket " & BucketNumber & " repeats"
            End If
            HasRow(BucketNumber) = True
            mEqType(BucketNumber) = ToText(TableData(RowIndex, 3))
            mEqRWSpot(BucketNumber) = TableNumber(TableData, RowIndex, 4, SH_P_EQ, "EQ_BUCKETS")
            mEqRWRepo(BucketNumber) = TableNumber(TableData, RowIndex, 5, SH_P_EQ, "EQ_BUCKETS")
            mEqRhoName(BucketNumber) = TableNumber(TableData, RowIndex, 6, SH_P_EQ, "EQ_BUCKETS")
        Next RowIndex

'-------------------------------------------------------------------------------
' READ PARAMETERS
'-------------------------------------------------------------------------------
    'Read the spot-repo correlation
        Set KeyValues = ParameterKeyValues(tables, SH_P_EQ, "EQ_PARAMS")
        mEqRhoSpotRepo = KVNumber(KeyValues, "RHO_SPOT_REPO", SH_P_EQ)

'-------------------------------------------------------------------------------
' READ GAMMA MATRIX
'-------------------------------------------------------------------------------
    'Store each row under its bucket number; reject a bucket without a row in EQ_BUCKETS and a bucket on two rows
        ReDim mEqGamma(1 To mEqN, 1 To mEqN)
        ReDim HasGammaRow(1 To mEqN)
        For RowIndex = 1 To GammaRowCount
            BucketValue = TableNumber(GammaData, RowIndex, 1, SH_P_EQ, "EQ_GAMMA")
            BucketNumber = 0
            If BucketValue >= 1# And BucketValue <= mEqN And BucketValue = Fix(BucketValue) Then
                If HasRow(CLng(BucketValue)) Then BucketNumber = CLng(BucketValue)
            End If
            If BucketNumber = 0 Then
                Err.Raise vbObjectError + ERR_APP, "LoadEquity", _
                    "[EQ_GAMMA] data row " & RowIndex & " (" & SH_P_EQ & "): the bucket '" & _
                    ToText(GammaData(RowIndex, 1)) & "' has no row in EQ_BUCKETS"
            End If
            If HasGammaRow(BucketNumber) Then
                Err.Raise vbObjectError + ERR_APP, "LoadEquity", _
                    "[EQ_GAMMA] data row " & RowIndex & " (" & SH_P_EQ & "): the bucket " & BucketNumber & " repeats"
            End If
            HasGammaRow(BucketNumber) = True
            For ColumnIndex = 1 To mEqN
                mEqGamma(BucketNumber, ColumnIndex) = TableNumber(GammaData, RowIndex, ColumnIndex + 1, SH_P_EQ, _
                    "EQ_GAMMA")
            Next ColumnIndex
        Next RowIndex
    'Reject a bucket of EQ_BUCKETS without a row in the gamma matrix
        For BucketNumber = 1 To mEqN
            If HasRow(BucketNumber) And Not HasGammaRow(BucketNumber) Then
                Err.Raise vbObjectError + ERR_APP, "LoadEquity", _
                    "[EQ_BUCKETS] (" & SH_P_EQ & "): bucket " & BucketNumber & " has no row in EQ_GAMMA"
            End If
        Next BucketNumber
    'Release the object reference
        Set KeyValues = Nothing

End Sub

Private Sub LoadCommodity(ByRef tables As Variant)

'
'-------------------------------------------------------------------------------
'                         LOAD THE COMMODITY PARAMETERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the commodity parameters of P_COM: the bucket table, the tenor and basis
'   correlations, the vertex of a spot sensitivity and the cross-bucket gamma matrix.
'
' WHY THIS EXISTS
'   ComRiskWeight, ComCommodityCorrelation, ComRhoTenor, ComRhoBasis, ComSpotVertex,
'   BucketGamma and IsValidBucket answer from these values.
'
' INPUTS
'   tables
'     Parameter tables that the input layer read (CORE_Input.ReadParameterTables)
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - reads COM_BUCKETS: each row is a bucket, keyed by its label, a number or a number
'       followed by letters (3A and 3B of CRR Article 325as, Table 9), with its risk
'       weight, its commodity correlation and the divisor of its tenor correlation
'     - reads RHO_TENOR, RHO_BASIS and SPOT_VERTEX from COM_PARAMS
'     - reads the COM_GAMMA matrix, whose columns follow the order of its rows, and finds
'       the row of each bucket
'
' ERROR POLICY
'   Raises (CORE_Util) when a table or a required key is missing or a value is blank or
'   not a number. Raises ERR_APP when COM_BUCKETS has no rows, when a bucket label is not
'   a number or a number followed by letters, when a label repeats, when a divisor is not
'   positive, when SPOT_VERTEX is neither 0 nor a vertex of COM_TENORS, when COM_GAMMA has
'   fewer columns than rows or repeats a row, or when a bucket has no row in COM_GAMMA.
'
' DEPENDENCIES
'   ParameterKeyValues, ParameterTable, KVNumber, TableNumber, BucketLabel, KeyIndex, AddKey,
'   InNumberList (CORE_Util); CsrBucketNumber; SH_P_COM, ERR_APP (CORE_Config).
'
' NOTES
'   LoadGeneral runs first: SPOT_VERTEX is checked against the vertices it loaded.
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
    Const PROC_NAME             As String = "CORE_Params.LoadCommodity"

    Dim KeyValues               As Collection   'Key and value pairs of the COM_PARAMS table
    Dim TableData               As Variant      'Rows of the table being read
    Dim RowCount                As Long         'Rows of the table
    Dim ColumnCount             As Long         'Columns of the table
    Dim RowIndex                As Long         'Row being read
    Dim ColumnIndex             As Long         'Gamma column being read
    Dim Label                   As String       'Bucket label of the row
    Dim GammaIdx                As Collection   'Row of each bucket in COM_GAMMA, keyed by bucket label
    Dim Labels()                As String       'Bucket label of each row of COM_BUCKETS

'-------------------------------------------------------------------------------
' READ BUCKETS
'-------------------------------------------------------------------------------
    'Read the bucket table and size the bucket arrays by its rows
        TableData = ParameterTable(tables, SH_P_COM, "COM_BUCKETS", RowCount, ColumnCount)
        If RowCount = 0 Then
            Err.Raise vbObjectError + ERR_APP, "LoadCommodity", "[COM_BUCKETS] (" & SH_P_COM & "): the table has no rows"
        End If
        mComN = RowCount
        Set mComIdx = New Collection
        mComLastLabel = vbNullString
        mComLastRow = 0
        ReDim mComRW(1 To mComN)
        ReDim mComRhoCty(1 To mComN)
        ReDim mComTenorDiv(1 To mComN)
        ReDim Labels(1 To mComN)
    'Store the risk weight, commodity correlation and tenor divisor of each bucket under its label
        For RowIndex = 1 To RowCount
            Label = BucketLabel(TableData(RowIndex, 1))
            If CsrBucketNumber(Label) = 0 Then
                Err.Raise vbObjectError + ERR_APP, "LoadCommodity", _
                    "[COM_BUCKETS] data row " & RowIndex & " (" & SH_P_COM & "): the bucket '" & Label & _
                    "' is not a number or a number followed by letters"
            End If
            If KeyIndex(mComIdx, Label) > 0 Then
                Err.Raise vbObjectError + ERR_APP, "LoadCommodity", _
                    "[COM_BUCKETS] data row " & RowIndex & " (" & SH_P_COM & "): the bucket " & Label & " repeats"
            End If
            AddKey mComIdx, Label, RowIndex
            Labels(RowIndex) = Label
            mComRW(RowIndex) = TableNumber(TableData, RowIndex, 3, SH_P_COM, "COM_BUCKETS")
            mComRhoCty(RowIndex) = TableNumber(TableData, RowIndex, 4, SH_P_COM, "COM_BUCKETS")
            mComTenorDiv(RowIndex) = TableNumber(TableData, RowIndex, 5, SH_P_COM, "COM_BUCKETS")
            If mComTenorDiv(RowIndex) <= 0# Then
                Err.Raise vbObjectError + ERR_APP, "LoadCommodity", _
                    "[COM_BUCKETS] data row " & RowIndex & " (" & SH_P_COM & "): the divisor of the tenor correlation is not positive"
            End If
        Next RowIndex

'-------------------------------------------------------------------------------
' READ PARAMETERS
'-------------------------------------------------------------------------------
    'Read the tenor and basis correlations
        Set KeyValues = ParameterKeyValues(tables, SH_P_COM, "COM_PARAMS")
        mComRhoTenor = KVNumber(KeyValues, "RHO_TENOR", SH_P_COM)
        mComRhoBasis = KVNumber(KeyValues, "RHO_BASIS", SH_P_COM)
    'Read the vertex of a spot sensitivity: 0, or one of the commodity vertices
        mComSpotVertex = KVNumber(KeyValues, "SPOT_VERTEX", SH_P_COM)
        If mComSpotVertex <> 0# Then
            If Not InNumberList(mComSpotVertex, mComTenors, mComTenorN) Then
                Err.Raise vbObjectError + ERR_APP, "LoadCommodity", _
                    "[COM_PARAMS] (" & SH_P_COM & "): SPOT_VERTEX must be 0 or a vertex of COM_TENORS"
            End If
        End If

'-------------------------------------------------------------------------------
' READ GAMMA MATRIX
'-------------------------------------------------------------------------------
    'Read the gamma matrix, whose columns follow the order of its rows
        TableData = ParameterTable(tables, SH_P_COM, "COM_GAMMA", RowCount, ColumnCount)
        If ColumnCount < RowCount + 1 Then
            Err.Raise vbObjectError + ERR_APP, "LoadCommodity", _
                "[COM_GAMMA] (" & SH_P_COM & "): the matrix has " & RowCount & " rows and fewer columns"
        End If
        Set GammaIdx = New Collection
        For RowIndex = 1 To RowCount
            Label = BucketLabel(TableData(RowIndex, 1))
            If KeyIndex(GammaIdx, Label) > 0 Then
                Err.Raise vbObjectError + ERR_APP, "LoadCommodity", _
                    "[COM_GAMMA] data row " & RowIndex & " (" & SH_P_COM & "): the bucket " & Label & " repeats"
            End If
            AddKey GammaIdx, Label, RowIndex
        Next RowIndex
        If RowCount > 0 Then ReDim mComGamma(1 To RowCount, 1 To RowCount)
        For RowIndex = 1 To RowCount
            For ColumnIndex = 1 To RowCount
                mComGamma(RowIndex, ColumnIndex) = TableNumber(TableData, RowIndex, ColumnIndex + 1, SH_P_COM, _
                    "COM_GAMMA")
            Next ColumnIndex
        Next RowIndex
    'Find the gamma row of each bucket
        ReDim mComGammaRow(1 To mComN)
        For RowIndex = 1 To mComN
            mComGammaRow(RowIndex) = KeyIndex(GammaIdx, Labels(RowIndex))
            If mComGammaRow(RowIndex) = 0 Then
                Err.Raise vbObjectError + ERR_APP, "LoadCommodity", _
                    "[COM_BUCKETS] (" & SH_P_COM & "): bucket " & Labels(RowIndex) & " has no row in COM_GAMMA"
            End If
        Next RowIndex
    'Release the object references
        Set KeyValues = Nothing
        Set GammaIdx = Nothing

End Sub

Private Sub LoadCurrencyMap(ByRef tables As Variant)

'
'-------------------------------------------------------------------------------
'                             LOAD THE CURRENCY MAP
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads CURRENCY_MAP of P_General: the codes of the bank's systems that a GIRR or FX
'   row may name in place of a currency of CURRENCIES, each with the regulatory currency
'   it stands for or the commodity bucket it belongs to.
'
' WHY THIS EXISTS
'   An offshore code such as CNH and its onshore currency are one risk factor (CRR
'   Article 325q(4)), and gold and the other precious metals are commodities of bucket 7
'   (CRR Article 325as, Table 9). Adding those codes to CURRENCIES would make each a
'   bucket of its own (#640).
'
' INPUTS
'   tables
'     Parameter tables that the input layer read (CORE_Input.ReadParameterTables)
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Rebuilds the map from the rows of CURRENCY_MAP. For each row:
'     - reads the source code (column 1), the regulatory currency (2) and the commodity
'       bucket (3); the treatment (4) is a note that the run does not read
'     - stops the run when the code repeats, when the row has both a currency and a
'       bucket, when it has neither, when the currency is not in CURRENCIES or when the
'       bucket is not in COM_BUCKETS
'     - logs a warning when the code is also in CURRENCIES and the map prevails: for a
'       commodity row always, for a currency row while OFFSHORE_CCY_MAP is on (#669)
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP on the stops above, RequireCurrency for a currency
'   outside CURRENCIES. The warning does not stop the run.
'
' DEPENDENCIES
'   ParameterTable, ToText, BucketLabel, KeyExists, KeyIndex, AddKey, LogMessage
'   (CORE_Util); RequireCurrency; SH_P_GENERAL, SH_P_COM, ERR_APP (CORE_Config).
'
' NOTES
'   LoadGeneral and LoadCommodity run first: the currencies and the commodity buckets
'   are the ones they read. A table without rows maps no code.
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
    Const PROC_NAME             As String = "CORE_Params.LoadCurrencyMap"

    Dim TableData               As Variant      'Rows of CURRENCY_MAP
    Dim RowCount                As Long         'Rows of the table
    Dim ColumnCount             As Long         'Columns of the table
    Dim RowIndex                As Long         'Row being read
    Dim Code                    As String       'Source code of the row
    Dim Place                   As String       'Table, row and sheet of the row, for the messages

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Forget the map of the last run and size it for the rows of the table
        Set mMapIdx = New Collection
        TableData = ParameterTable(tables, SH_P_GENERAL, "CURRENCY_MAP", RowCount, ColumnCount)
        mMapN = RowCount
        If RowCount > 0 Then
            ReDim mMapCcy(1 To RowCount)
            ReDim mMapBucket(1 To RowCount)
        End If

'-------------------------------------------------------------------------------
' READ THE MAP
'-------------------------------------------------------------------------------
    'Read each row and stop the run when it maps a code twice, to both or to nothing
        For RowIndex = 1 To RowCount
            Place = "[CURRENCY_MAP] data row " & RowIndex & " (" & SH_P_GENERAL & ")"
            Code = ToText(TableData(RowIndex, 1))
            mMapCcy(RowIndex) = ToText(TableData(RowIndex, 2))
            mMapBucket(RowIndex) = BucketLabel(TableData(RowIndex, 3))
            If KeyIndex(mMapIdx, Code) > 0 Then
                Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                    Place & ": the code " & Code & " repeats"
            End If
            If Len(mMapCcy(RowIndex)) > 0 And Len(mMapBucket(RowIndex)) > 0 Then
                Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                    Place & ": the code " & Code & " has both a regulatory currency and a commodity bucket"
            End If
            If Len(mMapCcy(RowIndex)) = 0 And Len(mMapBucket(RowIndex)) = 0 Then
                Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                    Place & ": the code " & Code & " has neither a regulatory currency nor a commodity bucket"
            End If
            If Len(mMapCcy(RowIndex)) > 0 Then
                RequireCurrency mMapCcy(RowIndex), PROC_NAME, "CURRENCY_MAP", SH_P_GENERAL, RowIndex
            End If
            If Len(mMapBucket(RowIndex)) > 0 And KeyIndex(mComIdx, mMapBucket(RowIndex)) = 0 Then
                Err.Raise vbObjectError + ERR_APP, PROC_NAME, _
                    Place & ": the commodity bucket " & mMapBucket(RowIndex) & " is not in COM_BUCKETS (" & SH_P_COM & ")"
            End If
            AddKey mMapIdx, Code, RowIndex
    'Warn when the code is also a currency of CURRENCIES, which the map overrides; with
    'OFFSHORE_CCY_MAP off a currency row does not apply
            If KeyExists(mCurrencies, Code) And (mOffshoreCcyMapOn Or Len(mMapBucket(RowIndex)) > 0) Then
                LogMessage "WARN", SH_P_GENERAL, Place & ": the code " & Code & _
                    " is also in CURRENCIES; the map prevails", _
                    findingReference:=Code, findingCode:="PARAM-CURRENCY-MAPPED", findingField:="Code"
            End If
        Next RowIndex

End Sub

Private Sub LoadFx(ByRef tables As Variant)

'
'-------------------------------------------------------------------------------
'                            LOAD THE FX PARAMETERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the FX parameters of P_FX: the risk weight, the gamma, the two divisors, the
'   currency pairs with a risk weight of their own and the specified currency pairs.
'
' WHY THIS EXISTS
'   FxRiskWeight, FxCurvatureDivisor, BucketGamma and the specified-pair test answer from
'   these values.
'
' INPUTS
'   tables
'     Parameter tables that the input layer read (CORE_Input.ReadParameterTables)
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - reads RW, GAMMA, SPECIFIED_DIVISOR and CURVATURE_DIVISOR from FX_PARAMS
'     - reads FIRST_ORDER_CROSSES from FX_PARAMS: TRUE when a cross of two currencies each
'       listed against USD counts as a listed pair
'     - rebuilds the currency pairs of FX_RW_PAIRS, each with the method RW (the value is
'       the risk weight) or DIVISOR (the value divides RW)
'     - rebuilds the specified pairs from FX_SPECIFIED_PAIRS, adding each pair once
'     - checks that each currency of the two pair tables is in CURRENCIES; a specified
'       pair without a slash is tested as one code
'
' ERROR POLICY
'   Raises (CORE_Util) when a table or a required key is missing or a value is blank or
'   not a number. Raises vbObjectError + ERR_APP, with the source "LoadFx", when
'   FIRST_ORDER_CROSSES is missing, or a row of FX_RW_PAIRS is not a pair of two different
'   currencies written AAA/BBB, repeats a pair, has a method other than RW or DIVISOR, a
'   negative risk weight or a divisor that is not positive. RequireCurrency raises when a
'   currency of FX_RW_PAIRS or FX_SPECIFIED_PAIRS is not in CURRENCIES.
'
' DEPENDENCIES
'   ParameterKeyValues, ParameterTable, KVNumber, KVBool, TableNumber, ToText, KeyExists, AddKey
'   (CORE_Util); RequireCurrency; SH_P_FX (CORE_Config); ERR_APP (CORE_Util).
'
' NOTES
'   The tables carry the CRR values as parameters: Article 325av(2), (3) and (5) for the
'   pairs with a risk weight of their own, Article 325av(4) for the specified pairs.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Params.LoadFx"

    Dim KeyValues               As Collection   'Key and value pairs of the FX_PARAMS table
    Dim TableData               As Variant      'Rows of the table being read
    Dim RowCount                As Long         'Rows of the table
    Dim ColumnCount             As Long         'Columns of the table
    Dim RowIndex                As Long         'Row being read
    Dim PairText                As String       'Currency pair of a row, as AAA/BBB
    Dim SlashAt                 As Long         'Position of the slash in the pair
    Dim CcyA                    As String       'First currency of a pair
    Dim CcyB                    As String       'Second currency of a pair

'-------------------------------------------------------------------------------
' READ PARAMETERS
'-------------------------------------------------------------------------------
    'Read the risk weight, the gamma and the two divisors
        Set KeyValues = ParameterKeyValues(tables, SH_P_FX, "FX_PARAMS")
        mFxRW = KVNumber(KeyValues, "RW", SH_P_FX)
        mFxGamma = KVNumber(KeyValues, "GAMMA", SH_P_FX)
        mFxSpecDivisor = KVNumber(KeyValues, "SPECIFIED_DIVISOR", SH_P_FX)
        mFxCurvDivisor = KVNumber(KeyValues, "CURVATURE_DIVISOR", SH_P_FX)
    'Read whether a first-order cross of two listed pairs counts as a listed pair
        If Not KeyExists(KeyValues, "FIRST_ORDER_CROSSES") Then
            Err.Raise vbObjectError + ERR_APP, "LoadFx", _
                "[FX_PARAMS] (" & SH_P_FX & "): FIRST_ORDER_CROSSES is missing"
        End If
        mFxCrossesOn = KVBool(KeyValues, "FIRST_ORDER_CROSSES", False, SH_P_FX)

'-------------------------------------------------------------------------------
' READ PAIR RISK WEIGHTS
'-------------------------------------------------------------------------------
    'Rebuild the currency pairs with a risk weight of their own, keyed in both orders
        Set mFxPairIdx = New Collection
        TableData = ParameterTable(tables, SH_P_FX, "FX_RW_PAIRS", RowCount, ColumnCount)
        mFxPairN = RowCount
        If RowCount > 0 Then
            ReDim mFxPairIsRW(1 To RowCount)
            ReDim mFxPairValue(1 To RowCount)
        End If
        For RowIndex = 1 To RowCount
            PairText = ToText(TableData(RowIndex, 1))
            SlashAt = InStr(1, PairText, "/", BINARY_COMPARE)
            CcyA = vbNullString
            CcyB = vbNullString
            If SlashAt > 0 Then
                CcyA = Trim$(Left$(PairText, SlashAt - 1))
                CcyB = Trim$(Mid$(PairText, SlashAt + 1))
            End If
            If CcyA = vbNullString Or CcyB = vbNullString Or CcyA = CcyB Then
                Err.Raise vbObjectError + ERR_APP, "LoadFx", _
                    "[FX_RW_PAIRS] data row " & RowIndex & " (" & SH_P_FX & "): the pair '" & PairText & _
                    "' is not two different currencies written AAA/BBB"
            End If
            RequireCurrency CcyA, "LoadFx", "FX_RW_PAIRS", SH_P_FX, RowIndex
            RequireCurrency CcyB, "LoadFx", "FX_RW_PAIRS", SH_P_FX, RowIndex
            If KeyExists(mFxPairIdx, CcyA & "/" & CcyB) Then
                Err.Raise vbObjectError + ERR_APP, "LoadFx", _
                    "[FX_RW_PAIRS] data row " & RowIndex & " (" & SH_P_FX & "): the pair " & PairText & " repeats"
            End If
            mFxPairValue(RowIndex) = TableNumber(TableData, RowIndex, 3, SH_P_FX, "FX_RW_PAIRS")
            Select Case ToText(TableData(RowIndex, 2))
                Case "RW"
                    mFxPairIsRW(RowIndex) = True
                    If mFxPairValue(RowIndex) < 0# Then
                        Err.Raise vbObjectError + ERR_APP, "LoadFx", _
                            "[FX_RW_PAIRS] data row " & RowIndex & " (" & SH_P_FX & "): the risk weight is negative"
                    End If
                Case "DIVISOR"
                    mFxPairIsRW(RowIndex) = False
                    If mFxPairValue(RowIndex) <= 0# Then
                        Err.Raise vbObjectError + ERR_APP, "LoadFx", _
                            "[FX_RW_PAIRS] data row " & RowIndex & " (" & SH_P_FX & "): the divisor is not positive"
                    End If
                Case Else
                    Err.Raise vbObjectError + ERR_APP, "LoadFx", _
                        "[FX_RW_PAIRS] data row " & RowIndex & " (" & SH_P_FX & "): the method must be RW or DIVISOR"
            End Select
            AddKey mFxPairIdx, CcyA & "/" & CcyB, RowIndex
            AddKey mFxPairIdx, CcyB & "/" & CcyA, RowIndex
        Next RowIndex

'-------------------------------------------------------------------------------
' READ SPECIFIED PAIRS
'-------------------------------------------------------------------------------
    'Rebuild the specified pairs, keeping each pair once
        Set mFxSpecPairs = New Collection
        TableData = ParameterTable(tables, SH_P_FX, "FX_SPECIFIED_PAIRS", RowCount, ColumnCount)
        For RowIndex = 1 To RowCount
            PairText = ToText(TableData(RowIndex, 1))
            SlashAt = InStr(1, PairText, "/", BINARY_COMPARE)
            If SlashAt > 0 Then
                RequireCurrency Trim$(Left$(PairText, SlashAt - 1)), "LoadFx", "FX_SPECIFIED_PAIRS", SH_P_FX, RowIndex
                RequireCurrency Trim$(Mid$(PairText, SlashAt + 1)), "LoadFx", "FX_SPECIFIED_PAIRS", SH_P_FX, RowIndex
            Else
                RequireCurrency PairText, "LoadFx", "FX_SPECIFIED_PAIRS", SH_P_FX, RowIndex
            End If
            If Not KeyExists(mFxSpecPairs, ToText(TableData(RowIndex, 1))) Then
                AddKey mFxSpecPairs, ToText(TableData(RowIndex, 1)), True
            End If
        Next RowIndex
    'Release the object reference
        Set KeyValues = Nothing

End Sub

Private Sub LoadDrc(ByRef tables As Variant)

'
'-------------------------------------------------------------------------------
'                            LOAD THE DRC PARAMETERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the DRC parameters of P_DRC: the risk weights by credit quality, the seniority
'   ranks and loss given default, the buckets, the maturity limits and the maturity a
'   cash equity may take.
'
' WHY THIS EXISTS
'   The Drc* accessors answer from these values.
'
' INPUTS
'   tables
'     Parameter tables that the input layer read (CORE_Input.ReadParameterTables)
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - reads DRC_RW into a collection of risk weights by credit quality
'     - reads DRC_SENIORITY into a rank collection and a loss given default collection by
'       seniority
'     - reads DRC_BUCKETS into a collection of positions by bucket name and an array of
'       the names
'     - reads MIN_MATURITY, MAX_MATURITY and EQUITY_ANY_MATURITY from DRC_PARAMS
'
' ERROR POLICY
'   Raises (CORE_Util) when a table or a required key is missing or a value is blank or
'   not a number. Raises vbObjectError + ERR_APP, with the source "LoadDrc", when a credit
'   quality, a seniority or a bucket is on two rows of its table, when DRC_BUCKETS has no
'   rows, when MIN_MATURITY is above MAX_MATURITY, or when EQUITY_ANY_MATURITY is missing.
'
' DEPENDENCIES
'   ParameterKeyValues, ParameterTable, KVNumber, KVBool, KeyExists, TableNumber, ToText, AddKey
'   (CORE_Util); SH_P_DRC, ERR_APP (CORE_Config).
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
    Const PROC_NAME             As String = "CORE_Params.LoadDrc"

    Dim KeyValues               As Collection   'Key and value pairs of the DRC_PARAMS table
    Dim TableData               As Variant      'Rows of the table being read
    Dim RowCount                As Long         'Rows of the table
    Dim ColumnCount             As Long         'Columns of the table
    Dim RowIndex                As Long         'Row being read
    Dim RowKey                  As String       'Key of the row: its credit quality, seniority or bucket

'-------------------------------------------------------------------------------
' READ RISK WEIGHTS
'-------------------------------------------------------------------------------
    'Read the risk weight of each credit quality and reject a credit quality on two rows
        Set mDrcRW = New Collection
        TableData = ParameterTable(tables, SH_P_DRC, "DRC_RW", RowCount, ColumnCount)
        For RowIndex = 1 To RowCount
            RowKey = ToText(TableData(RowIndex, 1))
            If KeyExists(mDrcRW, RowKey) Then
                Err.Raise vbObjectError + ERR_APP, "LoadDrc", _
                    "[DRC_RW] data row " & RowIndex & " (" & SH_P_DRC & "): the credit quality " & RowKey & " repeats"
            End If
            AddKey mDrcRW, RowKey, TableNumber(TableData, RowIndex, 2, SH_P_DRC, "DRC_RW")
        Next RowIndex

'-------------------------------------------------------------------------------
' READ SENIORITIES
'-------------------------------------------------------------------------------
    'Read the rank and the loss given default of each seniority and reject a seniority on two rows
        Set mDrcLGD = New Collection
        Set mDrcRank = New Collection
        TableData = ParameterTable(tables, SH_P_DRC, "DRC_SENIORITY", RowCount, ColumnCount)
        For RowIndex = 1 To RowCount
            RowKey = ToText(TableData(RowIndex, 1))
            If KeyExists(mDrcRank, RowKey) Then
                Err.Raise vbObjectError + ERR_APP, "LoadDrc", _
                    "[DRC_SENIORITY] data row " & RowIndex & " (" & SH_P_DRC & "): the seniority " & RowKey & " repeats"
            End If
            AddKey mDrcRank, RowKey, CLng(TableNumber(TableData, RowIndex, 2, SH_P_DRC, "DRC_SENIORITY"))
            AddKey mDrcLGD, RowKey, TableNumber(TableData, RowIndex, 3, SH_P_DRC, "DRC_SENIORITY")
        Next RowIndex

'-------------------------------------------------------------------------------
' READ BUCKETS
'-------------------------------------------------------------------------------
    'Read the bucket table and reject one without rows
        Set mDrcBuckets = New Collection
        TableData = ParameterTable(tables, SH_P_DRC, "DRC_BUCKETS", RowCount, ColumnCount)
        If RowCount = 0 Then
            Err.Raise vbObjectError + ERR_APP, "LoadDrc", "[DRC_BUCKETS] (" & SH_P_DRC & "): the table has no rows"
        End If
    'Index the bucket names by position and reject a bucket on two rows
        ReDim mDrcBucketNames(1 To RowCount)
        For RowIndex = 1 To RowCount
            RowKey = ToText(TableData(RowIndex, 1))
            If KeyExists(mDrcBuckets, RowKey) Then
                Err.Raise vbObjectError + ERR_APP, "LoadDrc", _
                    "[DRC_BUCKETS] data row " & RowIndex & " (" & SH_P_DRC & "): the bucket " & RowKey & " repeats"
            End If
            AddKey mDrcBuckets, RowKey, RowIndex
            mDrcBucketNames(RowIndex) = RowKey
        Next RowIndex

'-------------------------------------------------------------------------------
' READ PARAMETERS
'-------------------------------------------------------------------------------
    'Read the minimum and maximum maturity and reject a minimum above the maximum
        Set KeyValues = ParameterKeyValues(tables, SH_P_DRC, "DRC_PARAMS")
        mDrcMinMat = KVNumber(KeyValues, "MIN_MATURITY", SH_P_DRC)
        mDrcMaxMat = KVNumber(KeyValues, "MAX_MATURITY", SH_P_DRC)
        If mDrcMinMat > mDrcMaxMat Then
            Err.Raise vbObjectError + ERR_APP, "LoadDrc", _
                "[DRC_PARAMS] (" & SH_P_DRC & "): MIN_MATURITY is above MAX_MATURITY"
        End If
    'Read whether a cash equity may take any maturity
        If Not KeyExists(KeyValues, "EQUITY_ANY_MATURITY") Then
            Err.Raise vbObjectError + ERR_APP, "LoadDrc", _
                "[DRC_PARAMS] (" & SH_P_DRC & "): EQUITY_ANY_MATURITY is missing"
        End If
        mDrcEquityAnyMat = KVBool(KeyValues, "EQUITY_ANY_MATURITY", False, SH_P_DRC)
    'Release the object reference
        Set KeyValues = Nothing

End Sub

Private Sub LoadDrcSec(ByRef tables As Variant)

'
'-------------------------------------------------------------------------------
'                    LOAD THE SECURITIZATION DRC PARAMETERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the default risk parameters of the securitizations from P_DRC: the risk weight
'   factor, the factor of a negative ACTP bucket and the buckets of the securitizations
'   not in the ACTP.
'
' WHY THIS EXISTS
'   The DrcSec* accessors answer from these values (#540).
'
' INPUTS
'   tables
'     Parameter tables that the input layer read (CORE_Input.ReadParameterTables)
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - reads RW_FACTOR and ACTP_NEGATIVE_FACTOR from DRC_SEC_PARAMS
'     - reads DRC_SEC_BUCKETS into a collection of positions by bucket name and an array
'       of the names
'
' ERROR POLICY
'   Raises (CORE_Util) when a table or a required key is missing or a value is blank or
'   not a number. Raises vbObjectError + ERR_APP, with the source "LoadDrcSec", when a
'   factor is below zero, when DRC_SEC_BUCKETS has no rows, or when a bucket is on two
'   rows.
'
' DEPENDENCIES
'   ParameterKeyValues, ParameterTable, KVNumber, KeyExists, ToText, AddKey (CORE_Util);
'   SH_P_DRC, ERR_APP (CORE_Config).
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
    Const PROC_NAME             As String = "CORE_Params.LoadDrcSec"

    Dim KeyValues               As Collection   'Key and value pairs of DRC_SEC_PARAMS
    Dim TableData               As Variant      'Rows of DRC_SEC_BUCKETS
    Dim RowCount                As Long         'Rows of the table
    Dim ColumnCount             As Long         'Columns of the table
    Dim RowIndex                As Long         'Row being read
    Dim RowKey                  As String       'Bucket of the row

'-------------------------------------------------------------------------------
' READ PARAMETERS
'-------------------------------------------------------------------------------
    'Read the two factors and reject a negative one
        Set KeyValues = ParameterKeyValues(tables, SH_P_DRC, "DRC_SEC_PARAMS")
        mDrcSecRwFactor = KVNumber(KeyValues, "RW_FACTOR", SH_P_DRC)
        mDrcSecNegFactor = KVNumber(KeyValues, "ACTP_NEGATIVE_FACTOR", SH_P_DRC)
        If mDrcSecRwFactor < 0# Then
            Err.Raise vbObjectError + ERR_APP, "LoadDrcSec", _
                "[DRC_SEC_PARAMS] (" & SH_P_DRC & "): RW_FACTOR must not be below zero"
        End If
        If mDrcSecNegFactor < 0# Then
            Err.Raise vbObjectError + ERR_APP, "LoadDrcSec", _
                "[DRC_SEC_PARAMS] (" & SH_P_DRC & "): ACTP_NEGATIVE_FACTOR must not be below zero"
        End If

'-------------------------------------------------------------------------------
' READ BUCKETS
'-------------------------------------------------------------------------------
    'Read the bucket table and reject one without rows
        Set mDrcSecBuckets = New Collection
        TableData = ParameterTable(tables, SH_P_DRC, "DRC_SEC_BUCKETS", RowCount, ColumnCount)
        If RowCount = 0 Then
            Err.Raise vbObjectError + ERR_APP, "LoadDrcSec", "[DRC_SEC_BUCKETS] (" & SH_P_DRC & "): the table has no rows"
        End If
    'Index the bucket names by position and reject a bucket on two rows
        ReDim mDrcSecBucketNames(1 To RowCount)
        For RowIndex = 1 To RowCount
            RowKey = ToText(TableData(RowIndex, 1))
            If KeyExists(mDrcSecBuckets, RowKey) Then
                Err.Raise vbObjectError + ERR_APP, "LoadDrcSec", _
                    "[DRC_SEC_BUCKETS] data row " & RowIndex & " (" & SH_P_DRC & "): the bucket " & RowKey & " repeats"
            End If
            AddKey mDrcSecBuckets, RowKey, RowIndex
            mDrcSecBucketNames(RowIndex) = RowKey
        Next RowIndex
    'Release the object reference
        Set KeyValues = Nothing

End Sub

Private Sub LoadRrao(ByRef tables As Variant)

'
'-------------------------------------------------------------------------------
'                           LOAD THE RRAO PARAMETERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the RRAO risk weight and multiplier of each category from P_RRAO.
'
' WHY THIS EXISTS
'   RraoRiskWeight and RraoMultiplier answer from these collections.
'
' INPUTS
'   tables
'     Parameter tables that the input layer read (CORE_Input.ReadParameterTables)
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads the RRAO_RW table and stores the risk weight and the multiplier of each
'   category in two collections keyed by category.
'
' ERROR POLICY
'   Raises (CORE_Util) when the table is missing or a risk weight or a multiplier is
'   blank or not a number. Raises vbObjectError + ERR_APP, with the source "LoadRrao",
'   when a category is on two rows.
'
' DEPENDENCIES
'   ParameterTable, TableNumber, ToText, KeyExists, AddKey (CORE_Util); SH_P_RRAO, ERR_APP
'   (CORE_Config).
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
    Const PROC_NAME             As String = "CORE_Params.LoadRrao"

    Dim TableData               As Variant  'Rows of the RRAO_RW table
    Dim RowCount                As Long     'Rows of the table
    Dim ColumnCount             As Long     'Columns of the table
    Dim RowIndex                As Long     'Row being read
    Dim RowKey                  As String   'Category of the row

'-------------------------------------------------------------------------------
' READ RISK WEIGHTS
'-------------------------------------------------------------------------------
    'Read the risk weight and the multiplier of each RRAO category and reject a category on two rows
        Set mRraoRW = New Collection
        Set mRraoMult = New Collection
        TableData = ParameterTable(tables, SH_P_RRAO, "RRAO_RW", RowCount, ColumnCount)
        For RowIndex = 1 To RowCount
            RowKey = ToText(TableData(RowIndex, 1))
            If KeyExists(mRraoRW, RowKey) Then
                Err.Raise vbObjectError + ERR_APP, "LoadRrao", _
                    "[RRAO_RW] data row " & RowIndex & " (" & SH_P_RRAO & "): the category " & RowKey & " repeats"
            End If
            AddKey mRraoRW, RowKey, TableNumber(TableData, RowIndex, 2, SH_P_RRAO, "RRAO_RW")
            AddKey mRraoMult, RowKey, TableNumber(TableData, RowIndex, 3, SH_P_RRAO, "RRAO_RW")
        Next RowIndex

End Sub

'
'-------------------------------------------------------------------------------
'
'                        SETTINGS AND GENERAL ACCESSORS
'
'-------------------------------------------------------------------------------
'

Public Function ReportingCcy() As String

'
'-------------------------------------------------------------------------------
'                         RETURN THE REPORTING CURRENCY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the reporting currency of the run.
'
' WHY THIS EXISTS
'   Callers compare currencies with the reporting currency; the value stays private to the
'   module.
'
' INPUTS
'   None
'
' RETURNS
'   The reporting currency in upper case, EUR when the setting is absent.
'
' BEHAVIOR
'   Returns the currency stored by LoadSettings.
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
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the stored value
        ReportingCcy = mReportingCcy

End Function

Public Function FxCurvatureDivisor(ByVal refReportingCcy As Boolean) As Double

'
'-------------------------------------------------------------------------------
'                       RESOLVE THE FX CURVATURE DIVISOR
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the divisor that applies to an FX curvature charge under the supervisory
'   discretion.
'
' WHY THIS EXISTS
'   The discretion depends on two switches of the Control sheet and on whether the
'   instrument references the reporting currency.
'
' INPUTS
'   refReportingCcy
'     True when the instrument references the reporting currency
'
' RETURNS
'   The FX curvature divisor when the discretion applies, otherwise 1.
'
' BEHAVIOR
'   Returns the divisor when:
'     - the switch for all FX instruments is on, or
'     - the switch for options is on and the instrument does not reference the reporting
'       currency
'   Returns 1 otherwise.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   CRR Article 325q(5): options not referencing the reporting currency may be divided by
'   1.5; Article 325q(6): all FX instruments only with supervisory approval (the _ALL
'   switch).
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
    'Apply the divisor to all FX instruments, or to options not referencing the reporting currency
        If mFxCurvDivisorAllOn Or (mFxCurvDivisorOn And Not refReportingCcy) Then
            FxCurvatureDivisor = mFxCurvDivisor
        Else
            FxCurvatureDivisor = 1#
        End If

End Function

Public Function ScenarioCorrelation(ByVal rho As Double, ByVal scen As Long) As Double

'
'-------------------------------------------------------------------------------
'                      TRANSFORM A CORRELATION BY SCENARIO
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns a correlation transformed for a correlation scenario.
'
' WHY THIS EXISTS
'   Callers hold a medium-scenario correlation and need the one of the scenario they are
'   calculating; the transform is kept in one place.
'
' INPUTS
'   rho
'     Correlation in the medium scenario
'
'   scen
'     Correlation scenario, one of the SCEN_* constants
'
' RETURNS
'   The correlation for the scenario; rho itself for the medium scenario or any other
'   value.
'
' BEHAVIOR
'   Transforms rho by scenario:
'     - SCEN_HIGH: min(HIGH_MULTIPLIER * rho, 1)
'     - SCEN_LOW: max(2 * rho - 1, LOW_MULTIPLIER * rho)
'     - any other value: rho
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   MinD, MaxD (CORE_Util); SCEN_HIGH, SCEN_LOW (CORE_Config).
'
' NOTES
'   Correlation scenario transform (CRR Article 325h(2)): high = min(1.25 rho, 1), low =
'   max(2 rho - 1, 0.75 rho), medium = rho. The multipliers 1.25 and 0.75 are read from
'   P_General.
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
    'Transform the correlation for the scenario
        Select Case scen
            Case SCEN_HIGH
                ScenarioCorrelation = MinD(mHighMult * rho, 1#)
            Case SCEN_LOW
                ScenarioCorrelation = MaxD(2# * rho - 1#, mLowMult * rho)
            Case Else
                ScenarioCorrelation = rho
        End Select

End Function

Public Function SbmMultiplier() As Double

'
'-------------------------------------------------------------------------------
'            RETURN THE MULTIPLIER OF THE SENSITIVITIES-BASED METHOD
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the multiplier applied to the result of the sensitivities-based method.
'
' WHY THIS EXISTS
'   The value stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The SBM_MULTIPLIER value of the AGGREGATION table of P_General.
'
' BEHAVIOR
'   Returns the value stored by LoadGeneral.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   0.9 until December 31, 2029 (Article 495s(1) of Delegated Regulation (EU) 2026/1221,
'   on the result of CRR Article 325h(4)); 1 afterwards.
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
    'Return the stored value
        SbmMultiplier = mSbmMult

End Function

Public Function ComSpotTenor() As String

'
'-------------------------------------------------------------------------------
'          RETURN THE TREATMENT OF A COMMODITY SENSITIVITY AT TENOR 0
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the treatment of a commodity delta sensitivity with a tenor of 0 that the run
'   uses: COM_SPOT_CRR or COM_SPOT_MAR.
'
' INPUTS
'   None
'
' RETURNS
'   The COM_SPOT_TENOR value of the SETTINGS table of Control, in upper case; CRR when the
'   key is absent or blank.
'
' ERROR POLICY
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-23
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the stored value
        ComSpotTenor = mComSpotTenor

End Function

Public Function OffshoreCcyMapOn() As Boolean

'
'-------------------------------------------------------------------------------
'            RETURN WHETHER AN OFFSHORE CODE IS READ AS ITS CURRENCY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when the currency rows of CURRENCY_MAP apply: an offshore code, such as
'   CNH, is read as its currency.
'
' INPUTS
'   None
'
' RETURNS
'   The OFFSHORE_CCY_MAP flag of the SETTINGS table of Control; True when the key is
'   absent or blank.
'
' ERROR POLICY
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-23
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the stored value
        OffshoreCcyMapOn = mOffshoreCcyMapOn

End Function

Public Function TreatmentNote() As String

'
'-------------------------------------------------------------------------------
'                     DESCRIBE THE TREATMENTS THE RUN USES
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the line of the log that names the treatments COM_SPOT_TENOR and
'   OFFSHORE_CCY_MAP choose.
'
' INPUTS
'   None
'
' RETURNS
'   "Treatments: COM_SPOT_TENOR CRR, OFFSHORE_CCY_MAP TRUE" with the values of the run.
'
' ERROR POLICY
'   None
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
    Const PROC_NAME             As String = "CORE_Params.TreatmentNote"

    Dim MapFlag                 As String       'TRUE or FALSE, the value of OFFSHORE_CCY_MAP

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Write the flag as the sheet shows it, whatever the language of the host
        MapFlag = "FALSE"
        If mOffshoreCcyMapOn Then MapFlag = "TRUE"
    'Name both treatments
        TreatmentNote = "Treatments: COM_SPOT_TENOR " & mComSpotTenor & ", OFFSHORE_CCY_MAP " & MapFlag

End Function

Public Function MarketRiskMultiplier() As Double

'
'-------------------------------------------------------------------------------
'                RETURN THE MULTIPLIER OF THE TOTAL REQUIREMENT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the multiplier applied to the total own funds requirement.
'
' WHY THIS EXISTS
'   The value stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The MARKET_RISK_MULTIPLIER value of the SETTINGS table of Control.
'
' BEHAVIOR
'   Returns the value stored by LoadSettings.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   1 unless the institution applies the multiplier of Article 495v of Delegated
'   Regulation (EU) 2026/1221, until December 31, 2029. The institution calibrates it
'   every three months outside the workbook (Article 495v(5)).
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
    'Return the stored value
        MarketRiskMultiplier = mMarketRiskMult

End Function

Public Function VegaAlpha() As Double

'
'-------------------------------------------------------------------------------
'                             RETURN THE VEGA ALPHA
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the vega alpha parameter.
'
' WHY THIS EXISTS
'   The value stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The ALPHA value of the VEGA table of P_General.
'
' BEHAVIOR
'   Returns the value stored by LoadGeneral.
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
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the stored value
        VegaAlpha = mVegaAlpha

End Function

Public Function VegaRiskWeight(ByVal rc As String, ByVal bucket As String) As Double

'
'-------------------------------------------------------------------------------
'                         RESOLVE THE VEGA RISK WEIGHT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the vega risk weight of a risk class and bucket.
'
' WHY THIS EXISTS
'   The vega risk weight is a value per risk class, with its own value for some buckets
'   (CRR Article 325ax(2), Table 1).
'
' INPUTS
'   rc
'     Risk class code, one of the RC_* constants
'
'   bucket
'     Bucket label
'
' RETURNS
'   The vega risk weight of the VEGA_RW row.
'
' BEHAVIOR
'   In order:
'     - looks for a VEGA_RW row with the same risk class and bucket
'     - otherwise looks for a row of the risk class whose bucket is "*", which matches
'       every bucket
'     - raises when neither exists
'     - returns the risk weight of the row
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP, with the source "VegaRiskWeight", when no row is
'   found.
'
' DEPENDENCIES
'   ERR_APP (CORE_Util).
'
' NOTES
'   The table holds the weights themselves: 100% for every risk class and 77.78% for
'   equity large cap and indices. A set of rules with a liquidity horizon formula enters
'   the results of its formula.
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
    Const PROC_NAME             As String = "CORE_Params.VegaRiskWeight"

    Dim RowIndex                As Long     'Vega risk weight row being tested
    Dim Weight                  As Double   'Risk weight found
    Dim WeightFound             As Boolean  'True when a row matched

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start without a matching row
        WeightFound = False

'-------------------------------------------------------------------------------
' FIND THE EXACT BUCKET
'-------------------------------------------------------------------------------
    'Look for a row with the same risk class and bucket
        For RowIndex = 1 To mVegaRWCount
            If mVegaRWClass(RowIndex) = rc And mVegaRWBucket(RowIndex) = bucket Then
                Weight = mVegaRWValue(RowIndex)
                WeightFound = True
                Exit For
            End If
        Next RowIndex

'-------------------------------------------------------------------------------
' FIND THE WILDCARD BUCKET
'-------------------------------------------------------------------------------
    'Fall back to the row of the risk class that matches every bucket
        If Not WeightFound Then
            For RowIndex = 1 To mVegaRWCount
                If mVegaRWClass(RowIndex) = rc And mVegaRWBucket(RowIndex) = "*" Then
                    Weight = mVegaRWValue(RowIndex)
                    WeightFound = True
                    Exit For
                End If
            Next RowIndex
        End If

'-------------------------------------------------------------------------------
' VALIDATE ROW
'-------------------------------------------------------------------------------
    'Reject a risk class and bucket without a vega risk weight
        If Not WeightFound Then
            Err.Raise vbObjectError + ERR_APP, "VegaRiskWeight", _
                "No vega risk weight for " & rc & " bucket " & bucket
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the risk weight of the row
        VegaRiskWeight = Weight

End Function

Public Function IsValidGirrTenor(ByVal t As Double) As Boolean

'
'-------------------------------------------------------------------------------
'                           TEST A GIRR VERTEX TENOR
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when a tenor is one of the GIRR vertex tenors.
'
' WHY THIS EXISTS
'   Inputs are checked against the vertex list of the P_General sheet.
'
' INPUTS
'   t
'     Tenor or maturity in years
'
' RETURNS
'   True when t matches a listed vertex, False otherwise.
'
' BEHAVIOR
'   Compares t with each loaded vertex, with a tolerance of 0.000001.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   InNumberList (CORE_Util).
'
' NOTES
'   The list is loaded by LoadGeneral from GIRR_TENORS.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Test the tenor against the loaded vertex list
        IsValidGirrTenor = InNumberList(t, mGirrTenors, mGirrTenorN)

End Function

Public Function IsValidCsrTenor(ByVal t As Double) As Boolean

'
'-------------------------------------------------------------------------------
'                            TEST A CSR VERTEX TENOR
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when a tenor is one of the CSR vertex tenors.
'
' WHY THIS EXISTS
'   Inputs are checked against the vertex list of the P_General sheet.
'
' INPUTS
'   t
'     Tenor or maturity in years
'
' RETURNS
'   True when t matches a listed vertex, False otherwise.
'
' BEHAVIOR
'   Compares t with each loaded vertex, with a tolerance of 0.000001.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   InNumberList (CORE_Util).
'
' NOTES
'   The list is loaded by LoadGeneral from CSR_TENORS.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Test the tenor against the loaded vertex list
        IsValidCsrTenor = InNumberList(t, mCsrTenors, mCsrTenorN)

End Function

Public Function IsValidComTenor(ByVal t As Double) As Boolean

'
'-------------------------------------------------------------------------------
'                         TEST A COMMODITY VERTEX TENOR
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when a tenor is one of the commodity vertex tenors, or 0 under the MAR
'   treatment of COM_SPOT_TENOR.
'
' WHY THIS EXISTS
'   Inputs are checked against the vertex list of the P_General sheet. Under MAR21.13 the
'   vertices start at 0 years, so a spot sensitivity keeps its own vertex even when
'   COM_TENORS, the CRR list, does not have it (#669).
'
' INPUTS
'   t
'     Tenor or maturity in years
'
' RETURNS
'   True when t matches a listed vertex, or is 0 under the MAR treatment; False otherwise.
'
' BEHAVIOR
'   Compares t with each loaded vertex, with a tolerance of 0.000001.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   InNumberList (CORE_Util); COM_SPOT_MAR (CORE_Config).
'
' NOTES
'   The list is loaded by LoadGeneral from COM_TENORS, the treatment by LoadSettings.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-23
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Test the tenor against the loaded vertex list
        IsValidComTenor = InNumberList(t, mComTenors, mComTenorN)
    'Accept the spot vertex under the MAR treatment
        If t = 0# And mComSpotTenor = COM_SPOT_MAR Then IsValidComTenor = True

End Function

Public Function IsValidVegaMaturity(ByVal t As Double) As Boolean

'
'-------------------------------------------------------------------------------
'                          TEST A VEGA VERTEX MATURITY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when a tenor is one of the vega vertex maturities.
'
' WHY THIS EXISTS
'   Inputs are checked against the vertex list of the P_General sheet.
'
' INPUTS
'   t
'     Tenor or maturity in years
'
' RETURNS
'   True when t matches a listed vertex, False otherwise.
'
' BEHAVIOR
'   Compares t with each loaded vertex, with a tolerance of 0.000001.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   InNumberList (CORE_Util).
'
' NOTES
'   The list is loaded by LoadGeneral from VEGA_MATURITIES.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Test the tenor against the loaded vertex list
        IsValidVegaMaturity = InNumberList(t, mVegaMats, mVegaMatN)

End Function

'
'-------------------------------------------------------------------------------
'
'                     BUCKET VALIDATION AND CLASSIFICATION
'
'-------------------------------------------------------------------------------
'

Public Function IsValidBucket(ByVal rc As String, ByVal bucket As String) As Boolean

'
'-------------------------------------------------------------------------------
'                              TEST A BUCKET LABEL
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when a bucket label is valid for a risk class.
'
' WHY THIS EXISTS
'   Each risk class labels its buckets differently, so the check depends on the risk class
'   and on the loaded bucket tables.
'
' INPUTS
'   rc
'     Risk class code, one of the RC_* constants
'
'   bucket
'     Bucket label
'
' RETURNS
'   True for a valid bucket, False otherwise, including any other risk class.
'
' BEHAVIOR
'   By risk class:
'     - GIRR and FX: the label is a currency of CURRENCIES (#532)
'     - CSR: the label is a row of CSR_BUCKETS (a bucket number or a sub-bucket such as
'       10A), or the number of a bucket that has sub-buckets; the delta load then asks for
'       the sub-bucket, because the risk weight depends on it
'     - CSR securitization (non-ACTP): the label is a row of CSR_SEC_NCTP_BUCKETS
'     - CSR securitization (ACTP): the label is a row of CSR_SEC_CTP_BUCKETS
'     - equity: the label is a number from 1 to the highest loaded bucket, and the bucket
'       has a type
'     - commodity: the label is a row of COM_BUCKETS (a bucket number, or a label such as
'       3A)
'     - any other risk class: False
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   IsNumber, KeyIndex, KeyExists (CORE_Util); RC_GIRR, RC_FX, RC_CSR, RC_CSR_SEC,
'   RC_CSR_CTP, RC_EQ, RC_COM (CORE_Config).
'
' NOTES
'   CURRENCIES holds the codes as LoadGeneral reads them, in upper case; the bucket label
'   is in upper case too (BucketLabel).
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-17
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Params.IsValidBucket"

    Dim BucketNumber            As Long 'Numeric value of the bucket label

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start with an invalid bucket
        IsValidBucket = False

'-------------------------------------------------------------------------------
' VALIDATE BUCKET
'-------------------------------------------------------------------------------
    'Validate the label according to the risk class
        Select Case rc
            Case RC_GIRR, RC_FX
                IsValidBucket = KeyExists(mCurrencies, bucket)
            Case RC_CSR_SEC
                IsValidBucket = (KeyIndex(mCsrSecIdx, bucket) > 0)
            Case RC_CSR_CTP
                IsValidBucket = (KeyIndex(mCsrCtpIdx, bucket) > 0)
            Case RC_CSR, RC_EQ, RC_COM
                If rc = RC_CSR Then
                    If KeyIndex(mCsrRWIdx, bucket) > 0 Then
                        IsValidBucket = True
                        Exit Function
                    End If
                End If
                If rc = RC_COM Then
                    IsValidBucket = (KeyIndex(mComIdx, bucket) > 0)
                    Exit Function
                End If
                If Not IsNumber(bucket) Then Exit Function
                BucketNumber = CLng(Val(bucket))
                If BucketNumber < 1 Then Exit Function
                Select Case rc
                    Case RC_CSR
                        If BucketNumber <= mCsrN Then IsValidBucket = (mCsrType(BucketNumber) <> vbNullString)
                    Case RC_EQ
                        If BucketNumber <= mEqN Then IsValidBucket = (mEqType(BucketNumber) <> vbNullString)
                    Case Else
                        'Nothing is done for any other risk class
                End Select
            Case Else
                'Nothing is done for any other risk class
        End Select

End Function

Public Function MappedCurrency(ByVal code As String) As String

'
'-------------------------------------------------------------------------------
'                 RETURN THE CURRENCY A MAPPED CODE STANDS FOR
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the regulatory currency that CURRENCY_MAP gives to a code, while
'   OFFSHORE_CCY_MAP is on.
'
' INPUTS
'   code
'     Code read from a GIRR or FX bucket, in upper case
'
' RETURNS
'   The currency, or vbNullString when the map does not give the code a currency or
'   OFFSHORE_CCY_MAP is off (#669).
'
' ERROR POLICY
'   None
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
    Const PROC_NAME             As String = "CORE_Params.MappedCurrency"

    Dim MapRow                  As Long         'Row of the code in CURRENCY_MAP, 0 when absent

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the currency of the row of the code, if any
        If Not mOffshoreCcyMapOn Then Exit Function
        MapRow = KeyIndex(mMapIdx, code)
        If MapRow > 0 Then MappedCurrency = mMapCcy(MapRow)

End Function

Public Function MappedCommodityBucket(ByVal code As String) As String

'
'-------------------------------------------------------------------------------
'                 RETURN THE COMMODITY BUCKET OF A MAPPED CODE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the commodity bucket that CURRENCY_MAP gives to a code, such as bucket 7 for
'   gold.
'
' INPUTS
'   code
'     Code read from a GIRR or FX bucket, in upper case
'
' RETURNS
'   The bucket label, or vbNullString when the map does not give the code a bucket.
'
' ERROR POLICY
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
    Const PROC_NAME             As String = "CORE_Params.MappedCommodityBucket"

    Dim MapRow                  As Long         'Row of the code in CURRENCY_MAP, 0 when absent

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the bucket of the row of the code, if any
        MapRow = KeyIndex(mMapIdx, code)
        If MapRow > 0 Then MappedCommodityBucket = mMapBucket(MapRow)

End Function

Public Function IsOtherBucket(ByVal rc As String, ByVal bucket As String) As Boolean

'
'-------------------------------------------------------------------------------
'                        TEST FOR AN OTHER SECTOR BUCKET
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when a bucket is the "other sector" bucket of its risk class.
'
' WHY THIS EXISTS
'   Within the other sector bucket, Kb is a simple sum instead of a correlated sum of
'   squares (CRR Articles 325ai(2), 325al(1), 325an(2) and 325aq(5)), so callers need to tell it
'   apart.
'
' INPUTS
'   rc
'     Risk class code, one of the RC_* constants
'
'   bucket
'     Bucket label, a valid bucket of the risk class for CSR, CSR securitization and
'     equity
'
' RETURNS
'   True when the bucket type is OTHER for CSR, CSR securitization (non-ACTP and ACTP)
'   or equity, False otherwise.
'
' BEHAVIOR
'   Looks up the type of the bucket for CSR, CSR securitization and equity and compares
'   it with OTHER; any other risk class returns False.
'
' ERROR POLICY
'   None of its own; a bucket outside the loaded range raises a VBA subscript error.
'
' DEPENDENCIES
'   KeyIndex (CORE_Util); RC_CSR, RC_CSR_SEC, RC_CSR_CTP, RC_EQ (CORE_Config).
'
' NOTES
'   "Other sector" buckets (CSR 18, ACTP 18, equity 11) differ only within the bucket. Across
'   buckets they stay inside the square root, with a gamma of 0% to every other bucket from
'   the parameter tables (CRR Articles 325aj, Table 5, and 325ar(b)) (#458). Bucket 25 of
'   non-ACTP securitizations is added outside it (Article 325ao(2)): IsAddedBucket tells.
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
    'Start with a regular bucket
        IsOtherBucket = False

'-------------------------------------------------------------------------------
' CLASSIFY BUCKET
'-------------------------------------------------------------------------------
    'Compare the bucket type with OTHER for CSR and equity
        Select Case rc
            Case RC_CSR
                IsOtherBucket = (mCsrType(CLng(Val(bucket))) = "OTHER")
            Case RC_CSR_SEC
                IsOtherBucket = (mCsrSecType(KeyIndex(mCsrSecIdx, bucket)) = "OTHER")
            Case RC_CSR_CTP
                IsOtherBucket = (mCsrCtpType(KeyIndex(mCsrCtpIdx, bucket)) = "OTHER")
            Case RC_EQ
                IsOtherBucket = (mEqType(CLng(Val(bucket))) = "OTHER")
            Case Else
                'Nothing is done for any other risk class
        End Select

End Function

Public Function IsAddedBucket(ByVal rc As String, ByVal bucket As String) As Boolean

'
'-------------------------------------------------------------------------------
'                   TEST FOR A BUCKET ADDED OUTSIDE THE ROOT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when the requirement of a bucket is added to the risk class requirement
'   outside the square root of the aggregation across buckets.
'
' WHY THIS EXISTS
'   The requirement of bucket 25 of non-ACTP securitizations is added with no
'   diversification or hedging with any other bucket (CRR Article 325ao(2)), while the
'   other-sector buckets of the other risk classes stay inside the root.
'
' INPUTS
'   rc
'     Risk class code, one of the RC_* constants
'
'   bucket
'     Bucket label, valid for the risk class
'
' RETURNS
'   True for an OTHER bucket of non-ACTP securitizations when OTHER_ADDED is TRUE, False
'   otherwise.
'
' BEHAVIOR
'   Combines IsOtherBucket with the OTHER_ADDED flag of CSR_SEC_NCTP_PARAMS; any other
'   risk class returns False.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   IsOtherBucket; RC_CSR_SEC (CORE_Config).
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
    'Flag an other-sector bucket of non-ACTP securitizations when the flag is on
        IsAddedBucket = False
        If rc = RC_CSR_SEC Then IsAddedBucket = mCsrSecOtherAdded And IsOtherBucket(rc, bucket)

End Function

'
'-------------------------------------------------------------------------------
'
'                              DELTA RISK WEIGHTS
'
'-------------------------------------------------------------------------------
'

Public Function GirrRiskWeight(ByVal ccy As String, ByVal subType As String, ByVal tenor As Double) As Double

'
'-------------------------------------------------------------------------------
'                         RESOLVE THE GIRR RISK WEIGHT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the GIRR delta risk weight of a currency, sub-type and tenor.
'
' WHY THIS EXISTS
'   The weight depends on the sub-type and the tenor, and a divisor applies to the
'   specified currencies and the reporting currency when the discretion is on.
'
' INPUTS
'   ccy
'     Currency code
'
'   subType
'     Risk factor sub-type: INFLATION, XCCY or any other value for a tenor weight
'
'   tenor
'     Tenor in years, used for the tenor weights
'
' RETURNS
'   The risk weight, divided by the specified divisor when the discretion applies.
'
' BEHAVIOR
'   In order:
'     - INFLATION returns the inflation weight and XCCY the cross-currency basis weight
'     - any other sub-type looks up the tenor in the GIRR_RW table, with a tolerance of
'       0.000001, and raises when it is not listed
'     - when the GIRR specified-currency discretion is on and the currency is a specified
'       currency or the reporting currency, divides the weight by the specified divisor
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP, with the source "GirrRiskWeight", when the tenor has
'   no risk weight.
'
' DEPENDENCIES
'   KeyExists (CORE_Util); ERR_APP (CORE_Util).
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
    Const PROC_NAME             As String = "CORE_Params.GirrRiskWeight"

    Dim TenorIndex              As Long     'Risk weight row being tested
    Dim Weight                  As Double   'Risk weight being resolved

'-------------------------------------------------------------------------------
' RESOLVE WEIGHT
'-------------------------------------------------------------------------------
    'Pick the weight of the sub-type, or look the tenor up in the risk weight table
        Select Case subType
            Case "INFLATION"
                Weight = mGirrRWInflation
            Case "XCCY"
                Weight = mGirrRWXccy
            Case Else
                Weight = -1#
                For TenorIndex = 1 To mGirrRWCount
                    If Abs(mGirrRWTenor(TenorIndex) - tenor) < 0.000001 Then
                        Weight = mGirrRWValue(TenorIndex)
                        Exit For
                    End If
                Next TenorIndex
                If Weight < 0# Then
                    Err.Raise vbObjectError + ERR_APP, "GirrRiskWeight", _
                        "No GIRR risk weight for tenor " & tenor
                End If
        End Select

'-------------------------------------------------------------------------------
' APPLY SPECIFIED DIVISOR
'-------------------------------------------------------------------------------
    'The divisor covers the tenor, inflation and cross-currency basis weights (#29)
        If mGirrSpecifiedOn Then
            If KeyExists(mGirrSpecCcy, ccy) Or ccy = mReportingCcy Then Weight = Weight / mGirrSpecDivisor
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the weight
        GirrRiskWeight = Weight

End Function

Public Function CsrRiskWeight(ByVal bucket As String) As Double

'
'-------------------------------------------------------------------------------
'                          RESOLVE THE CSR RISK WEIGHT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the CSR delta risk weight of a bucket or sub-bucket label.
'
' WHY THIS EXISTS
'   The bucket risk weights are loaded from P_CSR and stay private to the module.
'
' INPUTS
'   bucket
'     Bucket or sub-bucket label for which CsrHasRiskWeight is True
'
' RETURNS
'   The risk weight of the label.
'
' BEHAVIOR
'   Returns the weight stored for the row of CSR_BUCKETS with that label.
'
' ERROR POLICY
'   Raises vbObjectError + ERR_APP, with the source "CsrRiskWeight", when no row has the
'   label, for example the number of a bucket that has sub-buckets.
'
' DEPENDENCIES
'   KeyIndex, ERR_APP (CORE_Util).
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
    Const PROC_NAME             As String = "CORE_Params.CsrRiskWeight"

    Dim RowIndex                As Long     'Row of the label in CSR_BUCKETS

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Look the value up by label
        RowIndex = KeyIndex(mCsrRWIdx, bucket)
        If RowIndex = 0 Then
            Err.Raise vbObjectError + ERR_APP, "CsrRiskWeight", "No CSR risk weight for bucket " & bucket
        End If
        CsrRiskWeight = mCsrRowRW(RowIndex)

End Function

Public Function CsrSecRiskWeight(ByVal bucket As String) As Double

'
'-------------------------------------------------------------------------------
'             RESOLVE THE CSR SECURITIZATION (NON-ACTP) RISK WEIGHT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the delta risk weight of a bucket of securitization positions not included
'   in the ACTP.
'
' WHY THIS EXISTS
'   The bucket risk weights are loaded from P_CSR_SEC and stay private to the module.
'
' INPUTS
'   bucket
'     Bucket label, a row of CSR_SEC_NCTP_BUCKETS
'
' RETURNS
'   The weight of the row of the bucket, the same for every tenor (CRR Article
'   325am(1), Table 7).
'
' BEHAVIOR
'   Finds the row of the label and returns its weight.
'
' ERROR POLICY
'   None of its own; a label without a row raises a VBA subscript error, so callers
'   check it with IsValidBucket first.
'
' DEPENDENCIES
'   KeyIndex (CORE_Util).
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
    'Return the weight of the row of the bucket
        CsrSecRiskWeight = mCsrSecRW(KeyIndex(mCsrSecIdx, bucket))

End Function

Public Function CsrCtpRiskWeight(ByVal bucket As String) As Double

'
'-------------------------------------------------------------------------------
'               RESOLVE THE CSR SECURITIZATION (ACTP) RISK WEIGHT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the delta risk weight of a bucket of securitization positions included in
'   the ACTP.
'
' WHY THIS EXISTS
'   The bucket risk weights are loaded from P_CSR_SEC and stay private to the module.
'
' INPUTS
'   bucket
'     Bucket label, a row of CSR_SEC_CTP_BUCKETS
'
' RETURNS
'   The weight of the row of the bucket, the same for every tenor (CRR Article 325ak,
'   Table 6).
'
' BEHAVIOR
'   Finds the row of the label and returns its weight.
'
' ERROR POLICY
'   None of its own; a label without a row raises a VBA subscript error, so callers
'   check it with IsValidBucket first.
'
' DEPENDENCIES
'   KeyIndex (CORE_Util).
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
    'Return the weight of the row of the bucket
        CsrCtpRiskWeight = mCsrCtpRW(KeyIndex(mCsrCtpIdx, bucket))

End Function

Public Function CsrHasRiskWeight(ByVal bucket As String) As Boolean

'
'-------------------------------------------------------------------------------
'                         TEST A CSR RISK WEIGHT LABEL
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when a CSR bucket or sub-bucket label has a delta risk weight of its own.
'
' WHY THIS EXISTS
'   A bucket with one risk weight per credit quality step (CRR Article 325ah, Table 4,
'   bucket 10) is valid for vega and curvature by its number, but its delta rows must name
'   the sub-bucket.
'
' INPUTS
'   bucket
'     Bucket or sub-bucket label
'
' RETURNS
'   True when a row of CSR_BUCKETS has the label, False otherwise.
'
' BEHAVIOR
'   Looks the label up among the loaded rows.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   KeyIndex (CORE_Util).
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
    'Test the label against the loaded rows
        CsrHasRiskWeight = (KeyIndex(mCsrRWIdx, bucket) > 0)

End Function

Public Function CsrBucketOf(ByVal bucket As String) As String

'
'-------------------------------------------------------------------------------
'                         RESOLVE THE CSR BUCKET NUMBER
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the bucket that a CSR bucket or sub-bucket label belongs to.
'
' WHY THIS EXISTS
'   The sub-buckets 10A and 10B differ only in risk weight: their sensitivities are
'   aggregated in bucket 10 (CRR Article 325ah, Table 4).
'
' INPUTS
'   bucket
'     Valid CSR bucket or sub-bucket label
'
' RETURNS
'   The bucket number as a label, such as "10" for "10A" and "4" for "4".
'
' BEHAVIOR
'   Returns the leading bucket number of the label.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   CsrBucketNumber.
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
    'Return the bucket number as a label
        CsrBucketOf = CStr(CsrBucketNumber(bucket))

End Function

Public Function CsrSubBuckets(ByVal bucket As String) As String

'
'-------------------------------------------------------------------------------
'                       LIST THE SUB-BUCKETS OF A BUCKET
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the sub-bucket labels of a CSR bucket, for the Log.
'
' WHY THIS EXISTS
'   A delta row entered with the number of a bucket that has sub-buckets is rejected, and
'   the message names the labels to use.
'
' INPUTS
'   bucket
'     Valid CSR bucket label
'
' RETURNS
'   The sub-bucket labels separated by commas, such as "10A, 10B"; empty when the bucket
'   has none.
'
' BEHAVIOR
'   Returns the labels in the order of CSR_BUCKETS.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   CsrBucketNumber.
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
    Const PROC_NAME             As String = "CORE_Params.CsrSubBuckets"

    Dim BucketNumber            As Long     'Bucket number of the label

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the stored list of the bucket
        CsrSubBuckets = vbNullString
        BucketNumber = CsrBucketNumber(bucket)
        If BucketNumber >= 1 And BucketNumber <= mCsrN Then CsrSubBuckets = mCsrSubLabels(BucketNumber)

End Function

Private Function CsrBucketNumber(ByVal label As String) As Long

'
'-------------------------------------------------------------------------------
'                           PARSE A CSR BUCKET LABEL
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the bucket number of a CSR bucket or sub-bucket label.
'
' WHY THIS EXISTS
'   CSR_BUCKETS labels a bucket by its number, or a sub-bucket by its number followed by
'   letters (10A, 10B).
'
' INPUTS
'   label
'     Upper-case label
'
' RETURNS
'   The leading number when the label is one or more digits followed by zero or more
'   letters A to Z; 0 for any other label.
'
' BEHAVIOR
'   Reads the leading digits, then checks that only letters follow.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   A number of more than nine digits returns 0.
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
    Const PROC_NAME             As String = "CORE_Params.CsrBucketNumber"

    Dim DigitCount              As Long     'Number of leading digits
    Dim CharIndex               As Long     'Character being checked

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Count the leading digits
        CsrBucketNumber = 0
        DigitCount = 0
        Do While DigitCount < Len(label)
            If Not (Mid$(label, DigitCount + 1, 1) Like "#") Then Exit Do
            DigitCount = DigitCount + 1
        Loop
        If DigitCount = 0 Or DigitCount > 9 Then Exit Function
    'Accept only letters after the digits
        For CharIndex = DigitCount + 1 To Len(label)
            If Not (Mid$(label, CharIndex, 1) Like "[A-Z]") Then Exit Function
        Next CharIndex
        CsrBucketNumber = CLng(Left$(label, DigitCount))

End Function

Public Function EqRiskWeight(ByVal bucket As String, ByVal subType As String) As Double

'
'-------------------------------------------------------------------------------
'                        RESOLVE THE EQUITY RISK WEIGHT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the equity delta risk weight of a bucket and sub-type.
'
' WHY THIS EXISTS
'   Equity has a spot and a repo risk weight for each bucket, both loaded from P_EQ.
'
' INPUTS
'   bucket
'     Bucket label, a valid number
'
'   subType
'     Risk factor sub-type: REPO for the repo weight, any other value for the spot weight
'
' RETURNS
'   The repo risk weight for REPO, otherwise the spot risk weight of the bucket.
'
' BEHAVIOR
'   Returns the repo weight when subType is REPO, otherwise the spot weight, by bucket
'   number.
'
' ERROR POLICY
'   None of its own; a bucket outside the loaded range raises a VBA subscript error.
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
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the repo weight for REPO, the spot weight otherwise
        If subType = "REPO" Then
            EqRiskWeight = mEqRWRepo(CLng(Val(bucket)))
        Else
            EqRiskWeight = mEqRWSpot(CLng(Val(bucket)))
        End If

End Function

Public Function ComRiskWeight(ByVal bucket As String) As Double

'
'-------------------------------------------------------------------------------
'                       RESOLVE THE COMMODITY RISK WEIGHT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the commodity delta risk weight of a bucket.
'
' WHY THIS EXISTS
'   The bucket risk weights are loaded from P_COM and stay private to the module.
'
' INPUTS
'   bucket
'     Bucket label, a row of COM_BUCKETS
'
' RETURNS
'   The risk weight of the bucket.
'
' BEHAVIOR
'   Returns the weight stored for the row of the bucket.
'
' ERROR POLICY
'   None of its own; a bucket without a row raises a VBA subscript error.
'
' DEPENDENCIES
'   ComRow.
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
    'Look the value up by the row of the bucket
        ComRiskWeight = mComRW(ComRow(bucket))

End Function

Public Function FxRiskWeight(ByVal ccy As String) As Double

'
'-------------------------------------------------------------------------------
'                          RESOLVE THE FX RISK WEIGHT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the FX delta risk weight of a currency.
'
' WHY THIS EXISTS
'   A currency pair can have a risk weight of its own, and the weight is divided for a
'   specified currency pair when the switch is on.
'
' INPUTS
'   ccy
'     Currency code, paired with the reporting currency
'
' RETURNS
'   The FX risk weight of the pair of ccy and the reporting currency.
'
' BEHAVIOR
'   In order:
'     - a pair listed in FX_RW_PAIRS takes its own risk weight, or RW divided by its
'       divisor, and is not divided again
'     - any other pair starts from RW; when the specified-pair switch is on and the pair
'       is specified, the weight is divided by the specified divisor
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   IsSpecifiedFxPair; KeyIndex (CORE_Util).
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
    Const PROC_NAME             As String = "CORE_Params.FxRiskWeight"

    Dim Weight                  As Double   'Risk weight being resolved
    Dim PairRow                 As Long     'Row of the pair in FX_RW_PAIRS, 0 when it has none

'-------------------------------------------------------------------------------
' RESOLVE WEIGHT
'-------------------------------------------------------------------------------
    'Start from the FX risk weight
        Weight = mFxRW
    'Look the pair with the reporting currency up among the pairs with a risk weight of their own
        PairRow = 0
        If mFxPairN > 0 Then PairRow = KeyIndex(mFxPairIdx, ccy & "/" & mReportingCcy)
    'Take the weight of the pair; otherwise divide the weight when the pair is a specified pair
        If PairRow > 0 Then
            If mFxPairIsRW(PairRow) Then
                Weight = mFxPairValue(PairRow)
            Else
                Weight = mFxRW / mFxPairValue(PairRow)
            End If
        ElseIf mFxSpecifiedOn Then
            If IsSpecifiedFxPair(ccy, mReportingCcy) Then Weight = Weight / mFxSpecDivisor
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the weight
        FxRiskWeight = Weight

End Function

Private Function IsSpecifiedFxPair(ByVal ccyA As String, ByVal ccyB As String) As Boolean

'
'-------------------------------------------------------------------------------
'                         TEST FOR A SPECIFIED FX PAIR
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when a currency pair is a specified pair: it is listed in either
'   direction or, when first-order crosses count, both currencies are paired with USD.
'
' INPUTS
'   ccyA
'     First currency code
'
'   ccyB
'     Second currency code
'
' RETURNS
'   True when the pair is specified.
'
' NOTES
'   A pair is specified when it is listed. With FIRST_ORDER_CROSSES on, a first-order
'   cross of two currencies that are each listed against USD is specified too (MAR21.88,
'   fn 23); the CRR lists every pair (Article 325av(4)), so the parameter is off.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-12
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' TEST
'-------------------------------------------------------------------------------
    'A listed pair is specified in either direction; a first-order cross only when crosses count
        If KeyExists(mFxSpecPairs, ccyA & "/" & ccyB) Or KeyExists(mFxSpecPairs, ccyB & "/" & ccyA) Then
            IsSpecifiedFxPair = True
        ElseIf mFxCrossesOn Then
            IsSpecifiedFxPair = IsUsdPaired(ccyA) And IsUsdPaired(ccyB)
        Else
            IsSpecifiedFxPair = False
        End If

End Function

Private Function IsUsdPaired(ByVal ccy As String) As Boolean

'
'-------------------------------------------------------------------------------
'                      TEST FOR A CURRENCY PAIRED WITH USD
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when a currency is USD or is listed against USD in either direction.
'
' INPUTS
'   ccy
'     Currency code
'
' RETURNS
'   True when ccy is USD or USD/ccy or ccy/USD is a specified pair.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' TEST
'-------------------------------------------------------------------------------
    'Test for USD itself, then for the pair in either direction
        IsUsdPaired = (ccy = "USD") Or KeyExists(mFxSpecPairs, "USD/" & ccy) Or KeyExists(mFxSpecPairs, ccy & "/USD")

End Function

'
'-------------------------------------------------------------------------------
'
'                       DELTA CORRELATION BUILDING BLOCKS
'
'-------------------------------------------------------------------------------
'

Public Function GirrTenorCorrelation(ByVal ta As Double, ByVal tb As Double) As Double

'
'-------------------------------------------------------------------------------
'                      RESOLVE THE GIRR TENOR CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the medium-scenario correlation between two GIRR tenors.
'
' WHY THIS EXISTS
'   The tenor correlation decays with the distance between the tenors, down to a floor.
'
' INPUTS
'   ta
'     First tenor in years
'
'   tb
'     Second tenor in years
'
' RETURNS
'   1 for equal tenors, otherwise the correlation, not below the floor.
'
' BEHAVIOR
'   Returns:
'     - 1 when the tenors differ by less than 0.000001
'     - otherwise max(exp(-theta * |ta - tb| / min(ta, tb)), floor), with theta and the
'       floor read from GIRR_PARAMS
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   MaxD, MinD (CORE_Util).
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return 1 for equal tenors, otherwise the decayed correlation with its floor
        If Abs(ta - tb) < 0.000001 Then
            GirrTenorCorrelation = 1#
        Else
            GirrTenorCorrelation = MaxD(Exp(-mGirrTheta * Abs(ta - tb) / MinD(ta, tb)), mGirrRhoFloor)
        End If

End Function

Public Function GirrRhoDiffCurve() As Double

'
'-------------------------------------------------------------------------------
'                  RETURN THE GIRR DIFFERENT-CURVE CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the GIRR correlation between different curves.
'
' WHY THIS EXISTS
'   The value stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The RHO_DIFF_CURVE value of GIRR_PARAMS.
'
' BEHAVIOR
'   Returns the value stored by LoadGirr.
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
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the stored value
        GirrRhoDiffCurve = mGirrRhoDiffCurve

End Function

Public Function GirrRhoInflation() As Double

'
'-------------------------------------------------------------------------------
'                     RETURN THE GIRR INFLATION CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the GIRR correlation of the inflation risk factor.
'
' WHY THIS EXISTS
'   The value stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The RHO_INFLATION value of GIRR_PARAMS.
'
' BEHAVIOR
'   Returns the value stored by LoadGirr.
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
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the stored value
        GirrRhoInflation = mGirrRhoInflation

End Function

Public Function GirrRhoXccy() As Double

'
'-------------------------------------------------------------------------------
'                  RETURN THE GIRR CROSS-CURRENCY CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the GIRR correlation of the cross-currency basis risk factor.
'
' WHY THIS EXISTS
'   The value stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The RHO_XCCY value of GIRR_PARAMS.
'
' BEHAVIOR
'   Returns the value stored by LoadGirr.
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
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the stored value
        GirrRhoXccy = mGirrRhoXccy

End Function

Public Function GirrInflationPerCurrency() As Boolean

'
'-------------------------------------------------------------------------------
'                  TEST FOR ONE INFLATION FACTOR PER CURRENCY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when the inflation of a currency is a single GIRR risk factor.
'
' WHY THIS EXISTS
'   The loaders of the sensitivities net the inflation rows of a currency, whatever their
'   curve, when the parameters say so.
'
' INPUTS
'   None
'
' RETURNS
'   True when INFLATION_RISK_FACTOR of GIRR_PARAMS is CURRENCY, False when it is CURVE.
'
' BEHAVIOR
'   Returns the value stored by LoadGirr.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   CURRENCY is the value of CRR Article 325l(5).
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
    'Return the stored value
        GirrInflationPerCurrency = mGirrInflPerCcy

End Function

Public Function GirrXccyBaseAdmitted(ByVal baseCcy As String) As Boolean

'
'-------------------------------------------------------------------------------
'                   TEST FOR AN ADMITTED CROSS-CURRENCY BASIS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when a GIRR cross-currency basis risk factor may be a basis over the
'   given currency.
'
' WHY THIS EXISTS
'   The loaders of the sensitivities reject a cross-currency basis row whose basis is not
'   one of the admitted bases.
'
' INPUTS
'   baseCcy
'     Currency the basis is over, as the row names it in its qualifier
'
' RETURNS
'   True when GIRR_XCCY_BASES has no rows or lists the currency.
'
' BEHAVIOR
'   Answers from the bases stored by LoadGirr.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   KeyExists (CORE_Util).
'
' NOTES
'   CRR Article 325l(6) admits the basis over the euro and the basis over the US dollar.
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
    'Admit every basis when no basis is listed, otherwise only a listed one
        If mGirrXccyBases.Count = 0 Then
            GirrXccyBaseAdmitted = True
        Else
            GirrXccyBaseAdmitted = KeyExists(mGirrXccyBases, baseCcy)
        End If

End Function

Public Function GirrXccyBases() As String

'
'-------------------------------------------------------------------------------
'                   RETURN THE ADMITTED CROSS-CURRENCY BASES
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the admitted cross-currency bases as text.
'
' WHY THIS EXISTS
'   The log names the admitted bases when it rejects a row.
'
' INPUTS
'   None
'
' RETURNS
'   The currencies of GIRR_XCCY_BASES in table order, separated by a comma and a space.
'
' BEHAVIOR
'   Returns the text stored by LoadGirr.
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
    'Return the stored value
        GirrXccyBases = mGirrXccyBaseList

End Function

Public Function CsrNameCorrelation(ByVal bucket As String) As Double

'
'-------------------------------------------------------------------------------
'                       RESOLVE THE CSR NAME CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the CSR correlation between two names of one bucket.
'
' WHY THIS EXISTS
'   Index buckets use their own name correlation.
'
' INPUTS
'   bucket
'     Bucket label, a valid number
'
' RETURNS
'   The index name correlation for an INDEX bucket, otherwise the name correlation.
'
' BEHAVIOR
'   Looks up the type of the bucket: INDEX returns RHO_NAME_INDEX, any other type returns
'   RHO_NAME.
'
' ERROR POLICY
'   None of its own; a bucket outside the loaded range raises a VBA subscript error.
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
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the index correlation for an index bucket, the name correlation otherwise
        If mCsrType(CLng(Val(bucket))) = "INDEX" Then
            CsrNameCorrelation = mCsrRhoNameIndex
        Else
            CsrNameCorrelation = mCsrRhoName
        End If

End Function

Public Function CsrRhoTenor() As Double

'
'-------------------------------------------------------------------------------
'                       RETURN THE CSR TENOR CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the CSR correlation between tenors.
'
' WHY THIS EXISTS
'   The value stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The RHO_TENOR value of CSR_PARAMS.
'
' BEHAVIOR
'   Returns the value stored by LoadCsr.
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
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the stored value
        CsrRhoTenor = mCsrRhoTenor

End Function

Public Function CsrRhoBasis() As Double

'
'-------------------------------------------------------------------------------
'                       RETURN THE CSR BASIS CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the CSR correlation between bases.
'
' WHY THIS EXISTS
'   The value stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The RHO_BASIS value of CSR_PARAMS.
'
' BEHAVIOR
'   Returns the value stored by LoadCsr.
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
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the stored value
        CsrRhoBasis = mCsrRhoBasis

End Function

Public Function CsrSecRhoTranche() As Double

'
'-------------------------------------------------------------------------------
'               RETURN THE CSR SECURITIZATION TRANCHE CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the correlation between two different tranches of a non-ACTP bucket.
'
' WHY THIS EXISTS
'   The value stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The RHO_TRANCHE value of CSR_SEC_NCTP_PARAMS.
'
' BEHAVIOR
'   Returns the value stored by LoadCsrSec.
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
    'Return the stored value
        CsrSecRhoTranche = mCsrSecRhoTranche

End Function

Public Function CsrSecRhoTenor() As Double

'
'-------------------------------------------------------------------------------
'                RETURN THE CSR SECURITIZATION TENOR CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the non-ACTP securitization correlation between tenors.
'
' WHY THIS EXISTS
'   The value stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The RHO_TENOR value of CSR_SEC_NCTP_PARAMS.
'
' BEHAVIOR
'   Returns the value stored by LoadCsrSec.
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
    'Return the stored value
        CsrSecRhoTenor = mCsrSecRhoTenor

End Function

Public Function CsrSecRhoBasis() As Double

'
'-------------------------------------------------------------------------------
'                RETURN THE CSR SECURITIZATION BASIS CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the non-ACTP securitization correlation between two different curves.
'
' WHY THIS EXISTS
'   The value stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The RHO_BASIS value of CSR_SEC_NCTP_PARAMS.
'
' BEHAVIOR
'   Returns the value stored by LoadCsrSec.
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
    'Return the stored value
        CsrSecRhoBasis = mCsrSecRhoBasis

End Function

Public Function CsrCtpRhoName() As Double

'
'-------------------------------------------------------------------------------
'             RETURN THE CSR SECURITIZATION (ACTP) NAME CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the correlation between two different names of an ACTP bucket.
'
' WHY THIS EXISTS
'   The value stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The RHO_NAME value of CSR_SEC_CTP_PARAMS.
'
' BEHAVIOR
'   Returns the value stored by LoadCsrCtp.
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
    'Return the stored value
        CsrCtpRhoName = mCsrCtpRhoName

End Function

Public Function CsrCtpRhoTenor() As Double

'
'-------------------------------------------------------------------------------
'            RETURN THE CSR SECURITIZATION (ACTP) TENOR CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the ACTP correlation between tenors.
'
' WHY THIS EXISTS
'   The value stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The RHO_TENOR value of CSR_SEC_CTP_PARAMS.
'
' BEHAVIOR
'   Returns the value stored by LoadCsrCtp.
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
    'Return the stored value
        CsrCtpRhoTenor = mCsrCtpRhoTenor

End Function

Public Function CsrCtpRhoBasis() As Double

'
'-------------------------------------------------------------------------------
'            RETURN THE CSR SECURITIZATION (ACTP) BASIS CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the ACTP correlation between two different curves (bond and CDS).
'
' WHY THIS EXISTS
'   The value stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The RHO_BASIS value of CSR_SEC_CTP_PARAMS (CRR Article 325al(1)).
'
' BEHAVIOR
'   Returns the value stored by LoadCsrCtp.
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
    'Return the stored value
        CsrCtpRhoBasis = mCsrCtpRhoBasis

End Function

Public Function EqNameCorrelation(ByVal bucket As String) As Double

'
'-------------------------------------------------------------------------------
'                      RESOLVE THE EQUITY NAME CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the equity correlation between two names of one bucket.
'
' WHY THIS EXISTS
'   The bucket name correlations are loaded from P_EQ and stay private to the module.
'
' INPUTS
'   bucket
'     Bucket label, a valid number
'
' RETURNS
'   The name correlation of the bucket.
'
' BEHAVIOR
'   Returns the value stored for the bucket number.
'
' ERROR POLICY
'   None of its own; a bucket outside the loaded range raises a VBA subscript error.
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
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Look the value up by bucket number
        EqNameCorrelation = mEqRhoName(CLng(Val(bucket)))

End Function

Public Function EqRhoSpotRepo() As Double

'
'-------------------------------------------------------------------------------
'                    RETURN THE EQUITY SPOT-REPO CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the equity correlation between the spot and repo risk factors.
'
' WHY THIS EXISTS
'   The value stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The RHO_SPOT_REPO value of EQ_PARAMS.
'
' BEHAVIOR
'   Returns the value stored by LoadEquity.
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
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the stored value
        EqRhoSpotRepo = mEqRhoSpotRepo

End Function

Public Function ComCommodityCorrelation(ByVal bucket As String) As Double

'
'-------------------------------------------------------------------------------
'                       RESOLVE THE COMMODITY CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the commodity correlation between two commodities of one bucket.
'
' WHY THIS EXISTS
'   The bucket correlations are loaded from P_COM and stay private to the module.
'
' INPUTS
'   bucket
'     Bucket label, a row of COM_BUCKETS
'
' RETURNS
'   The commodity correlation of the bucket.
'
' BEHAVIOR
'   Returns the value stored for the row of the bucket.
'
' ERROR POLICY
'   None of its own; a bucket without a row raises a VBA subscript error.
'
' DEPENDENCIES
'   ComRow.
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
    'Look the value up by the row of the bucket
        ComCommodityCorrelation = mComRhoCty(ComRow(bucket))

End Function

Public Function ComRhoTenor(ByVal bucket As String) As Double

'
'-------------------------------------------------------------------------------
'                    RETURN THE COMMODITY TENOR CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the commodity correlation between two tenors in a bucket.
'
' WHY THIS EXISTS
'   The tenor correlation is one value divided by a divisor of the bucket: Delegated
'   Regulation (EU) 2026/1221, Article 495r, divides it by 99.1% for EU ETS carbon
'   trading until December 31, 2029.
'
' INPUTS
'   bucket
'     Bucket label, a row of COM_BUCKETS
'
' RETURNS
'   The RHO_TENOR value of COM_PARAMS divided by the RHO_TENOR_DIVISOR of the bucket.
'
' BEHAVIOR
'   Divides the value stored by LoadCommodity by the divisor of the row of the bucket.
'
' ERROR POLICY
'   None of its own; a bucket without a row raises a VBA subscript error.
'
' DEPENDENCIES
'   ComRow.
'
' NOTES
'   LoadCommodity rejects a divisor that is not positive.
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
    'Divide the tenor correlation by the divisor of the bucket
        ComRhoTenor = mComRhoTenor / mComTenorDiv(ComRow(bucket))

End Function

Public Function ComSpotVertex() As Double

'
'-------------------------------------------------------------------------------
'               RETURN THE VERTEX OF A COMMODITY SPOT SENSITIVITY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the vertex that takes a commodity delta sensitivity with a tenor of 0.
'
' WHY THIS EXISTS
'   CRR Article 325p(2) has no 0-year vertex, so a spot sensitivity needs a vertex; the
'   choice is a parameter (decision O6 of docs/crr3-differences.md). MAR21.13 has one, and
'   COM_SPOT_TENOR chooses between the two treatments (#669).
'
' INPUTS
'   None
'
' RETURNS
'   The SPOT_VERTEX value of COM_PARAMS under the CRR treatment, 0 under the MAR one; 0
'   leaves a spot sensitivity at a tenor of 0.
'
' BEHAVIOR
'   Returns 0 when COM_SPOT_TENOR is MAR, otherwise the value stored by LoadCommodity.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   LoadCommodity accepts 0 or a vertex of COM_TENORS. SPOT_VERTEX stays the vertex of the
'   CRR treatment whatever COM_SPOT_TENOR says.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-23
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the stored value
        If mComSpotTenor = COM_SPOT_MAR Then
            ComSpotVertex = 0#
        Else
            ComSpotVertex = mComSpotVertex
        End If

End Function

Private Function ComRow(ByVal bucket As String) As Long

'
'-------------------------------------------------------------------------------
'                      FIND THE ROW OF A COMMODITY BUCKET
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the row of a commodity bucket in COM_BUCKETS.
'
' WHY THIS EXISTS
'   The buckets are keyed by label (3A, 3B), and the correlation of every pair of risk
'   factors of a bucket asks for the same row.
'
' INPUTS
'   bucket
'     Bucket label
'
' RETURNS
'   The row of the bucket, 0 when it has none.
'
' BEHAVIOR
'   Looks the label up in the index of COM_BUCKETS and keeps the answer; a call with the
'   same label as the previous one returns the kept row.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   KeyIndex (CORE_Util).
'
' NOTES
'   LoadCommodity clears the kept answer.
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
    'Look the label up unless it is the label of the previous call
        If mComLastRow = 0 Or bucket <> mComLastLabel Then
            mComLastRow = KeyIndex(mComIdx, bucket)
            mComLastLabel = bucket
        End If
    'Return the row
        ComRow = mComLastRow

End Function

Public Function ComRhoBasis() As Double

'
'-------------------------------------------------------------------------------
'                    RETURN THE COMMODITY BASIS CORRELATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the commodity correlation between bases.
'
' WHY THIS EXISTS
'   The value stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The RHO_BASIS value of COM_PARAMS.
'
' BEHAVIOR
'   Returns the value stored by LoadCommodity.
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
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the stored value
        ComRhoBasis = mComRhoBasis

End Function

'
'-------------------------------------------------------------------------------
'
'                           CROSS-BUCKET CORRELATIONS
'
'-------------------------------------------------------------------------------
'

Public Function BucketGamma(ByVal rc As String, ByVal b As String, ByVal c As String) As Double

'
'-------------------------------------------------------------------------------
'                        RESOLVE THE CROSS-BUCKET GAMMA
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the medium-scenario correlation (gamma) between two buckets of a risk class.
'
' WHY THIS EXISTS
'   Each risk class stores its cross-bucket correlations differently: a single value, or a
'   matrix by bucket.
'
' INPUTS
'   rc
'     Risk class code, one of the RC_* constants
'
'   b
'     First bucket label
'
'   c
'     Second bucket label
'
' RETURNS
'   The gamma of the two buckets, 0 for any other risk class.
'
' BEHAVIOR
'   By risk class:
'     - GIRR: the gamma of the two currencies in GIRR_GAMMA_PAIRS when the pair is listed,
'       otherwise the single gamma of the class
'     - FX: the single gamma of the class
'     - CSR: the sector matrix value of the two buckets' sector groups, times the rating
'       matrix value of their rating groups (CRR Article 325aj, CSR_GAMMA_RATING)
'     - CSR securitization (non-ACTP): the single gamma of the class (Article 325ao(1))
'     - CSR securitization (ACTP): the sector matrix value of the two buckets' sector
'       groups (CSR_GAMMA_SECTOR), times the CSR_SEC_CTP_GAMMA_RATING value of their
'       rating groups (Article 325al(2), which takes Article 325aj)
'     - equity: the matrix value of the two bucket numbers
'     - commodity: the matrix value of the rows of the two buckets in COM_GAMMA
'     - any other risk class: 0
'
' ERROR POLICY
'   None of its own; a bucket outside the loaded range raises a VBA subscript error.
'
' DEPENDENCIES
'   KeyIndex (CORE_Util); RC_GIRR, RC_FX, RC_CSR, RC_CSR_SEC, RC_CSR_CTP, RC_EQ, RC_COM
'   (CORE_Config).
'
' NOTES
'   The rating matrix carries the reading of Article 325aj, points (a) to (d), including
'   the decision O3 of docs/crr3-differences.md: 50% between the index buckets 19 and 20,
'   and between bucket 1 and each index bucket.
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
    Const PROC_NAME             As String = "CORE_Params.BucketGamma"

    Dim IndexB                  As Long     'Bucket number of the first bucket, or row of a GIRR currency pair
    Dim IndexC                  As Long     'Bucket number of the second bucket

'-------------------------------------------------------------------------------
' RESOLVE GAMMA
'-------------------------------------------------------------------------------
    'Resolve the gamma according to the risk class
        Select Case rc
            Case RC_GIRR
                BucketGamma = mGirrGamma
                If mGirrGammaPairN > 0 Then
                    IndexB = KeyIndex(mGirrGammaPairIdx, b & "|" & c)
                    If IndexB > 0 Then BucketGamma = mGirrGammaPair(IndexB)
                End If
            Case RC_FX
                BucketGamma = mFxGamma
            Case RC_CSR_SEC
                BucketGamma = mCsrSecGamma
            Case RC_CSR_CTP
                IndexB = KeyIndex(mCsrCtpIdx, b)
                IndexC = KeyIndex(mCsrCtpIdx, c)
                BucketGamma = mCsrCtpRatingGamma(KeyIndex(mCsrCtpRatingIdx, mCsrCtpRating(IndexB)), _
                    KeyIndex(mCsrCtpRatingIdx, mCsrCtpRating(IndexC))) * _
                    mCsrSector(KeyIndex(mCsrGroupIdx, mCsrCtpGroup(IndexB)), _
                    KeyIndex(mCsrGroupIdx, mCsrCtpGroup(IndexC)))
            Case RC_CSR
                IndexB = CLng(Val(b))
                IndexC = CLng(Val(c))
                BucketGamma = mCsrRatingGamma(KeyIndex(mCsrRatingIdx, mCsrRating(IndexB)), _
                    KeyIndex(mCsrRatingIdx, mCsrRating(IndexC))) * _
                    mCsrSector(KeyIndex(mCsrGroupIdx, mCsrGroup(IndexB)), _
                    KeyIndex(mCsrGroupIdx, mCsrGroup(IndexC)))
            Case RC_EQ
                BucketGamma = mEqGamma(CLng(Val(b)), CLng(Val(c)))
            Case RC_COM
                BucketGamma = mComGamma(mComGammaRow(KeyIndex(mComIdx, b)), mComGammaRow(KeyIndex(mComIdx, c)))
            Case Else
                BucketGamma = 0#
        End Select

End Function

'
'-------------------------------------------------------------------------------
'
'                            DRC AND RRAO ACCESSORS
'
'-------------------------------------------------------------------------------
'

Public Function DrcRiskWeight(ByVal quality As String, ByRef found As Boolean) As Double

'
'-------------------------------------------------------------------------------
'                          RESOLVE THE DRC RISK WEIGHT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the DRC risk weight of a credit quality.
'
' WHY THIS EXISTS
'   The risk weight is stored by credit quality and the caller needs to know whether the
'   quality is listed.
'
' INPUTS
'   quality
'     Credit quality
'
'   found
'     Set to True when the quality is listed, False otherwise
'
' RETURNS
'   The risk weight of the credit quality, 0 when it is not listed.
'
' BEHAVIOR
'   Sets found, then returns the risk weight stored under the upper-case quality, or 0
'   when it is not listed.
'
' ERROR POLICY
'   None. A collection that is not loaded counts as an unlisted key.
'
' DEPENDENCIES
'   KeyExists (CORE_Util).
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RESOLVE VALUE
'-------------------------------------------------------------------------------
    'Report whether the quality is listed
        found = KeyExists(mDrcRW, quality)
    'Return the value when it is listed, 0 otherwise
        If found Then
            DrcRiskWeight = CDbl(mDrcRW.Item(UCase$(quality)))
        Else
            DrcRiskWeight = 0#
        End If

End Function

Public Function DrcLGD(ByVal seniority As String, ByRef found As Boolean) As Double

'
'-------------------------------------------------------------------------------
'                      RESOLVE THE DRC LOSS GIVEN DEFAULT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the DRC loss given default of a seniority.
'
' WHY THIS EXISTS
'   The loss given default is stored by seniority and the caller needs to know whether the
'   seniority is listed.
'
' INPUTS
'   seniority
'     Seniority
'
'   found
'     Set to True when the seniority is listed, False otherwise
'
' RETURNS
'   The loss given default of the seniority, 0 when it is not listed.
'
' BEHAVIOR
'   Sets found, then returns the loss given default stored under the upper-case seniority,
'   or 0 when it is not listed.
'
' ERROR POLICY
'   None. A collection that is not loaded counts as an unlisted key.
'
' DEPENDENCIES
'   KeyExists (CORE_Util).
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RESOLVE VALUE
'-------------------------------------------------------------------------------
    'Report whether the seniority is listed
        found = KeyExists(mDrcLGD, seniority)
    'Return the value when it is listed, 0 otherwise
        If found Then
            DrcLGD = CDbl(mDrcLGD.Item(UCase$(seniority)))
        Else
            DrcLGD = 0#
        End If

End Function

Public Function DrcSeniorityRank(ByVal seniority As String) As Long

'
'-------------------------------------------------------------------------------
'                          RESOLVE THE SENIORITY RANK
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the DRC rank of a seniority.
'
' WHY THIS EXISTS
'   The ranks are loaded from DRC_SENIORITY and stay private to the module.
'
' INPUTS
'   seniority
'     Seniority
'
' RETURNS
'   The rank of the seniority, 0 when it is not listed.
'
' BEHAVIOR
'   Looks the seniority up in the rank collection.
'
' ERROR POLICY
'   None. A collection that is not loaded counts as an unlisted key.
'
' DEPENDENCIES
'   KeyIndex (CORE_Util).
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Look the rank up by seniority
        DrcSeniorityRank = KeyIndex(mDrcRank, seniority)

End Function

Public Function DrcMaxRank() As Long

'
'-------------------------------------------------------------------------------
'                      RESOLVE THE HIGHEST SENIORITY RANK
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the highest DRC seniority rank.
'
' WHY THIS EXISTS
'   Callers size their rank arrays by the highest rank.
'
' INPUTS
'   None
'
' RETURNS
'   The highest rank, 0 when no seniority is loaded.
'
' BEHAVIOR
'   Scans the rank collection and keeps the largest value.
'
' ERROR POLICY
'   None of its own; before LoadAllParameters the collection is not set and the call
'   fails.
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
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "CORE_Params.DrcMaxRank"

    Dim RankIndex               As Long 'Collection item being read
    Dim MaxRank                 As Long 'Highest rank found

'-------------------------------------------------------------------------------
' SCAN RANKS
'-------------------------------------------------------------------------------
    'Start at 0 and keep the largest rank in the collection
        MaxRank = 0
        For RankIndex = 1 To mDrcRank.Count
            If CLng(mDrcRank.Item(RankIndex)) > MaxRank Then MaxRank = CLng(mDrcRank.Item(RankIndex))
        Next RankIndex

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the highest rank
        DrcMaxRank = MaxRank

End Function

Public Function IsValidDrcBucket(ByVal bucket As String) As Boolean

'
'-------------------------------------------------------------------------------
'                               TEST A DRC BUCKET
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when a bucket name is a loaded DRC bucket.
'
' WHY THIS EXISTS
'   The buckets are loaded from DRC_BUCKETS and stay private to the module.
'
' INPUTS
'   bucket
'     Bucket name
'
' RETURNS
'   True when the bucket is listed, False otherwise.
'
' BEHAVIOR
'   Looks the bucket up in the bucket collection.
'
' ERROR POLICY
'   None. A collection that is not loaded counts as an unlisted key.
'
' DEPENDENCIES
'   KeyExists (CORE_Util).
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Look the bucket up by name
        IsValidDrcBucket = KeyExists(mDrcBuckets, bucket)

End Function

Public Function DrcBucketCount() As Long

'
'-------------------------------------------------------------------------------
'                             COUNT THE DRC BUCKETS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of loaded DRC buckets.
'
' WHY THIS EXISTS
'   Callers size their bucket arrays by the bucket count.
'
' INPUTS
'   None
'
' RETURNS
'   The number of buckets of DRC_BUCKETS.
'
' BEHAVIOR
'   Returns the item count of the bucket collection.
'
' ERROR POLICY
'   None of its own; before LoadAllParameters the collection is not set and the call
'   fails.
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
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the number of buckets
        DrcBucketCount = mDrcBuckets.Count

End Function

Public Function DrcBucketIndex(ByVal bucket As String) As Long

'
'-------------------------------------------------------------------------------
'                         RESOLVE THE DRC BUCKET INDEX
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the position of a DRC bucket in the bucket table.
'
' WHY THIS EXISTS
'   The position is the index of the bucket in the bucket arrays of the DRC engine.
'
' INPUTS
'   bucket
'     Bucket name
'
' RETURNS
'   The position from 1, 0 when the bucket is not listed.
'
' BEHAVIOR
'   Looks the bucket up in the bucket collection.
'
' ERROR POLICY
'   None. A collection that is not loaded counts as an unlisted key.
'
' DEPENDENCIES
'   KeyIndex (CORE_Util).
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Look the position up by bucket name
        DrcBucketIndex = KeyIndex(mDrcBuckets, bucket)

End Function

Public Function DrcBucketName(ByVal i As Long) As String

'
'-------------------------------------------------------------------------------
'                          RESOLVE THE DRC BUCKET NAME
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the name of a DRC bucket from its position.
'
' WHY THIS EXISTS
'   It is the inverse of DrcBucketIndex.
'
' INPUTS
'   i
'     Position of the bucket in the bucket table, from 1
'
' RETURNS
'   The bucket name.
'
' BEHAVIOR
'   Returns the name stored at the position.
'
' ERROR POLICY
'   None of its own; a position outside the loaded table raises a VBA subscript error.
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
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the name at the position
        DrcBucketName = mDrcBucketNames(i)

End Function

Public Function DrcMinMaturity() As Double

'
'-------------------------------------------------------------------------------
'                        RETURN THE DRC MINIMUM MATURITY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the minimum maturity of the DRC maturity scaling.
'
' WHY THIS EXISTS
'   The value stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The MIN_MATURITY value of DRC_PARAMS.
'
' BEHAVIOR
'   Returns the value stored by LoadDrc.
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
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the stored value
        DrcMinMaturity = mDrcMinMat

End Function

Public Function DrcEquityAnyMaturity() As Boolean

'
'-------------------------------------------------------------------------------
'                REPORT WHETHER A CASH EQUITY TAKES ANY MATURITY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when a cash equity position of the DRC may take any maturity.
'
' WHY THIS EXISTS
'   The value stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The EQUITY_ANY_MATURITY value of DRC_PARAMS.
'
' BEHAVIOR
'   Returns the value stored by LoadDrc.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   FALSE is CRR Article 325x(4): three months or one year. TRUE lets a cash equity that
'   hedges a derivative take the maturity of that derivative, the discretion of Article
'   495q(a) of Delegated Regulation (EU) 2026/1221, until December 31, 2029.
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
    'Return the stored value
        DrcEquityAnyMaturity = mDrcEquityAnyMat

End Function

Public Function DrcMaxMaturity() As Double

'
'-------------------------------------------------------------------------------
'                        RETURN THE DRC MAXIMUM MATURITY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the maximum maturity of the DRC maturity scaling.
'
' WHY THIS EXISTS
'   The value stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The MAX_MATURITY value of DRC_PARAMS.
'
' BEHAVIOR
'   Returns the value stored by LoadDrc.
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
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the stored value
        DrcMaxMaturity = mDrcMaxMat

End Function

Public Function DrcSecRwFactor() As Double

'
'-------------------------------------------------------------------------------
'                 RETURN THE SECURITIZATION RISK WEIGHT FACTOR
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the factor that turns the non-trading book risk weight of a securitization
'   into its default risk weight (CRR Article 325aa(1)).
'
' WHY THIS EXISTS
'   The value stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The RW_FACTOR value of DRC_SEC_PARAMS.
'
' BEHAVIOR
'   Returns the value stored by LoadDrcSec.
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
    'Return the stored value
        DrcSecRwFactor = mDrcSecRwFactor

End Function

Public Function DrcSecNegativeFactor() As Double

'
'-------------------------------------------------------------------------------
'                    RETURN THE ACTP NEGATIVE BUCKET FACTOR
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the factor that weighs a negative bucket requirement of the ACTP (CRR Article
'   325ad(4)).
'
' WHY THIS EXISTS
'   The value stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The ACTP_NEGATIVE_FACTOR value of DRC_SEC_PARAMS.
'
' BEHAVIOR
'   Returns the value stored by LoadDrcSec.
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
    'Return the stored value
        DrcSecNegativeFactor = mDrcSecNegFactor

End Function

Public Function DrcSecBucketCount() As Long

'
'-------------------------------------------------------------------------------
'                     COUNT THE SECURITIZATION DRC BUCKETS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of buckets of the securitizations not in the ACTP.
'
' WHY THIS EXISTS
'   The value stays private to the module; callers read it here.
'
' INPUTS
'   None
'
' RETURNS
'   The number of rows of DRC_SEC_BUCKETS.
'
' BEHAVIOR
'   Returns the item count of the bucket collection.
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
    'Return the number of buckets
        DrcSecBucketCount = mDrcSecBuckets.Count

End Function

Public Function DrcSecBucketIndex(ByVal bucket As String) As Long

'
'-------------------------------------------------------------------------------
'                  RESOLVE THE SECURITIZATION DRC BUCKET INDEX
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the position of a bucket of the securitizations not in the ACTP.
'
' WHY THIS EXISTS
'   The value stays private to the module; callers read it here.
'
' INPUTS
'   bucket
'     Bucket name; the case is ignored
'
' RETURNS
'   The position from 1 in DRC_SEC_BUCKETS, 0 when the bucket is not listed.
'
' BEHAVIOR
'   Looks the bucket up in the bucket collection.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   KeyIndex (CORE_Util).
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
    'Look the bucket up by name
        DrcSecBucketIndex = KeyIndex(mDrcSecBuckets, bucket)

End Function

Public Function DrcSecBucketName(ByVal i As Long) As String

'
'-------------------------------------------------------------------------------
'                    RETURN A SECURITIZATION DRC BUCKET NAME
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the name of the bucket at a position of DRC_SEC_BUCKETS.
'
' WHY THIS EXISTS
'   The value stays private to the module; callers read it here.
'
' INPUTS
'   i
'     Position from 1 to DrcSecBucketCount
'
' RETURNS
'   The bucket name, as the table spells it.
'
' BEHAVIOR
'   Reads the name array that LoadDrcSec fills.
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
    'Return the name
        DrcSecBucketName = mDrcSecBucketNames(i)

End Function

Public Function RraoRiskWeight(ByVal category As String, ByRef found As Boolean) As Double

'
'-------------------------------------------------------------------------------
'                         RESOLVE THE RRAO RISK WEIGHT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the RRAO risk weight of a category.
'
' WHY THIS EXISTS
'   The risk weight is stored by category and the caller needs to know whether the
'   category is listed.
'
' INPUTS
'   category
'     RRAO category
'
'   found
'     Set to True when the category is listed, False otherwise
'
' RETURNS
'   The risk weight of the category, 0 when it is not listed.
'
' BEHAVIOR
'   Sets found, then returns the risk weight stored under the upper-case category, or 0
'   when it is not listed.
'
' ERROR POLICY
'   None. A collection that is not loaded counts as an unlisted key.
'
' DEPENDENCIES
'   KeyExists (CORE_Util).
'
' NOTES
'   None
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-10-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RESOLVE VALUE
'-------------------------------------------------------------------------------
    'Report whether the category is listed
        found = KeyExists(mRraoRW, category)
    'Return the risk weight when it is listed, 0 otherwise
        If found Then
            RraoRiskWeight = CDbl(mRraoRW.Item(UCase$(category)))
        Else
            RraoRiskWeight = 0#
        End If

End Function

Public Function RraoMultiplier(ByVal category As String) As Double

'
'-------------------------------------------------------------------------------
'                          RESOLVE THE RRAO MULTIPLIER
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the RRAO multiplier of a category.
'
' WHY THIS EXISTS
'   The add-on of a category is its gross notional times its risk weight times its
'   multiplier, and the multiplier is stored by category.
'
' INPUTS
'   category
'     RRAO category
'
' RETURNS
'   The multiplier of the category, 0 when it is not listed.
'
' BEHAVIOR
'   Returns the multiplier stored under the upper-case category, or 0 when it is not
'   listed.
'
' ERROR POLICY
'   None. A collection that is not loaded counts as an unlisted key.
'
' DEPENDENCIES
'   KeyExists (CORE_Util).
'
' NOTES
'   A multiplier of 0 is the transitional rule of Article 495p of Delegated Regulation
'   (EU) 2026/1221 and the hedge exemption of CRR Article 325u(4a).
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-12
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RESOLVE VALUE
'-------------------------------------------------------------------------------
    'Return the multiplier when the category is listed, 0 otherwise
        If KeyExists(mRraoMult, category) Then
            RraoMultiplier = CDbl(mRraoMult.Item(UCase$(category)))
        Else
            RraoMultiplier = 0#
        End If

End Function
