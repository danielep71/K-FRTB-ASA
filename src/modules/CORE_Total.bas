Attribute VB_Name = "CORE_Total"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: CORE_Total
'-------------------------------------------------------------------------------
' PURPOSE
'   Calculates the own funds requirement from its three components: the
'   sensitivities-based method under the binding correlation scenario and after its
'   multiplier, the default risk charge and the residual risk add-on, and the
'   multiplier of the total requirement.
'
' WHY THIS EXISTS
'   The total is a calculation, so it has a calculation module of its own, apart from
'   the sheets that show it (#475).
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   RunTotal reads the results of the last run of the three engines, finds the binding
'   scenario, applies the two multipliers and keeps the figures. The functions return
'   them.
'
' ERROR POLICY
'   None: the module raises and logs nothing.
'
' DEPENDENCIES
'   CORE_Config, CORE_SBM, CORE_DRC, CORE_RRAO, CORE_Params (the parameters must be
'   loaded and the three engines must have run).
'
' NOTES
'   Reference: CRR Articles 325c(2) and 325h(4); Delegated Regulation (EU) 2026/1221,
'   Articles 495s(1) and 495v.
'
'   The module does not reach a worksheet (#475): CORE_Output writes Out_Summary and
'   Results from the figures it keeps.
'
'   The module also runs in LibreOffice Calc with VBA support for the automated
'   tests. It needs no references beyond the defaults.
'
' PUBLIC SURFACE
'   RunTotal; TotalScenario; TotalSbm; TotalSbmAfterMultiplier; TotalDrc;
'   TotalBeforeMultiplier; TotalRequirement.
'
' STATE OWNERSHIP
'   Owns the binding scenario and the five figures of the last run.
'
' UPDATED
'   2026-12-14
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE STATE
'-------------------------------------------------------------------------------
    Private mScenario       As Long     'Binding scenario of the last run; 0 before the first run
    Private mSbm            As Double   'SBM capital of the last run: the largest scenario total
    Private mSbmAfter       As Double   'SBM capital of the last run after its multiplier
    Private mDrc            As Double   'DRC of the last run: non-securitization, securitization outside and inside the ACTP
    Private mTotalBefore    As Double   'Total of the last run before the multiplier of the total requirement
    Private mTotal          As Double   'Total capital requirement of the last run

Public Sub RunTotal()

'
'-------------------------------------------------------------------------------
'                              CALCULATE THE TOTAL
'-------------------------------------------------------------------------------
' PURPOSE
'   Calculates the total capital requirement of the last run: the binding scenario,
'   the SBM capital before and after its multiplier, the DRC of its three parts, and
'   the total before and after the multiplier of the total requirement.
'
' WHY THIS EXISTS
'   Out_Summary and Results show the same figures; they are calculated once, here,
'   and the output layer writes them.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing. The results are read with TotalScenario, TotalSbm,
'   TotalSbmAfterMultiplier, TotalDrc, TotalBeforeMultiplier and TotalRequirement.
'
' BEHAVIOR
'   Finds the scenario with the highest SBM total, applies the multiplier of the SBM,
'   adds the DRC and the RRAO and applies the multiplier of the total requirement.
'   The DRC is the sum of the non-securitization charge and the securitization
'   charges outside and inside the ACTP, calculated separately (CRR Article
'   325v(2)) and added with no diversification (Article 325ab(1)). The total is
'   (SBM x SBM_MULTIPLIER + DRC + RRAO) x MARKET_RISK_MULTIPLIER.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   SbmScenarioTotal (CORE_SBM), DrcTotal, DrcSecTotal, DRC_SEC_NCTP, DRC_SEC_CTP
'   (CORE_DRC), RraoTotal (CORE_RRAO), SbmMultiplier, MarketRiskMultiplier (CORE_Params), SCEN_LOW, SCEN_HIGH
'   (CORE_Config).
'
' NOTES
'   On a tie between scenarios the first one in the order low, medium, high is
'   the binding one.
'
'   SBM stays the largest scenario total (CRR Article 325h(4)). The multiplier
'   of Article 495s(1) of Delegated Regulation (EU) 2026/1221 gives the SBM capital
'   after the multiplier, and the optional multiplier of its Article 495v takes
'   the sum of the three components (CRR Article 325c(2)) to the total.
'
'   RunSBM, RunDRC and RunRRAO must have run, in any order.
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
    Const PROC_NAME             As String = "CORE_Total.RunTotal"

    Dim ScenarioIndex           As Long          'Scenario being read
    Dim BestScenario            As Long          'Scenario with the highest SBM total

'-------------------------------------------------------------------------------
' FIND THE BINDING SCENARIO
'-------------------------------------------------------------------------------
    'Keep the scenario with the highest SBM total; a tie keeps the first
        BestScenario = SCEN_LOW
        For ScenarioIndex = SCEN_LOW To SCEN_HIGH
            If SbmScenarioTotal(ScenarioIndex) > SbmScenarioTotal(BestScenario) Then BestScenario = ScenarioIndex
        Next ScenarioIndex
        mScenario = BestScenario

'-------------------------------------------------------------------------------
' CALCULATE THE CAPITAL
'-------------------------------------------------------------------------------
    'Take the SBM capital of that scenario and apply its multiplier
        mSbm = SbmScenarioTotal(BestScenario)
        mSbmAfter = mSbm * SbmMultiplier()
    'Add the three parts of the DRC
        mDrc = DrcTotal() + DrcSecTotal(DRC_SEC_NCTP) + DrcSecTotal(DRC_SEC_CTP)
    'Add the DRC and the RRAO and apply the multiplier of the total
        mTotalBefore = mSbmAfter + mDrc + RraoTotal()
        mTotal = mTotalBefore * MarketRiskMultiplier()

End Sub

Public Function TotalScenario() As Long

'
'-------------------------------------------------------------------------------
'                          RETURN THE BINDING SCENARIO
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the binding correlation scenario of the last RunTotal call.
'
' WHY THIS EXISTS
'   The figure stays private to the module; the output layer reads it here.
'
' INPUTS
'   None
'
' RETURNS
'   SCEN_LOW, SCEN_MEDIUM or SCEN_HIGH; SCEN_LOW when RunTotal has not run.
'
' BEHAVIOR
'   Returns the figure the module keeps.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   SCEN_LOW (CORE_Config).
'
' NOTES
'   Before the first run every scenario total is 0, and the tie rule gives SCEN_LOW.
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
    'Return the figure of the last run
        TotalScenario = mScenario
        If mScenario = 0 Then TotalScenario = SCEN_LOW

End Function

Public Function TotalSbm() As Double

'
'-------------------------------------------------------------------------------
'                            RETURN THE SBM CAPITAL
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the SBM capital of the last RunTotal call: the largest scenario total.
'
' WHY THIS EXISTS
'   The figure stays private to the module; the output layer reads it here.
'
' INPUTS
'   None
'
' RETURNS
'   The capital, or 0 when RunTotal has not run.
'
' BEHAVIOR
'   Returns the figure the module keeps.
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
    'Return the figure of the last run
        TotalSbm = mSbm

End Function

Public Function TotalSbmAfterMultiplier() As Double

'
'-------------------------------------------------------------------------------
'                  RETURN THE SBM CAPITAL AFTER ITS MULTIPLIER
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the SBM capital of the last RunTotal call after the multiplier of the SBM.
'
' WHY THIS EXISTS
'   The figure stays private to the module; the output layer reads it here.
'
' INPUTS
'   None
'
' RETURNS
'   The capital, or 0 when RunTotal has not run.
'
' BEHAVIOR
'   Returns the figure the module keeps.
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
    'Return the figure of the last run
        TotalSbmAfterMultiplier = mSbmAfter

End Function

Public Function TotalDrc() As Double

'
'-------------------------------------------------------------------------------
'                             RETURN THE DRC TOTAL
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the DRC of the last RunTotal call: the non-securitization charge plus
'   the securitization charges outside and inside the ACTP.
'
' WHY THIS EXISTS
'   The figure stays private to the module; the output layer reads it here (#540).
'
' INPUTS
'   None
'
' RETURNS
'   The sum, or 0 when RunTotal has not run.
'
' BEHAVIOR
'   Returns the figure the module keeps.
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   CRR Articles 325v(2) and 325ab(1): the three charges are calculated separately
'   and added, with no diversification between them.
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
    'Return the figure of the last run
        TotalDrc = mDrc

End Function

Public Function TotalBeforeMultiplier() As Double

'
'-------------------------------------------------------------------------------
'                    RETURN THE TOTAL BEFORE ITS MULTIPLIER
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the sum of the three components of the last RunTotal call, before the
'   multiplier of the total requirement.
'
' WHY THIS EXISTS
'   The figure stays private to the module; the output layer reads it here.
'
' INPUTS
'   None
'
' RETURNS
'   The sum, or 0 when RunTotal has not run.
'
' BEHAVIOR
'   Returns the figure the module keeps.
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
    'Return the figure of the last run
        TotalBeforeMultiplier = mTotalBefore

End Function

Public Function TotalRequirement() As Double

'
'-------------------------------------------------------------------------------
'                     RETURN THE TOTAL CAPITAL REQUIREMENT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the total capital requirement of the last RunTotal call.
'
' WHY THIS EXISTS
'   The figure stays private to the module; the output layer reads it here.
'
' INPUTS
'   None
'
' RETURNS
'   The total, or 0 when RunTotal has not run.
'
' BEHAVIOR
'   Returns the figure the module keeps.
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
    'Return the figure of the last run
        TotalRequirement = mTotal

End Function
