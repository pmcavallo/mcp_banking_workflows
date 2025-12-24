/******************************************************************************
* COMMERCIAL REAL ESTATE - PROBABILITY OF DEFAULT MODEL v3.5
*
* Model ID:          CRE-PD-2020-Q3
* Last Updated:      2020-09-15
* Validation Status: SUPERSEDED 2024 - See v4.2 for current model
* Validator:         Michael Thompson, Senior Model Risk Analyst
* Business Owner:    Commercial Real Estate Risk Team
*
* Description:
*   Logistic regression model for predicting 12-month probability of default
*   on commercial real estate loans. Uses traditional credit metrics including
*   debt service coverage, loan-to-value, property type, and loan seasoning.
*
* Limitations:
*   - Does not incorporate macroeconomic variables (unemployment, GDP)
*   - Property segmentation limited to 3 categories (RETAIL/INDUSTRIAL combined)
*   - Model performance degraded during COVID-19 pandemic (2020-2021)
*   - Replaced by v4.0 (2024-Q3) and subsequently v4.2 (2024-Q4)
*
* NOTE: This model was replaced by v4.2 in November 2024 due to:
*   - Inadequate property type granularity
*   - Missing macroeconomic sensitivity
*   - Lower discriminatory power (AUC: 0.807 vs 0.842 in v4.2)
*
* Regulatory Framework: SR 11-7 Model Risk Management
******************************************************************************/

/* Set library references */
libname risk 'C:\RiskData\Production';
libname archive 'C:\RiskData\Archive\2020';
libname output 'C:\RiskData\Output';

/* Step 1: Load portfolio data and calculate risk metrics */
/* NOTE: Uses 2020 data structure (risk.cre_portfolio_2020) */
data work.cre_analysis_2020;
    set risk.cre_portfolio_2020;

    /* Calculate Debt Service Coverage Ratio */
    /* Minimum DSCR threshold for approval: 1.25 */
    if annual_debt_service > 0 then do;
        DSCR = net_operating_income / annual_debt_service;
    end;
    else DSCR = .;

    /* Calculate Loan-to-Value Ratio */
    /* Maximum LTV threshold for approval: 0.80 */
    if current_property_value > 0 then do;
        LTV = current_loan_balance / current_property_value;
    end;
    else LTV = .;

    /* 2020 METHODOLOGY - 3 property segments */
    /* LIMITATION: RETAIL and INDUSTRIAL combined into single segment */
    /* This granularity was found insufficient during 2024 model redevelopment */
    if upcase(property_type) = 'MULTIFAMILY' then segment = 1;
    else if upcase(property_type) = 'OFFICE' then segment = 2;
    else if upcase(property_type) in ('RETAIL', 'INDUSTRIAL') then segment = 3;
    else segment = .;

    /* Data quality checks */
    if DSCR < 0 or DSCR > 10 then DSCR = .;
    if LTV < 0 or LTV > 2 then LTV = .;
    if loan_age < 0 then loan_age = .;

    /* Keep only complete cases for modeling */
    /* NOTE: Only 4 predictor variables (no macroeconomic factors) */
    if nmiss(DSCR, LTV, segment, loan_age) = 0;
run;

/* Step 2: Estimate probability of default using logistic regression */
/* LIMITATION: Does not capture macroeconomic conditions */
/* Variables: DSCR, LTV, segment, loan_age (4 total) */
/* Missing: unemployment_rate, GDP_growth, market_volatility */
proc logistic data=work.cre_analysis_2020 descending;
    model default_flag = DSCR LTV segment loan_age /
          link=logit
          selection=none
          clparm=wald
          lackfit;

    /* Output predicted probabilities */
    output out=work.pd_scores_2020 predicted=pd_score;

    /* Store model coefficients for documentation */
    ods output ParameterEstimates=work.model_coefficients_v3_5;

    title 'CRE-PD Model v3.5 (2020) - Parameter Estimates';
run;

/* Step 3: Calculate validation statistics */
proc means data=work.pd_scores_2020 n mean median min max std;
    var pd_score;
    class default_flag;
    title 'PD Score Distribution by Default Status (v3.5 - 2020 Model)';
run;

/* Step 4: Calculate performance by property segment */
proc means data=work.pd_scores_2020 n mean std;
    var pd_score default_flag;
    class segment;
    title 'Model Performance by Segment (3-category segmentation)';
run;

/* Step 5: Export archived scores */
/* NOTE: This model was replaced by v4.2 in November 2024 */
data risk.cre_pd_scores_v3_5_archive;
    set work.pd_scores_2020;

    /* Add model metadata */
    model_version = '3.5';
    model_id = 'CRE-PD-2020-Q3';
    model_status = 'SUPERSEDED';
    score_date = today();
    superseded_by = 'CRE-PD-2024-Q4 (v4.2)';
    superseded_date = '15NOV2024'd;

    /* Keep relevant variables */
    keep loan_id borrower_id property_id pd_score DSCR LTV segment
         property_type loan_age default_flag
         model_version model_id model_status score_date
         superseded_by superseded_date;
run;

proc print data=risk.cre_pd_scores_v3_5_archive (obs=10);
    title 'Sample of Archived v3.5 PD Scores';
    title2 'SUPERSEDED MODEL - Use v4.2 for current production scoring';
run;
