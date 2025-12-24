/******************************************************************************
* COMMERCIAL REAL ESTATE - PROBABILITY OF DEFAULT MODEL v4.0
*
* Model ID:          CRE-PD-2024-Q3
* Last Updated:      2024-10-15
* Validation Status: SUPERSEDED - DO NOT USE
* Validator:         Jane Smith, Senior Model Risk Analyst
* Business Owner:    Commercial Real Estate Risk Team
*
* *** IMPORTANT: THIS MODEL HAS BEEN REPLACED BY v4.2 ***
* *** USE CRE_PD_v4.2.sas FOR ALL PRODUCTION SCORING   ***
*
* Description:
*   Logistic regression model for predicting 12-month probability of default
*   on commercial real estate loans. This version is outdated and lacks
*   key predictive variables.
*
* Limitations:
*   - Missing unemployment_rate macroeconomic variable
*   - Incomplete property type segmentation (RETAIL/INDUSTRIAL combined)
*   - Lower discriminatory power (AUC: 0.807 vs 0.842 in v4.2)
******************************************************************************/

/* Set library references */
libname risk 'C:\RiskData\Production';
libname output 'C:\RiskData\Output';

/* Step 1: Load portfolio data and calculate risk metrics */
data work.cre_analysis;
    set risk.cre_portfolio;

    /* Calculate Debt Service Coverage Ratio */
    if annual_debt_service > 0 then do;
        DSCR = net_operating_income / annual_debt_service;
    end;
    else DSCR = .;

    /* Calculate Loan-to-Value Ratio */
    if current_property_value > 0 then do;
        LTV = current_loan_balance / current_property_value;
    end;
    else LTV = .;

    /* OLD LOGIC - NEEDS UPDATE */
    /* Property type segmentation - limited to 3 categories */
    if upcase(property_type) = 'MULTIFAMILY' then segment = 1;
    else if upcase(property_type) = 'OFFICE' then segment = 2;
    else if upcase(property_type) in ('RETAIL', 'INDUSTRIAL') then segment = 3;
    else segment = .;

    /* Data quality checks */
    if DSCR < 0 or DSCR > 10 then DSCR = .;
    if LTV < 0 or LTV > 2 then LTV = .;
    if loan_age < 0 then loan_age = .;

    /* Keep only complete cases for modeling */
    if nmiss(DSCR, LTV, segment, loan_age) = 0;
run;

/* Step 2: Estimate probability of default using logistic regression */
/* MISSING: unemployment_rate variable */
proc logistic data=work.cre_analysis descending;
    model default_flag = DSCR LTV segment loan_age /
          link=logit
          selection=none
          clparm=wald;

    /* Output predicted probabilities */
    output out=work.pd_scores predicted=pd_score;
run;

/* Step 3: Export scores */
data risk.cre_pd_scores_old;
    set work.pd_scores;

    model_version = '4.0';
    model_id = 'CRE-PD-2024-Q3';
    score_date = today();

    keep loan_id borrower_id pd_score DSCR LTV segment
         property_type loan_age default_flag
         model_version model_id score_date;
run;
