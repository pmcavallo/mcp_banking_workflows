/******************************************************************************
* COMMERCIAL REAL ESTATE - PROBABILITY OF DEFAULT MODEL v4.2
*
* Model ID:          CRE-PD-2024-Q4
* Last Updated:      2024-11-15
* Validation Status: APPROVED FOR PRODUCTION
* Validator:         Jane Smith, Senior Model Risk Analyst
* Business Owner:    Commercial Real Estate Risk Team
*
* Description:
*   Logistic regression model for predicting 12-month probability of default
*   on commercial real estate loans. Incorporates debt service coverage,
*   loan-to-value, property type segmentation, seasoning, and macroeconomic
*   factors.
*
* Key Changes from v4.0:
*   - Added unemployment_rate as predictor variable
*   - Expanded property type segmentation to include INDUSTRIAL as separate
*   - Improved calibration metrics (AUC: 0.842, Gini: 0.684)
*
* Regulatory Framework: SR 11-7 Model Risk Management
******************************************************************************/

/* Set library references */
libname risk 'C:\RiskData\Production';
libname output 'C:\RiskData\Output';

/* Step 1: Load portfolio data and calculate risk metrics */
data work.cre_analysis;
    set risk.cre_portfolio;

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

    /* Property type segmentation for risk differentiation */
    if upcase(property_type) = 'MULTIFAMILY' then segment = 1;
    else if upcase(property_type) = 'OFFICE' then segment = 2;
    else if upcase(property_type) = 'RETAIL' then segment = 3;
    else if upcase(property_type) = 'INDUSTRIAL' then segment = 4;
    else segment = .;

    /* Data quality checks */
    if DSCR < 0 or DSCR > 10 then DSCR = .;
    if LTV < 0 or LTV > 2 then LTV = .;
    if loan_age < 0 then loan_age = .;

    /* Keep only complete cases for modeling */
    if nmiss(DSCR, LTV, segment, loan_age, unemployment_rate) = 0;
run;

/* Step 2: Estimate probability of default using logistic regression */
proc logistic data=work.cre_analysis descending;
    model default_flag = DSCR LTV segment loan_age unemployment_rate /
          link=logit
          selection=none
          clparm=wald
          lackfit;

    /* Output predicted probabilities */
    output out=work.pd_scores predicted=pd_score;

    /* Store model coefficients for documentation */
    ods output ParameterEstimates=work.model_coefficients;
run;

/* Step 3: Calculate validation statistics */
proc means data=work.pd_scores n mean median min max std;
    var pd_score;
    class default_flag;
    title 'PD Score Distribution by Default Status';
run;

/* Step 4: Export production scores to risk database */
data risk.cre_pd_scores_prod;
    set work.pd_scores;

    /* Add model metadata */
    model_version = '4.2';
    model_id = 'CRE-PD-2024-Q4';
    score_date = today();

    /* Keep relevant variables */
    keep loan_id borrower_id property_id pd_score DSCR LTV segment
         property_type loan_age unemployment_rate default_flag
         model_version model_id score_date;
run;

proc print data=risk.cre_pd_scores_prod (obs=10);
    title 'Sample of Production PD Scores';
run;
