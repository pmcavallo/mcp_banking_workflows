/******************************************************************************
* COMMERCIAL REAL ESTATE - LOSS GIVEN DEFAULT MODEL v3.1
*
* Model ID:          CRE-LGD-2024-Q4
* Last Updated:      2024-10-22
* Validation Status: APPROVED FOR PRODUCTION
* Validator:         Robert Chen, Senior Model Risk Analyst
* Business Owner:    Commercial Real Estate Risk Team
*
* Description:
*   Linear regression model for estimating loss severity given default on
*   commercial real estate loans. Considers collateral value deterioration,
*   recovery costs, workout timeline, and property type characteristics.
*
* Model Output:
*   Loss severity estimate (0.0 to 1.0 scale, where 1.0 = 100% loss)
*   Used for CECL allowance calculations and economic capital requirements
*
* Key Assumptions:
*   - LTV at default range: 0.60 - 1.20 (can exceed 100% after value decline)
*   - Average recovery costs: 15% of property value
*   - Typical time to resolution: 18-36 months
*   - Model applies only to defaulted loans (90+ DPD or charged off)
*
* Regulatory Framework: SR 11-7 Model Risk Management
******************************************************************************/

/* Set library references */
libname risk 'C:\RiskData\Production';
libname output 'C:\RiskData\Output';

/* Step 1: Load defaulted loan portfolio and calculate loss drivers */
data work.lgd_analysis;
    set risk.cre_defaulted_portfolio;

    /* Calculate LTV at time of default */
    /* Expected range: 0.60 - 1.20 (can exceed 100% due to value decline) */
    if property_value_at_default > 0 then do;
        LTV_at_default = outstanding_balance / property_value_at_default;
    end;
    else LTV_at_default = .;

    /* Calculate property value decline from origination to default */
    if original_property_value > 0 then do;
        property_value_decline = (original_property_value - current_property_value) / original_property_value;
    end;
    else property_value_decline = .;

    /* Calculate recovery costs as % of property value */
    /* Average threshold: 0.15 (15%) - includes legal, maintenance, selling costs */
    if property_value_at_default > 0 then do;
        recovery_costs = (legal_fees + maintenance_costs + selling_costs) / property_value_at_default;
    end;
    else recovery_costs = .;

    /* Time to resolution in months (from default date to final resolution) */
    /* Typical range: 18-36 months for commercial real estate */
    time_to_resolution = intck('month', default_date, resolution_date);
    if time_to_resolution < 0 then time_to_resolution = .;

    /* Property type segmentation - same as PD model for consistency */
    if upcase(property_type) = 'MULTIFAMILY' then segment = 1;
    else if upcase(property_type) = 'OFFICE' then segment = 2;
    else if upcase(property_type) = 'RETAIL' then segment = 3;
    else if upcase(property_type) = 'INDUSTRIAL' then segment = 4;
    else segment = .;

    /* Data quality checks - exclude outliers and invalid values */
    if LTV_at_default < 0 or LTV_at_default > 2.0 then LTV_at_default = .;
    if property_value_decline < -1.0 or property_value_decline > 1.0 then property_value_decline = .;
    if recovery_costs < 0 or recovery_costs > 1.0 then recovery_costs = .;
    if time_to_resolution > 60 then time_to_resolution = .;

    /* Keep only complete cases for modeling */
    if nmiss(LTV_at_default, property_value_decline, recovery_costs,
             time_to_resolution, segment, loss_severity) = 0;
run;

/* Step 2: Estimate loss severity using linear regression */
proc reg data=work.lgd_analysis outest=work.lgd_parameters;
    model loss_severity = LTV_at_default property_value_decline
                         recovery_costs time_to_resolution segment /
          vif
          r
          clb;

    /* Output predicted loss severity */
    output out=work.lgd_scores predicted=lgd_predicted residual=lgd_residual;

    /* Store model diagnostics */
    ods output ParameterEstimates=work.lgd_coefficients
               FitStatistics=work.lgd_fit_stats;
run;
quit;

/* Step 3: Calculate validation statistics */
proc means data=work.lgd_scores n mean median min max std;
    var loss_severity lgd_predicted lgd_residual;
    title 'LGD Model - Actual vs Predicted Statistics';
run;

/* Step 4: Calculate model performance metrics by property segment */
proc means data=work.lgd_scores n mean std;
    var loss_severity lgd_predicted;
    class segment;
    title 'LGD Model Performance by Property Segment';
run;

/* Step 5: Export production scores to risk database */
data risk.cre_lgd_scores_prod;
    set work.lgd_scores;

    /* Add model metadata */
    model_version = '3.1';
    model_id = 'CRE-LGD-2024-Q4';
    score_date = today();

    /* Ensure LGD is bounded between 0 and 1 */
    lgd_final = max(0, min(1, lgd_predicted));

    /* Keep relevant variables */
    keep loan_id borrower_id property_id
         LTV_at_default property_value_decline recovery_costs
         time_to_resolution segment property_type
         loss_severity lgd_predicted lgd_final lgd_residual
         model_version model_id score_date;
run;

proc print data=risk.cre_lgd_scores_prod (obs=10);
    title 'Sample of Production LGD Scores';
run;
