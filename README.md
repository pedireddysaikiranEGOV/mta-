ATM ADJUSTMENTS RECONCILIATION AND TRACKING REPORT

# =============================================================================

#

# BUSINESS PURPOSE:

# This process tracks ATM adjustment disputes that were rejected during

# the ATM adjustment processing cycle and require further reprocessing

# or follow-up with Retail Operations.

#

# The reconciliation process identifies whether a rejected dispute has

# subsequently appeared in the Retail ATM claims source dataset.

#

# DRIVING TABLE:

# COMP_DB_COLLAB.LAB_CTR_DA.ATM_ADJUSTMENTS_REJECTED_DATA_NEW

#

# This table contains the rejected ATM adjustment records and serves as

# the starting point for the reconciliation.

#

# LOOKUP TABLE (TABLE A):

# BARC_DB_COLLAB.LAB_FRAUD_NPI.ATM_ON_US_CASH_CLAIMS_CTR_REPORT

#

# This table is used to identify whether a rejected dispute has appeared

# again in a subsequent Retail claims load.

#

# RECONCILIATION LOGIC:

# 1. Identify the latest rejected record for each DISPUTE_ID.

# 2. Consider only records flagged REPROCESSING_REQUIRED = 'YES'.

# 3. Find the next occurrence of the dispute in the Retail claims source

#    after its rejected LOAD_DT.

# 4. Determine the current status based on the next source LOAD_DT and

#    the processing date.

# 5. Generate dispute-level and batch-level reconciliation reports.

#

# STATUS DEFINITIONS:

# - Pending Receiving:

#   No subsequent record has been identified in the Retail claims source.

#

# - Pending Processing:

#   A subsequent source record exists, but its LOAD_DT is after the

#   processing cut-off date.

#

# - Completed Adjustment:

#   A subsequent source record exists on or before the processing date.

#   Table B is not required as a separate completion condition.

#

# OUTPUT:

# One Excel workbook containing:

# 1. Recon_Dispute_Rep






function compareTwoFiles() {

  const file1Id = 'ENTER_FILE_1_ID';
  const file2Id = 'ENTER_FILE_2_ID';

  const file1 = SpreadsheetApp.openById(file1Id);
  const file2 = SpreadsheetApp.openById(file2Id);

  const sheet1 = file1.getSheets()[0];
  const sheet2 = file2.getSheets()[0];

  const data1 = sheet1.getDataRange().getValues();
  const data2 = sheet2.getDataRange().getValues();

  const headers = [
    'Row Number',
    'Column Name',
    'File 1 Value',
    'File 2 Value',
    'Status'
  ];

  const results = [headers];

  const maxRows = Math.max(data1.length, data2.length);
  const maxCols = Math.max(
    data1[0].length,
    data2[0].length
  );

  let matchCount = 0;
  let mismatchCount = 0;
  let additionalRows = 0;

  // Start at row 2 to skip headers
  for (let r = 1; r < maxRows; r++) {

    // Additional row in File 2
    if (r >= data1.length) {

      additionalRows++;

      for (let c = 0; c < maxCols; c++) {

        results.push([
          r + 1,
          data2[0][c] || 'Column ' + (c + 1),
          '',
          data2[r][c] ?? '',
          'ONLY IN FILE 2'
        ]);
      }

      continue;
    }

    // Compare each cell
    for (let c = 0; c < maxCols; c++) {

      const value1 = data1[r][c] ?? '';
      const value2 = data2[r]?.[c] ?? '';

      const columnName =
        data1[0][c] || 'Column ' + (c + 1);

      let status;

      if (String(value1).trim() === String(value2).trim()) {
        status = 'MATCH';
        matchCount++;
      } else {
        status = 'MISMATCH';
        mismatchCount++;
      }

      results.push([
        r + 1,
        columnName,
        value1,
        value2,
        status
      ]);
    }
  }

  // Create comparison report
  const report = SpreadsheetApp.create(
    'File 1 vs File 2 Comparison'
  );

  const outputSheet = report.getActiveSheet();
  outputSheet.setName('Comparison Results');

  outputSheet.getRange(
    1, 1, results.length, headers.length
  ).setValues(results);

  // Format header
  outputSheet.getRange(1, 1, 1, 5)
    .setFontWeight('bold');

  // Highlight differences
  for (let i = 1; i < results.length; i++) {

    const status = results[i][4];

    if (status === 'MISMATCH') {
      outputSheet.getRange(i + 1, 5)
        .setBackground('#f4cccc');
    }

    if (status === 'ONLY IN FILE 2') {
      outputSheet.getRange(i + 1, 5)
        .setBackground('#fff2cc');
    }
  }

  outputSheet.setFrozenRows(1);
  outputSheet.autoResizeColumns(1, 5);

  Logger.log('Comparison completed');
  Logger.log('Matching cells: ' + matchCount);
  Logger.log('Mismatched cells: ' + mismatchCount);
  Logger.log('Additional rows in File 2: ' + additionalRows);
  Logger.log('Report: ' + report.getUrl());
}







function compareTwoFiles() {

  // ENTER YOUR GOOGLE DRIVE FILE IDs
  const file1Id = 'ENTER_FILE_1_ID';
  const file2Id = 'ENTER_FILE_2_ID';

  // Read both files
  const file1 = SpreadsheetApp.openById(file1Id);
  const file2 = SpreadsheetApp.openById(file2Id);

  // Compare first sheet in each file
  const sheet1 = file1.getSheets()[0];
  const sheet2 = file2.getSheets()[0];

  const data1 = sheet1.getDataRange().getValues();
  const data2 = sheet2.getDataRange().getValues();

  const maxRows = Math.max(data1.length, data2.length);
  const maxCols = Math.max(
    ...data1.map(row => row.length),
    ...data2.map(row => row.length)
  );

  // Create comparison report
  const report = SpreadsheetApp.create('Cell By Cell Comparison Report');
  const resultSheet = report.getActiveSheet();

  const output = [
    ['Cell Reference', 'File 1 Value', 'File 2 Value', 'Comparison Status']
  ];

  const mismatches = [];

  for (let r = 0; r < maxRows; r++) {

    for (let c = 0; c < maxCols; c++) {

      const value1 = data1[r]?.[c] ?? '';
      const value2 = data2[r]?.[c] ?? '';

      let status;

      if (r >= data1.length || c >= (data1[r]?.length ?? 0)) {
        status = 'MISSING IN FILE 1';
      }
      else if (r >= data2.length || c >= (data2[r]?.length ?? 0)) {
        status = 'MISSING IN FILE 2';
      }
      else if (String(value1).trim() === String(value2).trim()) {
        status = 'MATCH';
      }
      else {
        status = 'MISMATCH';
      }

      output.push([
        columnLetter(c + 1) + (r + 1),
        value1,
        value2,
        status
      ]);

      if (status !== 'MATCH') {
        mismatches.push(output.length - 1);
      }
    }
  }

  // Write comparison results
  resultSheet.getRange(1, 1, output.length, 4)
    .setValues(output);

  // Format header
  resultSheet.getRange(1, 1, 1, 4)
    .setFontWeight('bold');

  // Highlight mismatches
  mismatches.forEach(row => {
    resultSheet.getRange(row + 1, 4)
      .setBackground('#f4cccc');
  });

  resultSheet.autoResizeColumns(1, 4);

  Logger.log('Comparison completed.');
  Logger.log('Report URL: ' + report.getUrl());
  Logger.log('Total mismatches: ' + mismatches.length);
}


// Convert column number to Excel column letter
function columnLetter(column) {

  let letter = '';

  while (column > 0) {
    let remainder = (column - 1) % 26;
    letter = String.fromCharCode(65 + remainder) + letter;
    column = Math.floor((column - 1) / 26);
  }

  return letter;
}




# mta-
O
ATM ADJUSTMENTS RECONCILIATION  |  BUSINESS & TECHNICAL DOCUMENTATION
ATM ADJUSTMENTS
Reconciliation Process
Business and Technical Documentation
 
DOCUMENT PURPOSE
Explain why ATM adjustment reconciliation is required, how the existing adjustment workflow operates, how the reconciliation logic determines the latest status of each dispute, and how Retail Operations participates in exception resolution and reprocessing decisions.
 
Process: ATM Adjustments / CTR Operations
Platform: Scout  |  Teams: CTR Operations and Retail / CPC Operations
Document status: Working documentation – validate physical table mappings and production SQL before formal approval

Document guide
• 1. Executive summary and business context
• 2. Existing ATM adjustment process
• 3. Process gap and reason for reconciliation
• 4. Reconciliation architecture and data flow
• 5. Detailed reconciliation logic
• 6. Reprocessing control and exception management
• 7. Reconciliation report design
• 8. Retail Operations responsibilities
• 9. Technical controls and implementation considerations
• 10. Business benefits and success measures
• 11. End-to-end lifecycle summary
• 12. Assumptions and items to validate
• Appendix A. Illustrative SQL patterns
1. Executive summary and business context
Currency Transaction Reporting (CTR) depends on accurate and complete cash transaction information. Cash activity may enter the bank’s reporting environment through multiple channels, including branch/teller activity and ATM deposits or withdrawals. ATM transactions are transmitted automatically to the bank’s Scout platform, where they become available to downstream CTR processing.
A customer may report that an ATM transaction was not fully credited or otherwise reflected as expected. For example, a customer deposits $1,000 at an ATM, but only $500 is credited to the account. The customer contacts the bank, a case is created, and Retail Operations investigates the discrepancy. Adjustment details are provided through a Retail data source and are consumed by the ATM adjustment process.
The adjustment script attempts to locate the original transaction in Scout and apply the appropriate adjustment so that the transaction information used for CTR reporting reflects the applicable correction. When a match cannot be made—for example, because of an amount mismatch, invalid MID, or other data issue—the record is rejected and sent to Retail Operations for investigation and correction.
WHY THIS DOCUMENT EXISTS
The original adjustment workflow identified rejected items and sent them to Retail, but it did not provide a centralized, repeatable way to track what happened after the report was sent. The reconciliation process fills that gap by tracking each dispute across subsequent source and receiving cycles, assigning a current status, and recording whether further reprocessing is required.
 
The intended outcome is traceability: each rejected adjustment should have a visible current state, an appropriate follow-up path, and a documented operational decision. The reconciliation process supports CTR data-quality oversight; it does not independently determine whether a regulatory filing is required.
1.1 Scope
• In scope: rejected ATM adjustment records, subsequent Table A/Table B activity, dispute-level status assignment, batch-level summaries, and Retail reprocessing exceptions.
• In scope: preservation of the latest reprocessing decision and prevention of duplicate or stale dispute tracking.
• Out of scope: replacing the Retail investigation process, changing the original ATM transaction feed, or independently certifying CTR filing outcomes.
2. Existing ATM adjustment process
2.1 Business workflow
The existing workflow begins when a customer reports an ATM cash discrepancy. Retail Operations investigates the case and provides adjustment details through the Retail source. The daily ATM adjustment script consumes those records and attempts to find the corresponding original ATM transaction in Scout.
1. Customer performs an ATM cash deposit or withdrawal.
2. The ATM transaction is transmitted through the automated feed and lands in Scout.
3. The customer reports a discrepancy; a support case is created.
4. Retail Operations investigates and records adjustment details in the Retail source.
5. The daily ATM adjustment script attempts to match the adjustment to the original Scout transaction.
6. Successful matches are processed; unsuccessful matches are written to the rejection dataset and rejection report.
7. The rejection report is shared with Retail / CPC Operations for correction or further research.
8. Corrected records are expected to return through the appropriate source/receiving process for a subsequent attempt.
2.2 Why transaction accuracy matters
The purpose of applying an adjustment is to ensure that the original transaction is represented accurately for downstream processing. If an adjustment is not appropriately reflected, the underlying cash transaction information may be incomplete or inaccurate. This can affect transaction aggregation and CTR reporting outcomes. The adjustment process therefore supports the integrity of the data used by the CTR process.
2.3 Common rejection scenarios
Scenario
Description
Expected operational response
Amount mismatch
Adjustment amount does not match the expected original transaction amount.
Retail investigates and corrects or explains the discrepancy.
Invalid MID
ATM/MID information does not match the expected transaction.
Retail validates the ATM identifier and supplies corrected information if appropriate.
Original transaction not found
The corresponding transaction cannot be identified in Scout.
Retail researches the case and confirms the appropriate next step.
Other data discrepancy
Required transaction attributes are missing or inconsistent.
Retail researches the issue and provides corrected data or an exception decision.
 
3. Process gap and reason for reconciliation
The existing workflow focused on processing the adjustment and distributing rejected records. Once the rejection report was sent, however, there was no centralized mechanism to consistently establish whether each item was corrected, received in a later cycle, still under investigation, or no longer expected to be reprocessed.
Existing limitation
Potential impact
No end-to-end tracking after rejection
The processing team cannot readily see the latest outcome for each dispute.
No systematic identification of outstanding items
Disputes may remain unresolved without being visible in a consolidated view.
No confirmation of subsequent receipt
A corrected upstream record may not yet have reached the receiving process.
No structured aging and follow-up view
Older outstanding items are harder to prioritize.
No controlled exception indicator
Items that will never be reprocessed may continue appearing in active follow-up.
Repeated dispute records across cycles
Historical records can be mistaken for current activity if latest-state logic is not applied.
 
3.1 Reconciliation objective
The reconciliation process compares the latest eligible rejected record for each dispute with subsequent Table A and Table B activity. It assigns a status that indicates whether the item is awaiting a future source load, awaiting receipt, or has no subsequent qualifying source activity. A manual reprocessing flag allows Retail-confirmed exceptions to be excluded from the active follow-up population while remaining identifiable for reporting.
KEY DISTINCTION
The existing ATM adjustment script performs adjustment matching and rejection handling. The reconciliation process is a separate tracking and accountability layer that follows the rejected item after it has been sent to Retail.
 
4. Reconciliation architecture and data flow
The following logical source names are used in this document. Table A and Table B refer to the roles used in the previously discussed reconciliation logic. Confirm the exact production table names and direction of flow against the deployed SQL before publishing this document as a controlled technical specification.
Logical source
Role in the process
Retail adjustment source
Contains customer-reported ATM adjustment case details supplied by Retail.
Scout ATM transaction source
Contains original ATM cash transaction information used for adjustment matching.
Table A
Subsequent upstream/source activity used to identify a newer load for a dispute.
Table B
Receiving-side activity used to validate whether subsequent activity has been received.
ATM rejected-data dataset
Stores rejected adjustment records and subsequent records, including the reprocessing flag.
Reconciliation output/control dataset
Stores or presents calculated status and operational tracking attributes.
 
4.1 Logical data flow
1. ATM adjustment rejection dataset
Previously rejected disputes and subsequent processing attempts
                        ↓
2. Latest-record identification
Select the latest record per DISPUTE_ID using LOAD_DT descending
                        ↓
3. Reprocessing eligibility
Evaluate the latest REPROCESSING_REQUIRED_FLAG
                        ↓
TABLE A
Identify subsequent upstream activity and next qualifying LOAD_DT
TABLE B
Validate receiving activity and capture receiving date
                        ↓
4. Reconciliation status calculation
Compare subsequent source/receiving activity with the reconciliation as-of date
                        ↓
5. Reconciliation report
Dispute status, batch summary, reprocessing flag, and Retail comments
                        ↓
5. Detailed reconciliation logic
5.1 Processing date / as-of date
The reconciliation run uses an as-of date to determine what activity should be considered available for that run. A subsequent Table A load date later than the as-of date is future activity and should not be treated as already received. A qualifying load date on or before the as-of date may be evaluated for receiving status.
As-of date
Next Table A load date
Interpretation
09/25/2026
09/24/2026
Subsequent source activity is available by the as-of date; check receiving activity.
09/25/2026
09/26/2026
Subsequent source activity is future-dated; Pending Processing.
09/25/2026
No subsequent load
No newer qualifying Table A activity identified.
 
5.2 Step 1 – Identify the latest rejected record per dispute
A dispute may appear in the rejection dataset more than once because it can be rejected, corrected, and submitted again in different processing cycles. The reconciliation process must evaluate the latest record rather than treating every historical row as a current item.
WITH ranked_rejects AS (
   SELECT
       r.*,
       ROW_NUMBER() OVER (
           PARTITION BY dispute_id
           ORDER BY load_dt DESC
       ) AS rn
   FROM atm_adjustments_rejected_data r
)
SELECT *
FROM ranked_rejects
WHERE rn = 1;
 
The ordering should be deterministic if multiple records for a dispute can share the same LOAD_DT. If that is possible, add a reliable tie-breaker such as a source sequence, timestamp, or unique record identifier.
5.3 Step 2 – Apply the reprocessing eligibility flag
The latest record's REPROCESSING_REQUIRED_FLAG determines whether the dispute remains in the active reconciliation population. Newly inserted rejection records default to YES. A latest value of NO indicates that Retail has confirmed no further reprocessing is required.
SEQUENCE IS CRITICAL
Rank all records first, select the latest record per dispute, and only then filter on the latest flag. Do not filter to YES before ranking. Otherwise an older YES row can reappear after a newer NO row is removed.
 
Dispute ID
Load date
Flag
Latest-state outcome
D1001
09/15/2026
YES
Historical record – not used as current state.
D1001
09/20/2026
YES
Historical record – not used as current state.
D1001
09/25/2026
NO
Latest record; exclude from active reconciliation and retain as exception.
 
5.4 Step 3 – Identify subsequent Table A activity
For each eligible dispute and relevant rejected load date, identify the next qualifying Table A load date. The key condition is that the Table A load date must be later than the rejected load date. This avoids matching the original rejected cycle to itself.
SELECT
   b.dispute_id,
   b.load_dt AS rejected_load_dt,
   MIN(a.load_dt) AS next_a_load_dt
FROM table_b b
LEFT JOIN table_a a
   ON a.dispute_id = b.dispute_id
  AND a.load_dt > b.load_dt
GROUP BY
   b.dispute_id,
   b.load_dt;
 
This is a conceptual pattern. The deployed query should use the correct anchor record and join keys from the actual process. In particular, confirm whether Table B is the rejection anchor and whether the source/receiving relationship is represented exactly as shown.
5.5 Step 4 – Validate subsequent receiving activity in Table B
Finding a later Table A record establishes that subsequent upstream activity exists; it does not by itself prove that the record has reached the receiving side. The reconciliation process therefore checks Table B for the corresponding subsequent activity. If Table A activity is available by the as-of date but the corresponding Table B record is absent, the dispute is Pending Receiving.
The matching condition should use the appropriate dispute and cycle/load attributes. Validate the exact join keys and whether a receiving load date must match the Table A load date or may be later, based on the production pipeline's behavior.
5.6 Step 5 – Assign reconciliation status
Status
Business definition
Decision rule
Pending Processing
A subsequent upstream record is expected in a future cycle.
Next qualifying Table A LOAD_DT is later than the as-of date.
Pending Receiving
Subsequent upstream activity exists, but receipt has not yet been confirmed.
Next qualifying Table A LOAD_DT is on/before the as-of date and corresponding Table B receipt is absent.
Completed Adjustment
No subsequent qualifying Table A activity is identified after the relevant rejected load date.
No qualifying next Table A load is found, subject to the process's as-of and completion rules.
Reprocessing Not Required
Retail has confirmed the item should not be reprocessed.
Latest REPROCESSING_REQUIRED_FLAG = NO; treated as an operational exception, not an ordinary calculated status.
 
IMPORTANT STATUS INTERPRETATION
Completed Adjustment, as described by the current reconciliation logic, means no subsequent qualifying Table A activity was identified. It should not be represented as proof that an adjustment was successfully applied in Scout unless a separate authoritative processing-success indicator confirms that outcome.
 
5.7 Step 6 – Capture first receiving date
Where a subsequent record is received, capture the first qualifying receiving load date for the dispute and relevant subsequent cycle. This supports operational traceability and helps answer when the item first appeared in the receiving process.
SELECT
   dispute_id,
   MIN(load_dt) AS first_received_load_dt
FROM qualifying_receiving_activity
GROUP BY dispute_id;
 
The qualifying_receiving_activity set must be limited to the relevant post-rejection activity. A MIN over all historical receiving rows could incorrectly return an older date.
5.8 Step 7 – Produce dispute-level and batch-level results
The report should show one current-state row per dispute for the active population, with separate visibility for latest records marked NO. Batch-level summaries should group by the relevant rejected load date and count latest dispute states rather than raw historical rows.
6. Reprocessing control and exception management
6.1 Flag behavior
Flag value
Meaning
Treatment
YES
Further processing or follow-up is required.
Keep in active reconciliation.
NO
Retail confirmed that further reprocessing is not required.
Exclude from active reconciliation; retain in exception reporting.
 
Newly inserted rejected records should default to YES. This default must not overwrite a manually maintained NO value on an existing record. The flag is a control for the latest dispute state, not a value to be reset unconditionally on every run.
6.2 Retail confirmation and auditability
A NO value should only be applied after Retail Operations provides confirmation through an approved operational communication. Retain the response date and comments, and preserve the supporting reference where the team's control standards permit. This reduces the risk of removing an item from follow-up without a documented reason.
6.3 Example of rerun behavior
Dispute ID
Load date
Flag
Expected result on next run
D2001
09/15/2026
YES
Historical row; do not reactivate if a newer row exists.
D2001
09/20/2026
NO
Latest state; excluded from active population and retained as exception.
 
6.4 Recommended exception attributes
Attribute
Purpose
DISPUTE_ID
Unique dispute identifier.
REJECTED_LOAD_DT
Relevant rejected processing/load date.
RECONCILIATION_STATUS
Calculated status for eligible records.
REPROCESSING_REQUIRED_FLAG
YES/NO operational reprocessing control.
FIRST_RECEIVED_LOAD_DT
First qualifying subsequent receiving date, where applicable.
RETAIL_RESPONSE_DATE
Date Retail provided its decision.
RETAIL_COMMENTS
Reason, investigation status, or disposition supplied by Retail.
LAST_UPDATED_DATE
Date the tracking record was last updated.
 
7. Reconciliation report design
7.1 Dispute-level detail
The detail section should allow a reviewer to trace an individual dispute from its rejected load through subsequent source/receiving activity and Retail disposition.
Dispute ID
Rejected load
Next A load
First received
Status
Reprocessing
D1001
09/15/2026
09/26/2026
—
Pending Processing
YES
D1002
09/15/2026
09/20/2026
—
Pending Receiving
YES
D1003
09/15/2026
—
—
Completed Adjustment*
YES
D1004
09/15/2026
—
—
Exception
NO
 
*Illustrative only: Completed Adjustment follows the current no-subsequent-Table-A-activity rule and is not, by itself, proof of successful Scout adjustment.
7.2 Batch-level summary
A batch summary should group disputes by rejected load date and show the number of latest disputes in each status. This makes it possible to identify a batch that remains outstanding—for example, a 55-dispute batch with no subsequent qualifying Table A activity.
Sample batch date
Total latest disputes
Pending Processing
Pending Receiving
Completed Adjustment
Flagged NO
09/15/2026
33
0
4
29
0
Illustrative batch
55
55
0
0
0
 
Counts above are examples from discussed scenarios, not production results. The batch summary should include batches with only NO exceptions so those batches do not disappear when the active YES population is filtered.
7.3 Recommended report columns
• Dispute ID and relevant transaction identifiers.
• Rejected load date and latest record load date.
• Next qualifying Table A load date.
• First qualifying Table B receiving date, when available.
• Reconciliation status.
• Reprocessing-required flag.
• Retail comments and response date.
• As-of date / reconciliation run date.
8. Retail Operations responsibilities
The report is intended to create a structured feedback loop. It does not replace Retail's investigation or correction process. Retail Operations should review the items presented and document the outcome against each applicable dispute ID in the same report.
Retail response
Expected action
Pending investigation
Keep the flag YES; provide comments and continue monitoring.
Awaiting additional information
Keep YES until the investigation is complete.
Ready for reprocessing
Keep YES and submit corrected data through the established process.
Reprocessing not required
Provide a reason and confirmation; update the latest flag to NO through the approved control.
Already resolved
Provide resolution details so the processing team can validate subsequent source/receiving activity.
 
8.1 Expected review steps
9. Review the dispute-level details in the reconciliation report.
10. Investigate outstanding adjustment records.
11. Validate whether each item is still under investigation or ready for another processing cycle.
12. Update comments for each applicable dispute ID in the same report.
13. Confirm whether reprocessing remains required.
14. Provide a documented explanation for any item that should be marked NO.
9. Technical controls and implementation considerations
Control
Implementation expectation
Latest dispute selection
Use ROW_NUMBER() partitioned by DISPUTE_ID and ordered by LOAD_DT descending.
Deterministic ranking
Add a tie-breaker if multiple rows can share the same LOAD_DT.
Eligibility evaluation
Apply the flag filter only after latest-record selection.
Default flag
Set YES for newly inserted rejection records.
Manual flag preservation
Do not reset a previously confirmed NO to YES during reruns.
Subsequent source activity
Use a strictly later load date than the relevant rejected load date.
As-of date
Do not classify future-dated activity as already available.
Receiving validation
Confirm corresponding Table B activity using approved join keys.
First receipt date
Calculate MIN only over qualifying post-rejection receiving activity.
Batch summary
Include active and NO-exception latest states where required.
Duplicate prevention
Count latest dispute state, not every historical row.
Source integrity
Keep original source/receiving transaction data unchanged by the tracking process.
 
9.1 Suggested validation scenarios
Test case
Input condition
Expected result
Future source load
Next A load date is after as-of date.
Pending Processing.
Source loaded, not received
Next A load date is on/before as-of date; no corresponding B receipt.
Pending Receiving.
No subsequent source record
No qualifying A load after rejected load date.
Completed Adjustment under current rule; do not infer successful Scout adjustment.
Latest flag NO
Older row is YES; latest row is NO.
Exclude from active population; retain as exception.
Latest flag YES
Older row is NO; latest row is YES.
Include in active population.
Duplicate dispute history
Multiple rows exist for one dispute.
Use one latest-state record.
Same load-date tie
Two records have same dispute and load date.
Use deterministic tie-breaker.
Exception-only batch
All latest records in a batch are NO.
Batch remains visible in exception summary.
 
10. Business benefits and success measures
• Improved visibility into the status and lifecycle of rejected ATM adjustment disputes.
• Earlier identification of items that remain pending with Retail or in the receiving process.
• Reduced manual comparison of historical rejection reports against later processing cycles.
• Clearer operational accountability through dispute-level comments and documented exception decisions.
• Controlled reprocessing that prevents confirmed exceptions from repeatedly appearing in active follow-up.
• Better historical traceability through rejected load dates, subsequent activity, and receiving dates.
• Stronger oversight of the completeness and accuracy of ATM adjustment information used by downstream CTR processing.
10.1 Suggested operational measures
• Count of active disputes by reconciliation status.
• Count and age of Pending Processing and Pending Receiving items.
• Count of latest disputes marked Reprocessing Required = NO.
• Number of disputes received after being reported to Retail.
• Number of batches with outstanding disputes.
• Age of oldest unresolved dispute, based on the relevant rejected load date.
11. End-to-end lifecycle summary
15. Customer performs an ATM cash transaction.
16. The ATM transaction is transmitted to Scout.
17. Customer reports a discrepancy and a Retail case is created.
18. Retail provides adjustment details.
19. The daily adjustment script attempts to match and adjust the original Scout transaction.
20. Unmatched records are stored as rejects and shared with Retail / CPC Operations.
21. The reconciliation process selects the latest record per dispute and evaluates its reprocessing flag.
22. The process compares subsequent Table A and Table B activity using the as-of date.
23. The process assigns Pending Processing, Pending Receiving, or Completed Adjustment to eligible records.
24. Retail reviews outstanding items, updates comments, and confirms whether reprocessing remains required.
25. The latest NO exceptions are excluded from active follow-up but remain visible in exception reporting.
26. Subsequent runs continue tracking eligible disputes until their reconciliation outcome changes or an approved exception is recorded.
OVERALL OUTCOME
The goal is not simply to identify rejected ATM adjustments. It is to ensure that each rejected adjustment has a traceable outcome, appropriate follow-up, and a documented operational decision.
 
12. Assumptions and items to validate before formal approval
This document consolidates the business process and reconciliation logic discussed. The following details should be confirmed against the production implementation before the document is treated as the final controlled specification:
• Confirm the physical table names and exact business meaning of Table A and Table B.
• Confirm which table is the authoritative anchor for the rejected load date in the production query.
• Confirm the exact join keys used to match subsequent Table A activity to Table B receiving activity.
• Confirm the deterministic tie-breaker for disputes with multiple records on the same LOAD_DT.
• Confirm whether Completed Adjustment is intentionally defined as no subsequent qualifying Table A record, or whether an additional successful-processing indicator is required.
• Confirm how the first receiving date is scoped to the relevant post-rejection cycle.
• Confirm the approved process and access controls for changing REPROCESSING_REQUIRED_FLAG to NO.
• Confirm whether the reconciliation output is a persisted control table, a generated report, or both.
• Confirm the exact as-of date offset used by the scheduled production run.
Appendix A. Illustrative SQL patterns
The snippets below illustrate key patterns only. They are not a replacement for the deployed SQL. Table names, join keys, filters, and status expressions must be aligned with the production implementation.
A1. Latest record per dispute
WITH ranked AS (
   SELECT
       r.*,
       ROW_NUMBER() OVER (
           PARTITION BY dispute_id
           ORDER BY load_dt DESC
       ) AS rn
   FROM atm_adjustments_rejected_data r
),
latest AS (
   SELECT *
   FROM ranked
   WHERE rn = 1
)
SELECT *
FROM latest;
 
A2. Filter active records after ranking
WITH ranked AS (
   SELECT
       r.*,
       ROW_NUMBER() OVER (
           PARTITION BY dispute_id
           ORDER BY load_dt DESC
       ) AS rn
   FROM atm_adjustments_rejected_data r
),
latest AS (
   SELECT *
   FROM ranked
   WHERE rn = 1
)
SELECT *
FROM latest
WHERE COALESCE(reprocessing_required_flag, 'YES') = 'YES';
 
Use the COALESCE default only if NULL is legitimately possible and the business rule explicitly treats NULL as YES. The preferred data-quality rule is to populate the flag on insert and prevent NULL values.
A3. Conceptual status expression
CASE
   WHEN reprocessing_required_flag = 'NO'
       THEN 'REPROCESSING NOT REQUIRED'
   WHEN next_a_load_dt > as_of_dt
       THEN 'PENDING PROCESSING'
   WHEN next_a_load_dt <= as_of_dt
        AND corresponding_table_b_record IS NULL
       THEN 'PENDING RECEIVING'
   WHEN next_a_load_dt IS NULL
       THEN 'COMPLETED ADJUSTMENT'
   ELSE 'REVIEW REQUIRED'
END AS reconciliation_status
 
The order of conditions is intentional: the manual NO exception is evaluated first. The final ELSE branch is a defensive control and should be mapped to the team's approved exception handling rather than silently discarded.

DATA ANALYSIS

ATM Adjustments Reconciliation

Analytical methodology, data preparation, matching logic, status derivation, and validation



1. Purpose of the data analysis
The data analysis determines the current disposition of ATM adjustment disputes previously rejected by the daily ATM adjustment process and referred to Retail Operations. It evaluates the latest rejected record for each dispute, determines whether the dispute remains eligible for reprocessing, identifies subsequent activity in the upstream and receiving datasets, and assigns a reconciliation status as of a defined processing date.

The analysis answers four questions: (1) Which rejected disputes remain eligible for follow-up? (2) Has a subsequent source record been loaded? (3) Has the corresponding receiving activity been observed? (4) Which disputes have been confirmed by Retail as not requiring reprocessing?

2. Analytical population and data sources
The rejected history discussed during development is maintained in COMP_DB_COLLAB.LAB_CTR_DA.ATM_ADJUSTMENTS_REJECTED_DATA. The ATM source/receiving datasets discussed include BARc_DB_COLLAB.LAB_FRAUD_NPI.ATM_ON_US_CASH_CLAIMS_CTR_REPORT and the related ATM_ON_US_CASH_CLAIMS dataset. Confirm the exact physical mapping of these objects to logical Table A and Table B against the production SQL before formal approval.

Source / logical dataset

Analytical role

Relevant attributes

ATM_ADJUSTMENTS_REJECTED_DATA

Rejected records and subsequent reprocessing attempts.

DISPUTE_ID, LOAD_DT, account number, transaction type/date, amount, REPROCESSING_REQUIRED.

Table A – subsequent source activity

Identifies the next qualifying upstream load for a dispute.

DISPUTE_ID, LOAD_DT and applicable transaction attributes.

Table B – receiving activity

Validates whether subsequent activity has been received.

DISPUTE_ID, LOAD_DT and applicable transaction attributes.

As-of date

Cutoff for determining whether activity is available or future-dated.

Reconciliation processing date.

 

The core analytical grain is one latest-state record per DISPUTE_ID. Historical records remain available for traceability but must not be counted as separate current disputes.

3. Data preparation and analytical sequence
3.1 Consolidate rejected records
The rejected history is populated from rejection-processing outputs. The implementation discussed combines the rejected-dispute DataFrame with the duplicate-count/rejected-record DataFrame, creates a temporary view, and appends the combined records to ATM_ADJUSTMENTS_REJECTED_DATA. Newly inserted records receive REPROCESSING_REQUIRED = 'YES' by default.

3.2 Identify the latest record per dispute
Because one dispute can appear in multiple processing cycles, records are ranked by DISPUTE_ID and LOAD_DT descending. The highest-ranked record represents the latest known state.

WITH ranked_rejects AS (
   SELECT r.*,
          ROW_NUMBER() OVER (
              PARTITION BY dispute_id
              ORDER BY load_dt DESC
          ) AS rn
   FROM COMP_DB_COLLAB.LAB_CTR_DA.ATM_ADJUSTMENTS_REJECTED_DATA r
),
latest_reject AS (
   SELECT * FROM ranked_rejects WHERE rn = 1
)
SELECT * FROM latest_reject;

 

If multiple records can share the same DISPUTE_ID and LOAD_DT, add a deterministic tie-breaker such as a source timestamp, sequence number, or unique record identifier.

3.3 Apply reprocessing eligibility
After selecting the latest record, evaluate REPROCESSING_REQUIRED. YES remains in the active reconciliation population. NO is excluded from active reprocessing analysis and tracked separately as an exception. Ranking must occur before filtering; otherwise an older YES record can incorrectly reappear after a newer NO record is filtered out.

Latest flag

Analytical treatment

YES

Include in active reconciliation and subsequent Table A/Table B analysis.

NO

Exclude from active follow-up; retain in a separate exception count/report.

NULL

Apply the approved data-quality rule; preferably prevent NULL through insert/update controls.

 

The NO value is a manual operational decision based on Retail confirmation. A later run must not reset an existing latest NO to YES. The YES default applies to new records and must not overwrite a previously established manual exception.

4. Subsequent activity analysis
4.1 Identify the next qualifying Table A load date
For each eligible dispute, identify the earliest Table A LOAD_DT strictly later than the relevant rejected LOAD_DT. MIN(LOAD_DT) identifies the next qualifying source cycle and prevents the original rejected cycle from being matched to itself.

SELECT r.dispute_id,
      r.load_dt AS rejected_load_dt,
      MIN(a.load_dt) AS next_a_load_dt
FROM active_latest_reject r
LEFT JOIN table_a a
 ON a.dispute_id = r.dispute_id
AND a.load_dt > r.load_dt
GROUP BY r.dispute_id, r.load_dt;

 

This is a conceptual pattern. Use the actual production anchor record and join keys. If matching requires account number, transaction date/type, or other attributes, include the approved keys to avoid linking unrelated activity.

4.2 Evaluate the as-of date
Compare the next Table A load date with the reconciliation as-of date. A future load date is not yet available for the current run. A load date on or before the as-of date is eligible for receiving validation.

As-of date

Next Table A load date

Interpretation

09/25/2026

09/26/2026

Future source activity; Pending Processing.

09/25/2026

09/24/2026

Source activity is available by cutoff; check Table B receipt.

09/25/2026

No qualifying date

No subsequent Table A activity identified.

 

4.3 Validate receiving activity in Table B
When the next qualifying Table A load date is on or before the as-of date, check Table B for corresponding receiving activity. If the expected receiving activity is not present, the dispute remains Pending Receiving. If receiving activity is present, capture the first qualifying receiving load date and evaluate whether another receiving/processing cycle remains outstanding under the deployed business rule. The exact Table A-to-Table B matching keys and treatment of an existing Table B record must follow the production query.

5. Reconciliation status derivation
Status

Data condition

Interpretation

Pending Processing

Next qualifying Table A LOAD_DT is later than the as-of date.

Next source load is future-dated and not yet available for this run.

Pending Receiving

Table A activity is available by the as-of date, but corresponding Table B receipt is not confirmed or the expected receiving cycle remains outstanding.

Upstream activity exists; receiving confirmation is pending.

Completed Adjustment

No subsequent qualifying Table A activity is identified after the relevant rejected load date.

No further qualifying source activity is identified under the current rule.

Reprocessing Not Required

Latest REPROCESSING_REQUIRED = NO.

Retail-confirmed exception; excluded from active follow-up and reported separately.

 

Completed Adjustment is a calculated outcome based on the absence of subsequent qualifying Table A activity. It is not, by itself, proof that an adjustment was successfully applied to the original Scout transaction. Successful application should be confirmed from an authoritative processing-success indicator if required.

6. First receiving date analysis
For disputes with qualifying receiving activity, capture the first relevant Table B LOAD_DT. Restrict the calculation to relevant post-rejection activity so an older historical receiving date is not returned.

SELECT dispute_id,
      MIN(load_dt) AS first_received_load_dt
FROM qualifying_post_rejection_table_b_activity
GROUP BY dispute_id;

 

This date supports traceability and aging analysis. It is different from the latest Table B load date: it identifies when the item first appeared in the receiving population.

7. Dispute-level and batch-level analysis
7.1 Dispute-level output
The detail output should contain one row per latest eligible dispute, including rejected load date, next qualifying Table A load date, first relevant receiving date, reconciliation status, reprocessing flag, and Retail comments where available.

Dispute ID

Rejected load

Next A load

First received

Status

Flag

D1001

09/15/2026

09/26/2026

—

Pending Processing

YES

D1002

09/15/2026

09/20/2026

—

Pending Receiving

YES

D1003

09/15/2026

—

—

Completed Adjustment*

YES

D1004

09/15/2026

—

—

Reprocessing Not Required

NO

 

*Illustrative records only. Actual output depends on source data and production logic.

7.2 Batch-level aggregation
Aggregate latest-state disputes by rejected LOAD_DT (or the approved batch/cycle proxy). Count disputes by status and show NO exceptions separately. Counts must be based on one latest-state row per dispute, not all historical rows.

Illustrative batch

Total

Pending Processing

Pending Receiving

Completed

NO exceptions

09/15/2026 example

33

0

4

29

0

Other discussed example

55

12

4

39

8*

 

*The 55 / 12 / 4 / 39 / 8 figures were discussed as illustrative population counts. Confirm whether NO is included in the total or presented in addition to it before publishing; avoid overlapping counts.

7.3 Recommended output attributes
• Dispute ID and relevant transaction identifiers.
• Rejected load date and latest record load date.
• Next qualifying Table A load date.
• First qualifying Table B receiving date, where available.
• Reconciliation status and reprocessing flag.
• Retail comments and response date.
• As-of date / reconciliation run date.
8. Data quality and validation analysis
• Uniqueness: latest-state dataset contains no more than one row per DISPUTE_ID.
• Load-date sequencing: NEXT_A_LOAD_DT is strictly later than the relevant rejected LOAD_DT.
• As-of date: future-dated source records are not classified as already available.
• Receiving validation: Table B matching uses approved keys and the relevant post-rejection cycle.
• Flag integrity: new records default to YES and existing latest NO values are not overwritten.
• Status completeness: every active eligible dispute receives an expected status or a visible review exception.
• Batch reconciliation: status counts reconcile to the latest eligible population, with NO exceptions shown separately and without double counting.
• Historical stability: reruns preserve manual exception decisions and historical records.
9. Analytical test scenarios
Test scenario

Expected result

Next A load is after the as-of date.

Pending Processing.

Next A load is on/before as-of date; corresponding B receipt absent.

Pending Receiving.

No later A load exists.

Completed Adjustment under current no-subsequent-activity rule.

Older row YES; latest row NO.

Latest state is NO; exclude from active population.

Older row NO; latest row YES.

Latest state is YES; include in active population.

Several historical rows exist for one dispute.

Count one latest-state dispute.

Multiple rows share dispute ID and load date.

Apply deterministic tie-breaker.

Batch contains only latest NO records.

Keep batch visible in exception summary.

 

10. Analytical output and operational use
The analysis produces a current-state view of eligible rejected ATM adjustment disputes and a separate view of Retail-confirmed exceptions. Operations can use the results to prioritize pending items, identify records awaiting receiving confirmation, review batch-level outstanding counts, and maintain a documented decision for disputes that do not require further reprocessing.

The analysis supports traceability over rejected ATM adjustments and oversight of data used in downstream CTR processing. It is a reconciliation and monitoring mechanism; it does not replace the adjustment process or independently certify regulatory filing decisions.

11. Assumptions to validate against production
• Confirm physical Table A and Table B names and their exact upstream/receiving roles.
• Confirm the production anchor record used for rejected LOAD_DT.
• Confirm all Table A-to-Table B matching keys and whether DISPUTE_ID alone is sufficient.
• Confirm the tie-breaker when multiple rows share DISPUTE_ID and LOAD_DT.
• Confirm whether Pending Receiving means no corresponding B record or a further receiving cycle remains outstanding.
• Confirm the exact production definition of Completed Adjustment.
• Confirm the as-of date offset used by the scheduled run.
• Confirm whether NO exception counts are included in or shown in addition to total batch counts.

