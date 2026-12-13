# SOP: weekly collections using the O2C workbook

**Who:** AR collector. **When:** every Monday, plus month end. **Time:** about 1 hour.
**File:** `output/O2C_Workbook.xlsx` (rebuild from fresh data: see README Quickstart).

## 1. Check the controls first (5 min)
1. Open the **Controls** sheet. The "Overall" cell must read **ALL PASS** (10 of 10).
2. If any control shows **FAIL**, do not send reminders yet. The figures may be wrong.
   - Roll-forward or aging tie-out failing: a payment or credit was posted without a
     matching invoice, or a formula range was cut. Raise it with the AR lead.
   - Currency, unknown customer or unknown invoice: fix the source record (master data
     or cash application), rebuild the workbook, check again.
   - Future-dated entry: confirm the posting date with whoever booked it.
   - Ledger status mismatch: the ledger shows an invoice as cleared while money is still
     owed (or the reverse). Report it; the invoice must not be dropped from collection.
3. Note the result and date in the team's control log.

## 2. Read the Weekly_Status sheet (5 min)
- Total open AR, past due %, collected this week, open disputes.
- Top 10 debtors: these customers get a call this week, whatever the bucket.
- Unapplied cash: overpayments sitting on the account. Ask the customer whether to refund
  or offset against the next invoice; never leave it unexplained past month end.

## 3. Work the Collector_Queue (40 min)
The queue lists every open item, oldest bucket first, then by EUR amount. Rows
61+ days past due are highlighted red.

| Bucket / flag | Action (column `next_action`) |
|---|---|
| Not due | Monitor only |
| 1-30 days | Reminder email with invoice copy |
| 31-60 days | Phone call to the customer's AP contact |
| 61-90 days | Call + second written reminder |
| 90+ days | Final notice; propose a credit hold to the credit manager |
| Dispute = Y | **No dunning.** Chase the internal owner (sales, logistics) instead |

For each contact, fill in `last_contact` (date) and `notes` (who, what was promised, next
date). Keep notes factual: "AP confirmed payment run 05-Dec", not "will pay soon".
Note: the queue re-sorts when the data changes, so copy the notes to the collections log
before rebuilding the workbook.

## 4. Disputes (10 min)
1. Open the **Disputes** sheet. Amber rows are open disputes; `age_days` shows how long
   each has been open.
2. Disputes older than 30 days: escalate to the owner's manager.
3. When a dispute is settled, the outcome is either a credit note (price, quantity,
   duplicate) or confirmation that the invoice stands (delivery proven). Record the
   resolution date in the source system; after the rebuild the invoice moves from the
   Disputed column back into its aging bucket.

## 5. Month end
Check the **AR roll-forward** block on Controls: opening AR + invoices - payments -
credits must equal closing AR (difference 0.00). Send the Aging total and the
Weekly_Status figures to the AR lead with the control result.
