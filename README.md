# Bank-Statement-Analyser-for-Audit
A Streamlit app that turns an Excel bank statement into a Client Query Sheet, listing the narrations that need an explanation from the client.

Features
Extracts a short narration from each transaction description (NEFT, RTGS, IMPS, UPI and others)
Totals credits, debits and transaction count for each narration
Lists narrations whose total credits or total debits reach the chosen limit (default ₹10,000)
Takes the bank name from the file name
Adds a blank Explanation from Client column
Downloads the result as an Excel file
Shows sample data and sample output on the app page
Input Format

Upload an .xlsx or .xls file. Only the first worksheet is read.

Required column	Accepted headings
Description	Description, Narration, Particulars, Remarks
Credits	Credits, Credit, CR Amount
Debits	Debits, Debit, DR Amount
The heading row must be within the first 40 rows.
Name the file after the bank, for example HDFC Bank.xlsx.
A sample template can be downloaded from the app.
Output Columns

Bank, Narration, Credits, Debits, Count, Explanation from Client

How It Works
Credits and debits are totalled separately and are not netted off.
Rows whose description is Total, Grand Total, Opening Balance or Closing Balance are skipped.
The app warns you about amounts it cannot read and counts them as 0.

Limitations
Narration extraction is rule-based. The same party written differently may appear on separate rows.
Review the output before sending it to a client.
