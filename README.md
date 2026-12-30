# Excel VBA invoice tracker

Excel desktop · VBA · UserForms

How should a register classify a late invoice when part of the amount has already been received?

**[Open interactive demo](https://sumukha355-lab.github.io/excel-vba-invoice-tracker/)** · Fictional data · No installation required

Test the payment rules for a fictional INR 1,000 invoice due five days ago. Use Reset to restore the starting values.

Browser simulation • JavaScript mirrors the VBA rules • Excel macros do not run here.

![Screenshot of the interactive example](screenshot.png)

## Sample output

![4 worked cases · Payment status rules](report.svg)

## Approach

The original tracker uses a UserForm to record receipts and update invoices. This extract isolates its status function and adds four checks that run in a blank workbook.

- Treat a fully covered positive invoice as paid.
- Give partial payment priority over the overdue label.
- Compare valid due dates against the current date when nothing has been received.

## What a reviewer can do

A payment of INR 400 against INR 1,000 leaves the status Partially Paid even after the due date. The register can show payment progress consistently. A separate ageing review is still needed for collections.

## Run the demonstration

1. Review [InvoiceStatus.bas](InvoiceStatus.bas) as text first. Use a blank workbook in desktop Excel.
2. Open the VBA editor, choose File → Import File and select InvoiceStatus.bas.
3. Open the Immediate window, place the cursor in CheckSample and press F5. Follow your organisation’s macro policy.
4. A failed assertion pauses execution. The expected completion message is “Four invoice status checks completed.”

The sample report shows expected cases from code inspection. The checks have not been run in Excel. The original workbook, forms and records are excluded.

## Try a change

In the VBA editor, change the partial receipt to 1000 and the corresponding expected status to Paid. Run CheckSample again.

## Scope

This is a focused extract of a larger local application. All examples are fictional. The figures illustrate the logic and do not represent employer results or measured business impact.
