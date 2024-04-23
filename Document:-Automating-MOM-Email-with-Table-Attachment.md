# AIM:
The aim of this VBA code is to automate the process of sending an email containing a table (MOM - Minutes of Meeting) to a list of recipients. The email should include the MOM table and a predefined email body. The list of recipients' email addresses is fetched from Sheet2 in the same Excel workbook.

**GitHub LINK** : [Auto MOM Mail](https://github.com/Gem-kabirS/Automation/blob/main/MOM%20Auto%20Mail)

# Process:
1. Initialize Variables:
* > OutlookApp: Object to create an Outlook application instance.
> * OutlookMail: Object to create a new email item.
> * ws: Worksheet object representing the main data sheet (Sheet1).
> * wsEmail: Worksheet object representing the email list sheet (Sheet2).
> * tbl: Object to store the MOM table.
> * tableName: String variable to construct the table name based on the current date.
> * EmailBody: String variable to store the email body.
> * LastRow: Long variable to store the last row number with data in Sheet2 Column A.
> * i: Loop variable for iterating through the rows of Sheet2.
2. Check Table Existence:
> * Check if a table with the constructed name (Table_YYYY_MM_DD) exists in Sheet1.
> * If the table does not exist, display a message box and exit the subroutine.
3. Copy Table Data:
> * If the table exists, copy the data from the MOM table.
4. Fetch Recipients:
> * Find the last row with data in Sheet2 Column A.
> * Concatenate all the email addresses from Sheet2 into a single string separated by semicolons.
5. Create Email:
> * Create a new email item using Outlook.
> * Set the email's To field to the concatenated list of recipients.
> * Set the email's subject to "Auto Email : MOM DD_MM_YYYY".
> * Set the email's body to the predefined text stored in EmailBody.
> * Display the email to allow manual review.
6. Paste Table into Email:
> * Wait for 2 seconds.
> * Paste the copied table data into the email body.
7. Send Email:
> * Wait for another 2 seconds.
> * Send the email to all recipients.
8. Clean Up:
> * Release the Outlook email and application objects.


# Instructions to Use:
1. Setup:
> * Ensure that the Excel workbook contains a sheet named Sheet1 with the MOM table.
> * Ensure that Sheet2 contains a list of email addresses in Column A.
2. Run the Code:
> * Open the VBA editor in Excel (Press Alt + F11).
> * Insert a new module (Right-click on any existing module -> Insert -> Module).
> * Paste the provided VBA code into the new module.
> * Run the code by pressing F5 or clicking on the Run button.
3. Review:
> * After running the code, review the emails in the Outlook Outbox to ensure everything is correct before sending.

# Prerequisites for Running the VBA Code:
1. Excel Workbook:
> * Save the Excel file in .xlsm format to enable macros.
2. Data Setup:
> * Create a table in Sheet1 named Table_YYYY_MM_DD containing the MOM details.
3. Email Recipient List:
> * Store recipient email addresses in Sheet2, Column A, each in a separate row.
4. VBA Environment:
> * Enable macros in Excel's Trust Center settings.
> * Open VBA editor (Alt + F11) and insert the provided code into a new module.
5. Email Client:
> * Ensure Microsoft Outlook is installed on your computer.
6. System Requirements:
> * The code is compatible with Microsoft Excel 2010 and newer versions.