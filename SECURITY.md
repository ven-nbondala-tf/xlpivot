# Security

## Reporting a vulnerability

Please report a security problem through GitHub's private vulnerability reporting: open the **Security** tab of this repository and choose **Report a vulnerability**. Do not open a public issue for it.

## What to know

`xlpivot.check` opens .xlsx files that other people send you. It limits what it reads from them:

- It refuses a file that has two parts with the same name.
- It refuses compression methods that Excel files do not use.
- It stops when one part, or the whole file, unpacks to more than 500 MB or 2 GB.
- It reads the workbook with openpyxl after removing the pivot parts, and does not run any code in the file.

`xlpivot.add` reads the source data you give it and writes the pivot parts. It does not read other files and does not open network connections.

Even so, treat files from people you do not trust with care, as with any spreadsheet.
