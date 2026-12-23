Description:
A Python tool designed to extract and consolidate data from multiple Excel files into a single CSV file.
The program filters records based on numerical values in the first column and processes date and time information before exporting the data.

Features:
-Select multiple Excel files through a graphical interface.
-Extract data from Excel worksheets.
-Filter records based on the first column.
-Separate date and time values into individual fields.
-Export processed records to a CSV file.
-Append data to an existing CSV file or create a new one.

Technologies:
-Python
-Tkinter
-OpenPyXL
-CSV module

Notes:
The program processes .xlsx files and exports records whose first column contains a numerical value. Existing CSV files are not overwritten; new records are appended.
