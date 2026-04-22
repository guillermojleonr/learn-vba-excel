# Excel Tips and Tricks

Discover Protected Cells  
To know which cells are protected and which are not in a sheet: Select all cells > Conditional Formatting by cell value, formula: `=CELL("PROTECT",A1)`

Operate Only with Filtered List Data  
`=SUBTOTAL(9,E12:E34)`

Protect or Hide Formulas in a Sheet  
Method 1: Select cells > Format Cells > Protection > Hidden. Then protect the sheet with a password and the formulas will not appear.

Remove Formulas from a Sheet  
1. Save as .CSV sheet by sheet.  
2. Copy and paste as values in another sheet.

SUMIF and SUMIFS

Method to Compare Two Columns  
Compare two columns; if there are matches in both, place a value in the destination cell, the value will be located in the row of the first column.  
`=IF(COUNTIF(B$1:B$100,A1)>0,C1,"")`  
`=IF(COUNTIF(I:I,C560)>0,"EC-4","")`

Search and Filter Wildcards  
? (question mark): a single character  
For example, Gr?cia will search for "Gracia" and "Grecia"

* (asterisk): Any number of characters  
For example, *este will search for "Nordeste" and "Sudeste"

~ (tilde) followed by ?, *, or ~: A question mark, an asterisk, or a tilde  
For example, fy06~? will search for "fy06?"

Input Mask  
EXAMPLE:  76778897-8   = 76.778.897-8  
`=CONCATENATE(MID(A2,1,2),".",MID(A2,3,3),".",MID(A2,6,3),"-",MID(A2,10,1))`

Data Validation with Dropdown List  
Data tab > Data Validation > List > Add the list items.

Convert a Number to Words

Paste Values in Filtered Rows  
Using the ASAP UTILITIES RANGE > COPY AND PASTE INTO VISIBLE CELLS utility.  
Using the "Go To Special" command, you can select specific cells and copy only those cells.

Location of the Personal Macro Workbook  
`C:\Users\guill\AppData\Roaming\Microsoft\Excel\XLSTART\PERSONAL.XLSB`

Calculate a Time Delta (Hours)  
Google has added a new number format called Duration. Set your start and end fields to Format -> Number -> Time and your calculation field to Format -> Number -> Duration.  
Once you have done that, you can subtract the fields to get the difference as Stefano Palazzo noted in his answer.

Trace Precedents and Dependents Using an Auxiliary Formula (Excel)  
To trace precedents for multiple cells, the following steps can help you:  
1. Enter equal sign = into a blank cell, and then click the top left corner of the worksheet to select the whole sheet.  
2. Press Enter, and a warning message will pop up.  
3. Click OK to close it, and a 0 is displayed in the cell. Select it, then click Formulas and click Trace Precedents twice; all the precedents of the corresponding cells have been traced at once.

How can VBA scripts be developed while maintaining code security?

There are two aspects to security:  
- Protecting the code from being viewed/copied  
- Protecting the code from being used without authorization

There are different solutions for each situation.

We create a VBA project in a .xlam file that serves as a library of procedures, share this file via GDRIVE with the client, and the client places it anywhere on their GDRIVE for WINDOWS. This project must be password protected so it cannot be viewed.

The client can always copy the file to their local disk, but as long as it is password protected, they cannot view it. However, with that copy, they can use the library if they know the names of the procedures, which they can find by reviewing the calls in their local projects.

The only way to avoid this is to include a code segment within each procedure of our library that requires a password to execute the procedure.

How can VBA code be protected from being viewed?

VBA Editor > Tools > Project Properties > Protection.

How to protect the code from being used without authorization?

It is important to always write the code at the module level in a .xlam file. Access is shared with the client via Gdrive. This file contains all the necessary procedures to operate in all the client's spreadsheets.

There are two types of files:  
- Static file: The client uses a single file for the operation; the file does not change, it is always the same.  
- Dynamic spreadsheet: The client always uses a different file for the operation, for example, a report generated daily in a new Excel file.

In both cases, the procedures from our .xlam library can be executed. The only difference is that for a static file, the library is imported into the same VBA project of the file to be operated on, while for a dynamic file, the library is imported into the VBA project of the personal macro workbook.

Change the Name of the VBA Project in the .xlam Library

Before doing anything, we must change the name of the VBA project in our .xlam library, because the default name is “VBAProject” and this causes conflicts with the project name where we are going to import the library.

Open VBA editor > Select project > Tools > Project Properties

Import the library. There should be no name conflicts unless there are conflicts with module names or other object libraries.

Open VBA editor > Select project > Tools > References > Browse.

If we want to execute a function or procedure bound to an object, for example, a sheet or a workbook, we must create a Sub procedure that calls the library procedure. If we want the procedure to run on an event, we must declare a procedure, with the appropriate syntax, that responds to that event, as we would normally do.

The syntax for the call is `Call LibraryName.Procedure()`, obviously if arguments are needed, they are passed.

When the contract ends, access is withdrawn and the file in GDrive is deleted. However, as mentioned before, this does not prevent the client from having made a copy of the library.

How can formulas be protected?  
By hiding them and protecting the sheet. However, they cannot be removed remotely unless you have control over the entire file.