CB formatted tables
Quick part and autoinsert macro

Sort text (not tables)
Macro

Add borders
Macro

Select the next table
Macro (ALT + 5 on numeric keypad with num lock off to select entire table)

Move to next table
Macro (ALT+CTRL+Home to select browsing object)

Apply properties to all tables in a document
Macro (column widths, row heights, etc.)

Select all tables and apply a style
Macro (sample code apply a style from Design ribbon)
Change font size using "tbl.Range.Font.Size = n"
Sub ApplyTableStyle()
     Dim tbl As Table
     For Each tbl In ActiveDocument.Tables
         tbl.Style = "Medium Shading 2 - Accent 1"
     Next
 End Sub

