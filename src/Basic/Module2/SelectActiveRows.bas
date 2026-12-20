'// SelectActiveRows.bas
'//---------------------------------------------------------------
'// SelectActiveRows - Select active rows containing data.
'//		8/31/20.	wmk.
'//---------------------------------------------------------------

public sub SelectActiveRows()

'//	Usage.	macro call or
'//			call SelectActiveRows()
'//
'// Entry.	user in a spreadsheet with data in column "A", starting
'//			in cell $A$6
'//
'//	Exit.	cells $A$6 througn $A$n selected as though user highlighted
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'//	8/31/20.	wmk.	original code
'//
'//	Notes. SelectActiveRows will loop starting at $A$6 until a row is 
'// found with no data in column A
'//

'// local variables.
dim oDocument   as object
dim oDispatcher as object

Dim oDoc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim lThisRow as long		'// current row selected on sheet
dim oCell		As Object		'// current scan cell

'//	code.
	oDoc = ThisComponent
	oSel = oDoc.getCurrentSelection()
	oRange = oSel.RangeAddress
	iSheetIx = oRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)

	oDocument   = ThisComponent.CurrentController.Frame
	oDispatcher = createUnoService("com.sun.star.frame.DispatchHelper")


	'// move to cell $A$6
	dim args1(0) as new com.sun.star.beans.PropertyValue
	args1(0).Name = "ToPoint"
	args1(0).Value = "$A$6"

	oDispatcher.executeDispatch(oDocument, ".uno:GoToCell", "", 0, args1())

	'// loop looking ahead and advancing until empty cell found
	dim args2(0) as new com.sun.star.beans.PropertyValue
	args2(0).Name = "By"
	args2(0).Value = 1

	bMoreRows = true
	lCurrRow = 5		'// current row index at A6
	do while bMoreRows
		lCurrRow = lCurrRow + 1
		oCell = oSheet.getCellByPosition(0, lCurrRow)
		bMoreRows = (len(oCell.String) > 0)
		if bMoreRows then
			oDispatcher.executeDispatch(oDocument, ".uno:GoDownSel", "", 0, args2())
		endif	'// end next row has data conditional
	loop

end sub		'// end SelectActiveRows	8/31/20
'/**/
