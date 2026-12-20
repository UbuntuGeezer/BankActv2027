'// CellMovementDemo.bas
public sub CellMovementDemo()

'// Local variables.
dim oDoc		As Object
dim oSel		As Object
dim oRange		As Object
dim iSheetIX	As Integer
dim oSheet		As Object
dim oCell		As Object

'// Code.
	ON ERROR GOTO ErrorHandler
	'// set up sheet object.
	oDoc = ThisComponent
	oSel = oDoc.getCurrentSelection()
	oRange = oSel.RangeAddress
	iSheetIx = oRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)
	oCell = oSheet.getCellByPosition(0,1)	'// get A2
	msgbox("A2 contains " & oCell.String)
	oSheet.Rows.insertByIndex(1, 1)	'// insert new row
	oCell = oSheet.getCellByPosition(0,1)
	msgbox("A2 contains " & oCell.String)
	
	
NormalReturn:
	exit sub

ErrorHandler:
	msgbox("CellMovment - unprocessed error.")
	sRetVal = ""
	GOTO NormalReturn

end sub			'// end CellMovement
'/**/
