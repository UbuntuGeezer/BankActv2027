'// SetCBRefWidth.bas
'//---------------------------------------------------------------
'// SetCBRefWidth - Set column width on CB reference column.
'//		10/28/23.	wmk.	06:58
'//---------------------------------------------------------------

public sub SetCBRefWidth()

'//	Usage.	macro call or
'//			call SetCBRefWidth()
'//
'// Entry.	User in CB import sheet
'//
'//	Exit.	column F width set to 0.8" (1702)
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'//	8/31/20.		wmk.	original code
'//
'//	Notes. <Insert notes here>
'//

'//	constants.

'//	local variables.
dim oDocument   as object
dim oDispatcher as object

	'// code.
	ON ERROR GOTO ErrHandler
	oDocument   = ThisComponent.CurrentController.Frame
	oDispatcher = createUnoService("com.sun.star.frame.DispatchHelper")

	'// set column width for F to 0.80" (2032)

	'// set up arguments for uno:GoToCell interface
	dim args1(0) as new com.sun.star.beans.PropertyValue
	args1(0).Name = "ToPoint"
	args1(0).Value = "$F$6"
	oDispatcher.executeDispatch(oDocument, ".uno:GoToCell", "", 0, args1())

	dim args2(0) as new com.sun.star.beans.PropertyValue
	args2(0).Name = "ColumnWidth"
	args2(0).Value = 3000		'// was 2032
	oDispatcher.executeDispatch(oDocument, ".uno:ColumnWidth", "", 0, args2())

NormalExit:
	exit sub

ErrHandler:
	msgbox( "In SetCBRefWidth - unprocessed error.")
	GOTO NormalExit

end sub		'// end SetCBRefWidth	10/28.
'/**/
