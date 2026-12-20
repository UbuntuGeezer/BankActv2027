'// SetWFValsWidth.bas
'//---------------------------------------------------------------
'// SetWFValsWidth - Set column width on WF debit/credit columns.
'//		8/31/20.	wmk.	20:30
'//---------------------------------------------------------------

public sub SetWFValsWidth()

'//	Usage.	macro call or
'//			call SetValsWidths()
'//
'// Entry.	User in WellsF Fargo import sheet
'//
'//	Exit.	column C, D width set to 0.67" (1702)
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
	oDocument   = ThisComponent.CurrentController.Frame
	oDispatcher = createUnoService("com.sun.star.frame.DispatchHelper")

	'// set column width for C to 0.67" (1702)

	'// set up arguments for uno:GoToCell interface
	dim args1(0) as new com.sun.star.beans.PropertyValue
	args1(0).Name = "ToPoint"
	args1(0).Value = "$C$6"
	oDispatcher.executeDispatch(oDocument, ".uno:GoToCell", "", 0, args1())

	dim args2(0) as new com.sun.star.beans.PropertyValue
	args2(0).Name = "ColumnWidth"
	args2(0).Value = 1702
	oDispatcher.executeDispatch(oDocument, ".uno:ColumnWidth", "", 0, args2())

	'// set column width for D to 0.67" (1702)

	'// set up arguments for uno:GoToCell interface
'	dim args1(0) as new com.sun.star.beans.PropertyValue
	args1(0).Name = "ToPoint"
	args1(0).Value = "$D$6"
	oDispatcher.executeDispatch(oDocument, ".uno:GoToCell", "", 0, args1())
	oDispatcher.executeDispatch(oDocument, ".uno:ColumnWidth", "", 0, args2())

end sub		'// end SetWFValsWidth	8/31/20
'/**/
