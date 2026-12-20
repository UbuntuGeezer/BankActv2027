'// SetWFDescWidth.bas
'//---------------------------------------------------------------
'// SetWFDescWidth - Set column width on WF description column.
'//		8/31/20.	wmk.	12:30
'//---------------------------------------------------------------

public sub SetWFDescWidth()

'//	Usage.	macro call or
'//			call SetPhoneWidths()
'//
'// Entry.	User in WellsF Fargo import sheet
'//
'//	Exit.	column B width set to 4.0" (10160)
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

	'// set column width for B to 4.0" (10160)

	'// set up arguments for uno:GoToCell interface
	dim args1(0) as new com.sun.star.beans.PropertyValue
	args1(0).Name = "ToPoint"
	args1(0).Value = "$B$6"

	oDispatcher.executeDispatch(oDocument, ".uno:GoToCell", "", 0, args1())


rem ----------------------------------------------------------------------
'dim args1(0) as new com.sun.star.beans.PropertyValue
	args1(0).Name = "ColumnWidth"
	args1(0).Value = 10160

	oDispatcher.executeDispatch(oDocument, ".uno:ColumnWidth", "", 0, args1())

end sub		'// end SetWFDescWidth	8/31/20
'/**/
