'// SheetExists.bas
'//----------------------------------------------------
'// SheetExists - Determine if sheet exists (no params)
'//		wmk. 5/11/20.
'//----------------------------------------------------
public function SheetExists() as boolean

'//	Usage.	bVar = SheetExists()
'//
'// Entry.	sheet named "Sheet 1" should exist for true
'//
'//	Exit.	bVar = true if "Sheet 1" exists
'//				   false otherwise
'//
'//	Modification history.
'//	---------------------
'//	5/10/20		wmk.	original code
'//	5/15/20.	wmk.	documentation
'//
'//	Notes. Can be modified to accept string parameter and determine
'//	if sheet exists.

'//	local variables.

dim Doc as Object

	'// code.

	Doc = ThisComponent
	SheetExists = Doc.Sheets.hasByName("Sheet1")

end function '// SheetExists
'/**/
