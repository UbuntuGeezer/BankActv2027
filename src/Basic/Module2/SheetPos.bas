'// SheetPos.bas
'//---------------------------------------------
'// SheetPos - return sheet position 0-based
'//		5/15/20.	wmk.
'//---------------------------------------------
public function SheetPos() as integer

'//	Usage.	iVar = SheetPos()
'//
'// Entry.	user has selected a sheet
'//
'//	Exit.	iVar = sheet index (0-based)
'//
'//	Modification history.
'//	---------------------
'//	5/10/20.	wmk.	original code
'//	5/15/20		wmk.	bug fixes and documentation
'//

'//	local variables.

dim Doc as Object
'dim Sheet as Object
dim oSel as Object
dim oRange as Object
dim iSheetIx as integer

	'// code.

	Doc = ThisComponent
	oSel = Doc.getCurrentSelection()								'// mod051520
	oRange = oSel.RangeAddress										'// mod051520
	iSheetIx = oRange.Sheet											'// mod051520
'Sheet = Doc.Sheets(0)
'// Sheet.Index and Sheet.Pos and Sheet.Number don't work...

SheetPos = iSheetIx													'// mod051520

end function	'// end SheetPos function
'/**/
