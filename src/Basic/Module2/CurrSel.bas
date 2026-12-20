'// CurrSel.bas
'//------------------------------------------------------------
'// CurrSel - Display information about current cell selection.
'//		8/31/20.	wmk.
'//------------------------------------------------------------
public sub CurrSel

'//	Usage.	macro call or
'//			call CurrSel
'//
'// Entry.	user has selected cell or range of cells in sheet
'//
'//	Exit.	msgbox displayed with cell range information in both index
'//         and name formats
'//
'//	Modification history.
'//	---------------------
'//	5/15/20		wmk.	original code
'// 8/31/20.	wmk.	correct mismatched paren in msgbox call
'//
'//	Notes. This demonstrates the use of service modules in the
'//		sun.star.table.<property> definitions to instantiate (via "new")
'//		objects that are relevant cell information; see XRay of the
'//		variable at runtime to expose the fields and methods within the
'//		scope of the source code definitions.
'//		Also note that the CellAddress property is null if a range is
'//     selected, rather than a single cell.

'//	local variables.

 dim Doc as object
 dim Controller as object
 dim oSheet as object
 dim oCell as object
 dim lStartRow, lEndRow as long
 dim lStartCol, lEndCol as long
 dim iStatus as integer
 dim iSheetIx as integer											'//	mod051520
 dim oRange as object
 dim sRange as string
 
 Dim CellRangeAddress As New com.sun.star.table.CellRangeAddress
 Dim CellAddress As New com.sun.star.table.CellAddress

	'// code.

	'// get info on which cell is active
	Doc = ThisComponent
	Controller = Doc.CurrentController
	oCell = Doc.getCurrentSelection()
	oSel = Doc.getCurrentSelection()								'//	mod051520
	oRange = oSel.RangeAddress										'//	mod051520
	iSheetIx = oRange.Sheet											'//	mod051520
	
	'// manipulate the CellAddress object (side illustration)
'CellAddress = Doc.GetCurrentSelection()	'// throws error
'// note: the following code only works if the CellAddress object is instantiated
'// using the Basic extension New with the com..table.CellAddress object
	CellAddress.Sheet = 0
	CellAddress.Row = 0
	CellAddress.Column =5

'oRange = Doc.getCurrentRange()			'// throws error
	oRange = oCell.RangeAddress				'// new test
	lStartRow = oRange.StartRow
	lStartCol = oRange.StartColumn
	sStartCol = fIdxToCol(lStartCol)
	lEndRow = oRange.EndRow
	lEndCol = oRange.EndColumn
	sEndCol = fIdxToCol(lEndCol)
	iStatus = msgbox("Indexed Selection Address"+CHR(13)+CHR(10)_
			+"RangeAddress: StartRow = "+lStartRow+CHR(13)+CHR(10)_         
			+"RangeAddress: StartColumn = "+lStartCol+CHR(13)+CHR(10)_
			+"RangeAddress: EndRow   = "+lEndRow+CHR(13)+CHR(10)_
			+"RangeAddress: EndColumn = "+lEndCol)
	iStatus = msgbox("Named Selection Address"+CHR(13)+CHR(10)_
			+"RangeAddress: StartRow = "+(lStartRow+1)+CHR(13)+CHR(10)_         
			+"RangeAddress: StartColumn = "+sStartCol+CHR(13)+CHR(10)_
			+"RangeAddress: EndRow   = "+(lEndRow+1)+CHR(13)+CHR(10)_
			+"RangeAddress: EndColumn = "+sEndCol)

	'// just for fun, instantiate a sheet object.
	oSheet = Doc.Sheets.getByIndex(iSheetIx)						'//	mod051520

'//--------------
'// next 3 lines throw an error....
'//sRange =oSheet.RangeDescriptor		'// this throws an error
'//istatus = msgbox("Selected range start: Row "+oRange.StartRow)
'//istatus = msgbox("Selected range: "+oRange.Properties)


'//oRange = Doc.SelRangeAddress			'// throws an error
'//---------------

'// note: with a range selected oCell does not have a CellAddress instance
'// must check to see if the pairs of RangeAddress values match before
'// using the CellAddress attribute
	if iStartRow = iEndRow & iStartCol = EndCol then  
		iStatus = msgbox(" Active cell is row: " + (oCell.CellAddress.Row+1)+CHR$(13)+CHR$(10) _
               + "             column: " + (oCell.CellAddress.Column+1))
	endif

'//oRange = oSheet.SelRangeAddress	'// throws error.. SelRangeAddress not in object
'// the following snippet forces selection to cell(4,4)
'oCell = oSheet.getCellByPosition(4,4)
'Controller.Select(oCell)

end sub	'// end CurrSel		8/31/20
'/**/
