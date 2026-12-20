'// WFPrepImport.bas
'//---------------------------------------------------------------
'// WFPrepImport - Prep Wells Fargo raw download for import.
'//		8/31/20.	wmk.	21:15
'//---------------------------------------------------------------

public sub WFPrepImport()

'//	Usage.	macro call or
'//			call WFPrepImport()
'//
'// Entry.	user in sheet with Wells Fargo raw download data
'//			(see Notes)
'//
'//	Exit.	sheet contents reformatted for import into Personal Accounting
'//
'// Calls.	SetActiveRows, FixDateM, FixTextM, RectValsM, InsRowM,
'//			SetWFDescWidth, SetWFValsWidth, SetWFAcctWidth
'//
'//	Modification history.
'//	---------------------
'//	8/31/20.		wmk.	original code
'//
'//	Notes. WF raw data has following fields
'//	date	transaction	amount	*	ref #
'//	'date	uppercase text		'*'	"check #, etc"
'//
'//	Method.
'// WF – insert 5 rows before first row, placing active data at A6
'// insert 2 columns before B to allow for description and debit
'// SetActiveRows
'// Move all descriptions from column F to column B; delete column F
'// run FixDateM to fix dates
'// run FixTextM to fix descriptions uppercase to lowercase
'// run RectValsM to fix amounts to all positive in proper columns;
'// run InsRowM to make double-entries
'// set column widths last to not lose selection while fixing data

'//	constants.
const	COL_DESC=1		'// description column index
const	COL_WFDESC=6	'// column G after new columns inserted

'//	local variables.
Dim oDoc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim lThisRow as long		'// current row selected on sheet
dim oCell		As Object		'// current scan cell
dim oActSel		As Object	'// active rows selection
dim oNewRange	As Object	'// active rows RangeAddress
'dim oMoveRange	As Object	'// move range spec for F to B

	'// code.
	oDoc = ThisComponent
	oSel = oDoc.getCurrentSelection()
	oRange = oSel.RangeAddress
	iSheetIx = oRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)

	'// insert 5 rows allowing headings space
	oSheet.Rows.insertByIndex(0, 5)
	
	'// insert column for debit
	oSheet.Columns.insertByIndex(COL_DESC, 2)
	
	'// use UNO to select rows to process by finding first blank row
	SelectActiveRows()
	oActSel = oDoc.GetCurrentSelection()

	'// set move range using currently selected rows
	'// move descriptions over to column B
	oNewRange = oActSel.RangeAddress
Dim oMoveRange As New com.sun.star.table.CellRangeAddress
	oMoveRange.Sheet = oNewRange.Sheet
	oMoveRange.StartColumn = COL_WFDESC
	oMoveRange.EndColumn = COL_WFDESC
	oMoveRange.StartRow = oNewRange.StartRow	'// start at index 5
	oMoveRange.EndRow = oNewRange.EndRow
Dim oCellAddress As New com.sun.star.table.CellAddress
	oCellAddress.Sheet = oMoveRange.Sheet
	oCellAddress.Column = COL_DESC				'// set target cell
	oCellAddress.Row = oMoveRange.StartRow
	oSheet.moveRange(oCellAddress, oMoveRange)
	
	'// fix date fields
	FixDateM()
	
	'// fix text fields
	RectTextM()
	
	'// rectify values into debit/credit
	RectValsM()
	
	'// insert rows for double-entries
	InsRowM()
	
	'// insert row 0 column headings
	'InsWFColHeadings()

	'// set description column width to 4.0"
	SetWFDescWidth()

	'// set values column widths to 0.67"
	SetWFValsWidth()
	
	'// set account column width to 0.67"
	SetWFAcctWidth()
	
	'// set ref column width to 0.8"
	SetWFRefWidth()
	
NormalExit:
	exit sub
	
end sub		'// end WFPrepImport	8/31/20
'/**/
