'// SetWFColHeadings.bas
'//---------------------------------------------------------------
'// SetWFColHeadings - Set WF column headings.
'//		8/31/20.	wmk.	21:30
'//---------------------------------------------------------------

public sub SetWFColHeadings()

'//	Usage.	macro call or
'//			call SetWFColHeadings()
'//
'// Entry.	User in WellsF Fargo import sheet
'//
'//	Exit.	column headings set
'//			Date Description Debit Credit Account Ref
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'//	8/31/20.		wmk.	original code
'//
'//	Notes.

'// constants.
'// column index values and formatting.
const COLDATE=0		'// Date - column A
const COLTRANS=1	'// Transaction - column B
const COLDEBIT=2	'// Debit - column C
const COLCREDIT=3	'// Credit - column D
const COLACCT=4		'// COA Account - column E
const COLREF=5		'// Reference - column F
'const DEC2=118		'// number format for (x,xxx.yy)
'const MMDDYY=37		'// date format mm/dd/yy						'// mod051520
const LJUST=1		'// left-justify HoriJustify						'// mod051520
const CJUST=2		'// center HoriJustify								'// mod051520
const RJUST=0		'// right-justify HoriJustify						'// mod051520
const ROW_HEADER=4	'// headings row index

'// local variables.
 
Dim oDoc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim lThisRow as long		'// current row selected on sheet
dim oCell	As Object		'// cell working on

	'// code.
	oDoc = ThisComponent
	oSel = oDoc.getCurrentSelection()
	oRange = oSel.RangeAddress
	iSheetIx = oRange.Sheet
	oSheet = ODoc.Sheets(iSheetIx)

	'// set column headings.
	oCell = oSheet.getCellByPosition(COLDATE, ROW_HEADER)
	oCell.String = "Date"
	oCell.HoriJustify = CJUST
	oCell = oSheet.getCellByPosition(COLTRANS, ROW_HEADER)
	oCell.String = "Description"
	oCell.HoriJustify = LJUST
	oCell = oSheet.getCellByPosition(COLDEBIT, ROW_HEADER)
	oCell.String = "Debit"
	oCell.HoriJustify = RJUST
	oCell = oSheet.getCellByPosition(COLCREDIT, ROW_HEADER)
	oCell.String = "Credit"
	oCell.HoriJustify = RJUST
	oCell = oSheet.getCellByPosition(COLACCT, ROW_HEADER)
	oCell.String = "Account"
	oCell.HoriJustify = CJUST
	oCell = oSheet.getCellByPosition(COLREF, ROW_HEADER)
	oCell.String = "Ref"
	oCell.HoriJustify = CJUST

end sub		'// end SetWFColHeadings	8/31/20
'/**/
