'// fFixDateM.bas
'//--------------------------------------------------------------
'// fFixDateM - Fix dates in selected range from strings to dates.
'//		7/2/20.	wmk.	20:00
'//--------------------------------------------------------------

public function fFixDateM(poRange As Object) As Integer

'//	Usage.	iVal = fFixDateM( oRange )
'//
'//			oRange = CellRangeAddress in which to fix date fields
'//
'//	Entry.	bank items downloaded from bank web site
'//
'//	Exit.	date fields in selected range are changed from pure
'//			strings "mm/dd/yyy" to date values formatted mm/dd/yy
'//			and right-justified
'//
'// Modification History.
'//	---------------------
'//	7/2/20.		wmk.	original code; adapted from FixDateM
'//
'// Notes. FixDateM is a utility to fix date values that have been
'// imported from bank transaction download. When importing the .csv
'// download file, Calc sets the date as a text string, left-justified.
'// This sub/macro loops through the selected range and converts
'// the "mm/dd/yyy" date strings to date values, and right-justifies
'// them. The code that does this should also be added to RectVals
'// and RectValsM, the first-pass subs/macros for processing
'// imported bank transactions.

'// constants.
const COLDATE=0		'// Date - column A
'const COLTRANS=1		'// Transaction - column B
'const COLDEBIT=2	'// Debit - column C
'const COLCREDIT=3	'// Credit - column D
'const COLACCT=4		'// COA Account - column E
'const COLREF=5		'// Reference - column F
'const DEC2=118		'// number format for (x,xxx.yy)
const MMDDYY=37		'// date format mm/dd/y
'const LJUST=1		'// left-justify HoriJustify
'const CJUST=2		'// center HoriJustify
const RJUST=3		'// right-justify HoriJustify
'$

'// local variables.
dim iRetValue	As Integer	'// returned value
Dim oDoc As Object
Dim oSheet As Object
dim iSheetIx as integer
dim lThisRow as long		'// current row selected on sheet

'//	XCell information objects (original line)
dim oCellDate as object		'// date of transaction

'// field data extraction objects (.Text or .Value) and strings
dim oDate as object			'// .Value field
dim sDate as String

'// row processing variables; use to process selected area
dim i as long		'// loop counter
dim lStartRow as long
dim lEndRow as long


'// code.
	iRetValue = -1
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
	iSheetIx = poRange.Sheet
	oSheet = oDoc.Sheets.getByIndex(iSheetIx)

'// set row from selection information and extract date, transaction,
'// credit amount, and COA account number cells

	lStartRow = poRange.StartRow
	lEndRow = poRange.EndRow
	lRowCount = lEndRow-lStartRow

	for i = 0 to lRowCount

		lThisRow = lStartRow+i		'// set current row

'//--------------Debugging-------------------------
'msgbox("Current row: "+(lThisRow+1)
'//--------------end Debugging---------------------

		oCellDate = oSheet.getCellByPosition( COLDATE, lThisRow)
		oDate= oCellDate.Text			'// grab date field so can set number format
'
'		sDate = oDate.String
		sDate = oCellDate.String		'// text date
		oDate.Value = DateValue(sDate)
		oDate.NumberFormat =  MMDDYY	'// mm/dd/yy format
		oCellDate.HoriJustify = RJUST	'// right-justify date
	next i		'// end loop on rows

	iRetValue = 0			'// normal return
	
NormalExit:
	fFixDateM = iRetValue
	exit function
	
ErrorHandler:
	msgBox("fFixDateM - unprocessed error.")
	GoTo NormalExit

end function	'// end fFixDateM
'/**/
