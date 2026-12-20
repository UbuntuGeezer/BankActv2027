'// RectVals.bas
'//--------------------------------------------------------
'// RectVals - Rectify values from bank download.
'//		wmk.	5/20/20.
'//--------------------------------------------------------

sub RectVals()

'//	Usage.	macro RectVals call or
'//			call RectVals
'//
'// Entry.	user has selected a cell/cells within a row
'//			row contains raw bank download data (see below)
'//
'//	Exit.	row data updated to match General Ledger row
'//			in accounting spreadsheet (see below)
'//	
'// Modification History.
'//	---------------------
'//	5/14/20.	wmk.	original code
'//	5/15/20.	wmk.	documentation; date field conversion added
'// 5/20/20.	wmk.	constants moved to publics
'//
'// Notes. Bank download has data in the following
'//	columns:
'//
'//	Date Description Debit Credit Account Ref
'//
'// if Credit column is negative, switch sign and leave in place
'//   else	switch sign and move to debit column
'//	set Debit and Credit number formats to x,xxx.00;(x,xxx.00)
'//	  which is number 118 in this sheet
'// the Ref column is centered
'// the Date column is changed from pure text "mm/dd/yyyy" to an
'//	  actual date value and right-justified


'// column index values and formatting.
'const COLDATE=0		'// Date - column A
'const COLTRANS=1	'// Transaction - column B
'const COLDEBIT=2	'// Debit - column C
'const COLCREDIT=3	'// Credit - column D
'const COLACCT=4		'// COA Account - column E
'const COLREF=5		'// Reference - column F
'const DEC2=118		'// number format for (x,xxx.yy)
'const MMDDYY=37		'// date format mm/dd/yy							'// mod051520
'const LJUST=1		'// left-justify HoriJustify						'// mod051520
'const CJUST=2		'// center HoriJustify								'// mod051520
'const RJUST=0		'// right-justify HoriJustify						'// mod051520


'// local variables.
 
Dim Doc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim lThisRow as long		'// current row selected on sheet

'//	XCell information objects (original line)
dim oCellDate as object		'// date of transaction
dim oCellTrans as object	'// transaction description
dim oCellDebit as object	'// debit amount
dim oCellCredit as object	'// credit amount
dim oCellAcct as object		'// COA account number
dim oCellRef as object		'// reference info

'// field data extraction objects (.Text or .Value) and strings
dim oDate as object			'// .Value field
dim oTrans as object		'// .Text field
dim oDebit as object		'// .Value field
dim oCredit as object		'// .Value field
dim oCreditT as object		'// .Text field
dim oAcct as object			'// .Text field
dim oRef as object			'// .Text field
dim sDebit as string
dim sCredit as string
dim sAcct as String			'// COA account field .String
dim sTrans as String		'// transaction field .String
dim sRef as String			'// reference field .String

dim sDate as String
dim dDate as double
dim lDateFormat as long		'// date format mm/dd/yy	

dim dCredit as double
'dim sCredit as String

'// code.

	Doc = ThisComponent
'XRay Doc
	oSel = Doc.getCurrentSelection()
	oRange = oSel.RangeAddress
'xRay oRange
	iSheetIx = oRange.Sheet
	oSheet = Doc.Sheets(iSheetIx)
'XRay oSheet

'// set row from selection information and extract date, transaction,
'// credit amount, and COA account number cells
	lThisRow = oRange.StartRow

'//--------------Debugging-------------------------
'msgbox("Current row: "+lThisRow)
'//--------------end Debugging---------------------

	oCellDate = oSheet.getCellByPosition( COLDATE, lThisRow)
	oCellTrans = oSheet.getCellByPosition( COLTRANS, lThisRow)
	oCellDebit = oSheet.getCellByPosition( COLDEBIT, lThisRow)
	oCellCredit = oSheet.getCellByPosition( COLCREDIT, lThisRow)
	oCellAcct = oSheet.getCellByPosition( COLACCT, lThisRow)
	oCellRef = oSheet.getCellByPosition( COLREF, lThisRow)

	'// extract and fix up date field								'//	mod051520
	oDate= oCellDate.Text			'// grab date field 			'//	mod051520
	sDate = oDate.String											'//	mod051520
	oDate.Value = DateValue(sDate)									'//	mod051520
	oDate.NumberFormat =  MMDDYY	'// mm/dd/yy format				'//	mod051520
	oCellDate.HoriJustify = RJUST	'// right-justify date			'//	mod051520

	'// extract credit field properties Text and Value
'XRay oCellCredit
	oCreditT = oCellCredit.Text
	sCredit = oCreditT.String
	dCredit = oCellCredit.getValue()

'//--------------Debugging-------------------------
'XRay oCredit
'msgbox("Credit field: "+dCredit+CHR(13)+CHR(10)_
'		+"Credit string: "+sCredit
'XRay oCreditT
'XRay oCreditT.Text
'//--------------end Debugging---------------------

	if dCredit < 0 then
		oCellCredit.setValue(-dCredit)
	else
		oCellDebit.setValue(dCredit)	'// move credit to debit
		oCreditT.String = ""
	endif

	oCellCredit.NumberFormat = DEC2
	oCellDebit.NumberFormat = DEC2

end sub		'// end RectVals
'/**/
