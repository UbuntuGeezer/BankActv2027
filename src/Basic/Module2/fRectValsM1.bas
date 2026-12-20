'// fRectValsM1.bas
'//--------------------------------------------------------
'// fRectValsM1 - Rectify values from bank download.
'//		10/23/26.	wmk.
'//--------------------------------------------------------

public function fRectValsM1(poRange As Object) As Integer

'//	Usage.	iVar = fRectValsM( oRange )macro RectValsM call or
'//
'//			oRange = range of bank transaction download cells
'//
'// Entry.	user has selected a cell/cells within a row or rows
'//			each row contains raw bank download data (see below)
'//			that has been processed to have fields in the following
'//			order:
'//			Date  Description  Debit  Credit  Account  Reference
'//			This function takes the values from the Credit column
'//			and processes them as follows:
'//			if the value is +, it is moved to the Debit column
'//			if the value is -, it is inverted and stays in Credit col
'//
'//	Exit.	row amount fields updated in to match General Ledger row
'//			in accounting spreadsheet (see below)
'//
'// Modification History.
'//	---------------------
'//	7/2/20.		wmk.	original code; adapted from RectValsM
'// 2/11/22.	wmk.	mod to get number format from format of cell ToDo.E4.
'//
'// Notes. This is the third pass through the date. Prior to this,
'// the WFImport or ChaseImport macro will have run fFixDateM and
'//	fRectTextM to correct the date fields from strings, and convert
'// the transaction descriptions to lower case with max length 50 chars.
'// The Chase bank raw data has data in the following columns:
'//	Details Date Description   Amount  Type  Balance  Reference
'//
'// The Wells Fargo bank raw data has the following columns:
'//	Date	Amount	*	Reference	Description
'//
'//	The bank data needs to be extracted to a separate sheet with the
'//	following columns
'//
'//	Date Description Debit Credit Account Ref
'//
'//	This version loops through all selected rows, rectifying values
'//
'// if Credit column is negative, switch sign and leave in place
'//   else	switch sign and move to debit column
'//	set Debit and Credit number formats to x,xxx.00;(x,xxx.00)
'//	  which is number 118 in this sheet
'// the Ref column is centered
'// the Date column is changed from pure text "mm/dd/yyyy" to an
'//	  actual date value and right-justified

'// constants.

'// column index values and formatting.
'const COLDATE=0		'// Date - column A
'const COLTRANS=1	'// Transaction - column B
const COLDEBIT=2	'// Debit - column C
const COLCREDIT=3	'// Credit - column D
'const COLACCT=4		'// COA Account - column E
const COLREF=5		'// Reference - column F
'const DEC2=118		'// number format for (x,xxx.yy)
'const MMDDYY=37		'// date format mm/dd/yy							'// mod051520
'const LJUST=1		'// left-justify HoriJustify						'// mod051520
const CJUST=2		'// center HoriJustify								'// mod051520
const RJUST=0		'// right-justify HoriJustify						'// mod051520
const DEC2=118		'// decimal with 2 places to right

'// local variables.
 
Dim oDoc As Object
Dim oSheet As Object
dim iSheetIx as integer
dim lThisRow as long		'// current row selected on sheet

'//	XCell information objects (original line)
dim oCellDebit as object	'// debit amount
dim oCellCredit as object	'// credit amount

'// field data extraction objects (.Text or .Value) and strings
dim oDebit as object		'// .Value field
dim oCredit as object		'// .Value field
dim sDebit as string
dim sCredit as string
dim dCredit as double

dim oCellDate	As Object	'// date cell
dim sDate as String
dim dDate as double
dim lDateFormat as long		'// date format mm/dd/yy	

dim oCellRef	As Object	'// reference cell
dim oRef as object			'// .Text field

'// row processing variables; use to process selected area
dim i as long		'// loop counter
dim lStartRow as long
dim lEndRow as long
dim lRowCount As Long												'// mod060820

	'// code.
	iRetValue = -1
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
	iSheetIx = poRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)

'// set row from selection information and extract date, transaction,
'// credit amount, and COA account number cells

	lStartRow = poRange.StartRow
	lEndRow = poRange.EndRow
	lRowCount = lEndRow-lStartRow

	'// Check that data has been moved by looking at column 0.					'// mod051520
	'// look for "" "DEBIT" "CHECK" "DSLIP" OR "CREDIT" and bail out			'// mod051520
																				'// mod051520
	oCellDate = oSheet.getCellByPosition( COLDATE, lStartRow)				'// mod051520
	sDate = oCellDate.String											'// mod052020

		'// following code only needed for Chase download data.
		if sDate = "DEBIT"  OR sDate = "DSLIP" OR sDate = "CHECK" OR _		
		 sDate = "CREDIT" then													'// mod051520
			msgbox("Sheet still in Chase Bank download column order!"+CHR(13)+CHR(10)_
				+ "Move data to new sheet, eliminating 'Details' column.")		'// mod051520
			exit function															'// mod051520
		endif	'// end not re-ordered error check								'// mod051520
		
	'// get NumberFormat from "ToDo" cell E4
dim oToDoSheet	AS Object
dim oSheetCell	AS Object
dim iNunFormat	AS Integer
	oToDoSheet = oDoc.Sheets.getByName("ToDo")
	oSheetCell = oToDoSheet.getCellByPosition(4,3)
	iNumFormat = oSheetCell.NumberFormat
		
	for i = 0 to lRowCount
		lThisRow = lStartRow+i		'// set current row

		'// extract credit field properties Text and Value
		oCellCredit = oSheet.getCellByPosition(COLCREDIT, lThisRow)
		oCellDebit = oSheet.getCellByPosition(COLDEBIT, lThisRow)
		oCellRef = oSheet.getCellByPosition(COLREF, lThisRow)
		sCredit = oCellCredit.String

		'// check for nonblank entry; if blank skip
		if sCredit <> "" then

			dCredit = oCellCredit.getValue()

			'// initial values are in the Credit column.
			'// standard accounting; debits are -, credits are +.
if 1=1 then
			if dCredit > 0 then
				oCellCredit.setValue(dCredit)
				oCellDebit.String = ""
			else
				oCellDebit.setValue(-dCredit)	'// move credit to debit column
				oCellCredit.Text.String = ""	'// clear credit column
			endif	'// end dCredit <0
endif

if 1=0 then
			if dCredit >= 0 then
				oCellDebit.setValue(dCredit)	'// move credit to debit column
				oCellCredit.Text.String = ""	'// clear credit column
			endif
endif
			oCellCredit.NumberFormat = iNumFormat
			oCellDebit.NumberFormat = iNumFormat
		endif	'// end sCredit <> "" conditional

		'// center reference field and format/right-justify date
		oCellRef.HoriJustify = CJUST	'// center reference field

	next i		'// end loop on rows

	'// set Debit column width
	oSheet.Columns(COLDEBIT).Width = 2286	
	iRetValue = 0		'// normal return
	
NormalExit:
	fRectValsM1 = iRetValue
	exit function
	
ErrorHandler:
	msgBox("fRectValsM1 - unprocessed error.")
	GoTo NormalExit
	
end function		'// end fRectValsM1		10/23/26.
'/**/
