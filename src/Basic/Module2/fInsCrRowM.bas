'// fInsCrRowM.bas
'//---------------------------------------------------------------
'// fInsCrRowM - Insert credit accounting entry row above all rows selected.
'//		10/28/23.	wmk.	16:14
'//---------------------------------------------------------------

public function fInsCrRowM(poRange As Object, pnCOAValue as Integer) As Integer

'//	Usage.	iVar = fInsRowM(oRange, nCOAValue)
'//
'//			oRange = CellRangeAddress of imported credit transactions
'//			nCOAValue = COA account to set in transactions
'//
'// Entry.	user has selected a range of cells in desired row(s) to duplicate
'//			forming double entry transaction compatible with General Ledger
'//			account sheet (see Notes)
'//
'//	Exit.	New row added above current row with information from
'//			columns A, B, D, E, and F duplicated in new row with
'//			cell content from original A and B duplicated in new A and B
'//			cell content from original D duplicated in new C
'//			cell content from original E moved to new E
'//			original cell content in new E replaced with "2041"
'//			cell content from original F duplicated in new F
'//
'//	Modification history.
'//	---------------------
'// 10/27/23.	wmk.	bug fix where + values (payments) are inserting 2 rows
'//				 for a total of 3.
'// Legacy mods.
'// 10/26/22.	wmk.	fix account # and date issues.
'// 11/8/22.	wmk.	add COA value as passed parameter for supporting FirstBankcard
'//				 and Southwest Visa.
'// Legacy mods.
'//	7/3/20.		wmk.	adapted to function from InsRowM sub
'//	5/14/20		wmk.	adapted from InsRow to handle multiple entries
'//	5/15/20		wmk.	bug fix lInsertRow misspelled in oCellRef getbyindex
'//						add code to shift transaction string to lowercase
'//	5/16/20.	wmk.	bug fixes; if row above has centered fields, newly added
'//						row gets centered fields so force correct alignment
'//						on new line fields; truncate maximum transaction length
'//						by adding new constant and setting length; fix bug
'//						where new account number being set to value 0 if empty
'//	6/8/20.		wmk.	vars added to dims to comply with EXPLICIT
'//
'//	Notes. This emulates the process of taking banking expense
'// transactions and creating double entries for use in the
'// Alpha Clean accounting spreadsheet. This will ultimately
'//	enable downloading of transactions from the bank and batching
'// Buglist: setting 0 in new account field value; not shifting old
'// transaction field to lowercase; for debit entry should insert new
'// line below and increment by 3 next pass
'// them into the accounting system.
'// Column A=date, B=transaction, C=debit (deposit) D=credit (withdrawal)
'//		   E=COA account F=reference
'//

'// column index values for accessing information.

const COLDATE=0		'// Date - column A
const COLTRANS=1	'// Transaction - column B
const COLDEBIT=2	'// Debit - column C
const COLCREDIT=3	'// Credit - column D
const COLACCT=4		'// COA Account - column E
const COLREF=5		'// Reference - column F

'// cell formating constants.

const DEC2=118		'// number format for (x,xxx.yy)
const MMDDYY=37		'// date format mm/dd/y
const LJUST=1		'// left-justify HoriJustify
const CJUST=2		'// center HoriJustify
const RJUST=0		'// right-justify HoriJustify
const MAXTRANSL=50	'// maximum transaction text length

'// local variables.
 
Dim oDoc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim lThisRow as long		'// current row selected on sheet
dim iRetValue	As Integer	'// returned value

'//	XCell information objects (original line)
dim oCellDate as object		'// date of transaction
dim oCellTrans as object	'// transaction description
dim oCellDebit as object	'// debit amount
dim oCellCredit as object	'// credit amount
dim oCellAcct as object		'// COA account number
dim oCellRef as object		'// reference info

'// XCell information objects ( new line)
dim oCellDateB as object	'// date of transaction
dim oCellTransB as object	'// transaction description
dim oCellDebitB as object	'// debit amount
dim oCellCreditB as object	'// credit amount
dim oCellAcctB as object	'// COA account number
dim oCellRefB as object		'// reference info

'// field data extraction objects (.Text or .Value) and strings
dim oDate as object			'// .Value field
dim oTrans as object		'// .Text field
dim oDebit as object		'// .Value field
dim oCredit as object		'// .Value field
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

'//	CellRange content variables.
dim lStartRow as long
dim lStartCol as long
dim sStartCol as string
dim lEndRow as long
dim lEndCol as long
dim sEndCol as string
dim	lNewRow as long
dim lOldRow as long
dim lInsertRow as long

'// transaction lowercase conversion vars.							'//	051520
dim nTranslen as integer											'//	051520
dim nRightlen as integer											'//	051520
dim sNewTrans as String												'//	051520
dim sTransLC as String												'//	051520
dim nSaveCnt as integer												'//	051520

'// row processing variables; use to process selected area
dim i as long		'// loop counter
dim bInsertBelow as boolean		'// flag for deposit line insertion	'// mod051620
dim lRowCount As Long												'// mod060820
dim sStyle As String												'// mod060820
dim oTransB As Object												'// mod060820
dim oRefB As Object													'// mod060820

	'// code.
	iRetValue = -1
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
'	oSel = oDoc.getCurrentSelection()
'	oRange = oSel.RangeAddress
	iSheetIx = poRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)

	'// set row from selection information and extract date, transaction,
	'// credit amount, and COA account number cells
	lStartRow = poRange.StartRow
	lEndRow = poRange.EndRow
	lRowCount = lEndRow-lStartRow
	lNewRow = lStartRow - 2			'// kludge new row for loop
	lInsertRow = lStartRow

	for i = 0 to lRowCount
		oCellDate = oSheet.getCellByPosition( COLDATE, lInsertRow)
		oCellTrans = oSheet.getCellByPosition( COLTRANS, lInsertRow)
		oCellDebit = oSheet.getCellByPosition( COLDEBIT, lInsertRow)
		oCellCredit = oSheet.getCellByPosition( COLCREDIT, lInsertRow)
		oCellAcct = oSheet.getCellByPosition( COLACCT, lInsertRow)
		oCellRef = oSheet.getCellByPosition( COLREF, lInsertRow)
		sDate = oCellDate.String
		sStyle = oCellDate.CellStyle
		lDateFormat = oCellDate.NumberFormat

	'// extract transaction string and eliminate excessive uppercase
	'// make IRS exception on initial string uppercase					'//	051520
		oTrans = oCellTrans.Text
		sTrans = oTrans.String
	
		nTransLen = Len(sTrans)											'//	051520
																	'//	051520
		if Left(sTrans,3) = "IRS" then									'//	051520
			nSaveCnt = 3												'//	051520
		else															'//	051520
			nSaveCnt = 1												'//	051520
		endif	'// end IRS conditional									'//	051520
																	'//	051520
		sNewTrans = left(sTrans, nSaveCnt )	'// extract initial uppercase	'//	051520
		sTransLC = LCase(Right(sTrans, nTransLen-nSaveCnt))				'//	051520
		sTrans = sNewTrans + sTransLC									'//	051520
		sTrans = Left(sTrans,MAXTRANSL)									'// mod051620
		oTrans.String = sTrans											'// mod051620
		sStyle = oTrans.CellStyle

		'// extract reference string
		oRef = oCellRef.Text
		sRef = oRef.String

		'//	extract debit, credit, and account fields

		oDebit = oCellDebit.Text
		oCredit = oCellCredit.Text
		oAcct = oCellAcct.Text
		sDebit = oDebit.String
		sCredit = oCredit.String
		sAcct = oAcct.String

		'// set bInsertBelow flag if Debit field is non-empty

		bInsertBelow = (sDebit <> "")													'// mod051620
		if bInsertBelow then															'// mod051620
			lNewRow = lInsertRow+1				'// increment insert row				'// mod051620
			lOldRow = lInsertRow
		else
			lNewRow = lInsertRow
			lOldRow = lInsertRow+1
		endif																			'// mod051620
	
		oSheet.Rows.insertByIndex(lNewRow, 1)	'// insert new row					'// mod051620

'// get contents of columns 0, 1, 3 and 4 of current selection row
'// copy contents of columns 0, 1, 3 and 4 to new row at
'//    columns 0, 1, 2 and 4


'		lNewRow = lInsertRow		'// the newly added row gets the old row number
		
		'// set up new cell objects
		oCellDateB = oSheet.getCellByPosition( COLDATE, lNewRow)
		oCellTransB = oSheet.getCellByPosition( COLTRANS, lNewRow)
		oCellDebitB = oSheet.getCellByPosition( COLDEBIT, lNewRow)
		oCellCreditB = oSheet.getCellByPosition( COLCREDIT, lNewRow)
		oCellAcctB = oSheet.getCellByPosition( COLACCT, lNewRow)
		oCellRefB = oSheet.getCellByPosition( COLREF, lNewRow)

if 1=0 then
		'// copy date to new row
		if bInsertBelow then
		 oCellDate = oSheet.getCellByPosition(COLDATE, lInsertRow)
		else
		 oCellDate = oSheet.getCellByPosition(COLDATE, lInsertRow+1)
		endif
endif		
		oCellDate = oSheet.getCellByPosition(COLDATE, lOldRow)
		oCellDateB.setValue(oCellDate.getValue())
		oCellDateB.String = sDate

		'// calculate Date(year,month,day)
		oCellDateB.setValue(DateValue(sDate,"mm/dd/yyyy"))
'		oCellDateB.NumberFormat = oCellDate.NumberFormat
		oCellDateB.NumberFormat = lDateFormat
		oCellDateB.HoriJustify = RJUST		'// reset alignment since row above might be diff	'// mod051620

		'// duplicate transaction field
		oTransB = oCellTransB.Text
		oTransB.String = sTrans
		oCellTransB.HoriJustify = LJUST		'// left-justify since row above might be diff		'// mod051620

		'// copy old credit field to new debit field
		'// or old debit field to new credit field (insert below)

		if bInsertBelow then													'// mod051620
			oCellCreditB.setValue(oCellDebit.getValue())						'// mod051620

'			oCellCreditB.setValue(oCellCredit.getValue())						'// mod120322
'			oCellCredit.setValue(oCellDebit.getValue())
'			oCellDebit.setValue(0.)
			oCellCreditB.NumberFormat = oDebit.NumberFormat						'// mod051620
			oCellCreditB.HoriJustify = RJUST									'// mod051620
'			oCellDebit.String = ""
		else		'// insert above											'// mod051620
			oCellDebitB.setValue(oCellCredit.getValue())						'// mod051620
			oCellDebitB.NumberFormat = oCredit.NumberFormat						'// mod051620
			oCellDebitB.HoriJustify = RJUST		'// always right justify		'// mod051620
'			oCellCredit.String = ""
		endif	'// end bInsertBelow conditional								'// mod051620

	'// move COA account field to new; replace with pnCOAValue
'		oCellAcctB = oCellAcct													'// mod051620
		oCellAcct.HoriJustify = CJUST											'// mod051620

if 1=0 then
		if instr(oCellTrans.String,"payment") > 0 then
			oCellAcctB.setValue(pnCOAValue)
		else
			oCellAcct.setValue(pnCOAValue)
		endif
endif
		'// always set COA value in old row.
		oCellAcct.setValue(pnCOAValue)

		oCellAcct.HoriJustify = CJUST
		oCellAcctB.HoriJustify = CJUST
		oCellRefB.HoriJustify = CJUST
		oRefB = oCellRefB.Text
		oRefB.String = sRef
		oCellRef.HoriJustify = CJUST
	
		if bInsertBelow then													'// mod051620
			lInsertRow = lNewRow + 1											'// mod051620
		else
			lInsertRow = lOldRow + 1
		endif	'// end if new inserted below									'// mod051620
	
	next i	'// end loop on rows

	iRetValue = 0			'// normal return
	
NormalExit:
	fInsCrRowM = iRetValue
	exit function

ErrorHandler:
	msgBox("fInsCRRowM - unprocessed error.")
	GoTo NormalExit

end function '// end fInsCrRowM		10/28/23.
'/**/
