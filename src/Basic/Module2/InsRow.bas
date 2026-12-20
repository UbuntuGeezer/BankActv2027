'// InsRow.bas
'//--------------------------------------------------------
'// InsRow - Insert accounting entry row above current row.
'//		wmk. 5/20/20.
'//--------------------------------------------------------

sub InsRow()

'// Entry.	Focus and selection on a cell in desired row to duplicate
'//
'//	Exit.	New row added above current row with information from
'//			columns A, B, D, E, and F duplicated in new row with
'//			cell content from original A and B duplicated in new A and B
'//			cell content from original D duplicated in new C
'//			cell content from original E moved to new E
'//			original cell content in original E replaced with "1020"
'//			cell content from original F duplicated in new F
'//
'//	Modification history.
'//	5/14/20		wmk.	documentation added; column F information duplicated
'// 5/14/20.	wmk.	bug fix to access proper sheet; bug fix centering ref
'//						info; bug fix centering account
'//	5/20/20.	wmk.	move constants to publics
'//
'//	Notes. This emulates the process of taking banking expense
'// transactions and creating double entries for use in the
'// Alpha Clean accounting spreadsheet. This will ultimately
'//	enable downloading of transactions from the bank and batching
'// them into the accounting system.
'// Column A=date, B=transaction, C=debit (deposit) D=credit (withdrawal)
'//		   E=COA account F=reference
'//

'// column index values for accessing information.

'const COLDATE=0		'// Date - column A
'const COLTRANS=1	'// Transaction - column B
'const COLDEBIT=2	'// Debit - column C
'const COLCREDIT=3	'// Credit - column D
'const COLACCT=4		'// COA Account - column E
'const COLREF=5		'// Reference - column F
'const MMDDYY=37		'// date format mm/dd/y
'const LJUST=1		'// left-justify HoriJustify
'const CJUST=2		'// center HoriJustify
'const RJUST=0		'// right-justify HoriJustify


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
oCellDate = oSheet.getCellByPosition( COLDATE, lThisRow)
oCellTrans = oSheet.getCellByPosition( COLTRANS, lThisRow)
oCellDebit = oSheet.getCellByPosition( COLDEBIT, lThisRow)
oCellCredit = oSheet.getCellByPosition( COLCREDIT, lThisRow)
oCellAcct = oSheet.getCellByPosition( COLACCT, lThisRow)
oCellRef = oSheet.getCellByPosition( COLREF, lThisRow)

'// Object debugging 
'XRay oCellDate
'XRay oCellTrans
'XRay oCellCredit
'XRay oCellAcct
'//----------End debugging------------------

'dDate = oCellDate.getPropertyValue("Value")
oDate = oCellDate.Text
'XRay oDate
sDate = oDate.String
sStyle = oDate.CellStyle
lDateFormat = oDate.NumberFormat

'sTrans = ""
'// Debugging------------------------------------------
'msgbox("Date: "+sDate+CHR(13)+CHR(10)+_
'		"Number Format: "+lDateFormat+CHR(13)+CHR(10)+_
'        "Cell Style: "+sStyle)
'//--------------End debugging-------------------------

'// extract transaction string
oTrans = oCellTrans.Text
'XRay oTrans
sTrans = oTrans.String
sStyle = oTrans.CellStyle

'// extract reference string
oRef = oCellRef.Text
sRef = oRef.String

'// Debugging-----------------------------------
'msgbox("Transaction: "+sTrans+CHR(13)+CHR(10)+_
'        "Cell Style: "+sStyle)
'//---------------End Debugging-----------------

oDebit = oCellDebit.Text
oCredit = oCellCredit.Text
oAcct = oCellAcct.Text
sDebit = oDebit.String
sCredit = oCredit.String
sAcct = oAcct.String

'// Debugging-----------------------------------
'msgbox("Debit: "+sDebit+CHR(13)+CHR(10)+_
'		"Credit: "+sCredit+CHR(13)+CHR(10)+_
'        "Account: "+sAcct)
'//----------End Debugging----------------------

'// get contents of columns 0, 1, 3 and 4 of current selection row
oSheet.Rows.insertByIndex(lThisRow, 1)	'// insert above specified row
'// copy contents of columns 0, 1, 3 and 4 to new row at
'//    columns 0, 1, 2 and 4

oSel = Doc.getCurrentSelection()
oRange = oSel.RangeAddress
lStartRow = oRange.StartRow
lStartCol = oRange.StartColumn
sStartCol = fIdxToCol(lStartCol)
lEndRow = oRange.EndRow
lEndCol = oRange.EndColumn
sEndCol = fIdxToCol(lEndCol)
'//----------------------------------------------------------------
'// Debugging messageboxes.
'iStatus = msgbox("After Row inserted..."+CHR(13)+CHR(10)_
'				+"Indexed Selection Address"+CHR(13)+CHR(10)_
'				+"RangeAddress: StartRow = "+lStartRow+CHR(13)+CHR(10)_         
'				+"RangeAddress: StartColumn = "+lStartCol+CHR(13)+CHR(10)_
'				+"RangeAddress: EndRow   = "+lEndRow+CHR(13)+CHR(10)_
'				+"RangeAddress: EndColumn = "+lEndCol)
'iStatus = msgbox("Named Selection Address"+CHR(13)+CHR(10)_
'				+"RangeAddress: StartRow = "+(lStartRow+1)+CHR(13)+CHR(10)_         
'				+"RangeAddress: StartColumn = "+sStartCol+CHR(13)+CHR(10)_
'				+"RangeAddress: EndRow   = "+(lEndRow+1)+CHR(13)+CHR(10)_
'				+"RangeAddress: EndColumn = "+sEndCol)
'//-----------------end Debugging---------------------------------

lThisRow = oRange.StartRow
'//XRay oCellDate
'// set up new cell objects
oCellDateB = oSheet.getCellByPosition( COLDATE, lThisRow)
oCellTransB = oSheet.getCellByPosition( COLTRANS, lThisRow)
oCellDebitB = oSheet.getCellByPosition( COLDEBIT, lThisRow)
oCellCreditB = oSheet.getCellByPosition( COLCREDIT, lThisRow)
oCellAcctB = oSheet.getCellByPosition( COLACCT, lThisRow)
oCellRefB = oSheet.getCellByPosition( COLREF, lThisRow)
'XRay oCellDateB

'// copy date to new row
oCellDateB.setValue(oCellDate.getValue())
oCellDateB.NumberFormat = oDate.NumberFormat

'// duplicate transaction field
oTransB = oCellTransB.Text
oTransB.String = sTrans

'// copy old credit field to new debit field
oCellDebitB.setValue(oCellCredit.getValue())
oCellDebitB.NumberFormat = oCredit.NumberFormat

'// move COA account field to new; replace with 1020
oCellAcctB.setValue(oCellAcct.getValue())
oCellAcctB.HoriJustify = CJUST
oCellAcctB.NumberFormat = oAcct.NumberFormat
oCellAcct.setValue(CHASECHKCOA)
oCellAcct.HoriJustify = CJUST

'// duplicate reference field and center it
'oCellRefB.setValue(oCellRef.getValue())
'oCellRefB.NumberFormat = oCellRef.NumberFormat
oCellRefB.HoriJustify = CJUST
oRefB = oCellRefB.Text
oRefB.String = sRef
oCellRef.HoriJustify = CJUST

end sub '// end InsRow
'/**/
