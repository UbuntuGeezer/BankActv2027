'// fRectTextM.bas
'//---------------------------------------------------------------
'// fRectTextM - Eliminate excessive uppercase in bank download.
'//		7/2/20.	wmk.	21:45
'//---------------------------------------------------------------

public function fRectTextM(poRange As Object) As Integer

'//	Usage.	iVar = fRectTextM(oRange)
'//
'//			oRange = range of cells containing banking transactions
'//
'//	Entry.	user has selected a range of cells in which to fix
'//			the transaction fields
'//
'//	Exit.	transaction fields in selected range are changed from all
'//			uppercase strings to strings with initial word letter
'//			uppercase, followed by lowercase
'//
'// Modification History.
'//	---------------------
'//	7/2/20.	wmk.	original code; adapted from RectTextM
'//
'// Notes. RectTextM is a utility to fix date values that have been
'// imported from bank transaction download. When importing the .csv
'// download file, Calc sets the transaction field as a text string,
'//	left-justified.
'// This sub/macro loops through the selected range and converts
'// the all uppercase strings to strings with only the first letter
'// uppercase, leaving the justification left-justified as on entry.
'// The code that does this should also be added to RectVals
'// and RectValsM, the first-pass subs/macros for processing
'// imported bank transactions.

'// constants.
const COLDATE=0		'// Date - column A
const COLTRANS=1		'// Transaction - column B
const COLDEBIT=2	'// Debit - column C
const COLCREDIT=3	'// Credit - column D
const COLACCT=4		'// COA Account - column E
const COLREF=5		'// Reference - column F
const DEC2=118		'// number format for (x,xxx.yy)
const MMDDYY=37		'// date format mm/dd/y
const LJUST=1		'// left-justify HoriJustify
const CJUST=2		'// center HoriJustify
const RJUST=0		'// right-justify HoriJustify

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
dim oCellTrans as object	'// transaction description

'// field data extraction objects (.Text or .Value) and strings
dim oTrans as object		'// .Text field
dim sTrans as String		'// transaction field .String

dim nTransLen as integer	'// transaction string variables
dim sNewTrans as String
dim sTransLC as String

'// row processing variables; use to process selected area
dim i as long		'// loop counter
dim lStartRow as long
dim lEndRow as long

	'// code.
	iRetValue = -1		'// abnormal return
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
	iSheetIx = poRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)

'// set row from selection information and extract date, transaction,
'// credit amount, and COA account number cells

	lStartRow = poRange.StartRow
	lEndRow = poRange.EndRow
	lRowCount = lEndRow-lStartRow

	'// loop on banking items
	for i = 0 to lRowCount

		lThisRow = lStartRow+i		'// set current row

		oCellTrans = oSheet.getCellByPosition(COLTRANS, lThisRow)
		oTrans = oCellTrans.Text
		sTrans = oTrans.String
		nTransLen = Len(sTrans)
		sNewTrans = left(sTrans, 1 )	'// extract initial uppercase
		sTransLC = LCase(Right(sTrans, nTransLen-1))
		oTrans.String = sNewTrans + sTransLC
	
	next i		'// end loop on rows

	iRetValue = 0		'// normal return
	
NormalExit:
	fRectTextM = iRetValue
	exit function
	
ErrorHandler:
	msgBox("fRectTextM - unprocessed error.")
	GoTo NormalExit
	
end function		'// end fRectTextM		7/2/20
'/**/
