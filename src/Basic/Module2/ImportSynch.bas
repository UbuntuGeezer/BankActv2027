'// ImportSynch.bas
'//---------------------------------------------------------------
'// ImportSynch - Import Synchrony banking transactions.
'//		12/14/26.	wmk.
'//---------------------------------------------------------------

public sub ImportSynch()

'//	Usage.	macro call or
'//			call ImportSynch()
'//
'// Entry.	Sheet "ToDo" cell E3 contains download sheet name
'//
'//	Exit.	download sheet copied to sheet index 1
'//			negative entries recorded in Credit column (charges)
'//			positive entries recorded in Debit column (payments)
'//			known COA values set in Account column
'//
'// Calls. fFixDateM, fRectTextM, fRectCValsM, fInsAXCredRowM, SetSynchAccts.
'//
'//	Modification history.
'//	---------------------
'// 12/14/26.	wmk.	call fInsSBCredRowM in place of fInsAXCredRowM.
'// 12/13/26.	wmk.	remove 'eck processing refusal.
'//	12/11/26.	wmk.	mod to refuse to process 'eck' sheets.
'// 12/10/26.   wmk.    original; adapted from ImportAmex.
'//
'//	Notes.
'// Synchrony raw download columns
'// 	TransDate PostDate RefNum Amount Description
'//
'// move column 4 (download desc) to column 1 [Desc]
'//  TransDate Description RefNum Amount
'// remove column 2
'//  TransDate Description Amount
'//

'// constants.
const FB2_COLDATE=0			'// FB2 date column
const FB2_COLAMT=1			'// FB2 amount column
'const FB2_COLREF=3			'// FB2 reference column
const FB2_COLDESC=2			'// FB2 transaction desc column
const COLDESC=1				'// Desc column
const COL_C=2				'// Column C
'const COLDEBIT=3

'// local variables.
dim oDoc	As Object	'// component container
dim oSheets As Object	'// sheets collection
dim oImportSheet	As Object	'// imported data sheet
dim lStartRow	As Long
dim lStartColimn	As Long
dim lEndRow		As Long
dim lEndColumn	As Long
dim iSheetIx	As Integer
dim oRange As new com.sun.star.table.CellRangeAddress
dim oMoveRange As new com.sun.star.table.CellRangeAddress
dim oTarget	As new com.sun.star.table.CellAddress

dim oColumns As Object
dim oDescCol	As Object
dim oDebitCol As Object

dim nRows 		As Integer
dim i			As Integer
dim iBankItemCnt	As Integer	'// bank transaction count
dim iStatus		As Integer		'// general status
dim oSheetCell	As Object		'// sheet name cell
dim sSheetName	As String		'// sheet name to process
dim sNewSheetName	As String	'// new sheet name

	'//	code.
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
	oSheets = oDoc.getSheets()

	'// get sheet name from "ToDo" cell E3
	oToDoSheet = oDoc.Sheets.getByName("ToDo")
	oSheetCell = oToDoSheet.getCellByPosition(4,2)
	sSheetName = oSheetCell.String
	sNewSheetName = sSheetName & "_2"
	
	'// copy download sheet to sheet 1
	oSheets.copyByName(sSheetName, sNewSheetName,1)
	oImportSheet = oSheets.getByIndex(1)
	
	iBankItemCnt = GetBankItemCnt(1, oRange)	'// get sheet 1 item count and range

    '// move column 4 (description) data to column 1 (overwrite posting date)
	oMoveRange.StartRow = oRange.StartRow
	oMoveRange.EndRow = oRange.EndRow
	oMoveRange.StartColumn = 4
	oMoveRange.EndColumn = 4
	oMoveRange.Sheet = 1
	oTarget.Sheet = 1
	oTarget.Row = oRange.StartRow
	oTarget.Column = COLDESC
	oImportSheet.moveRange(oTarget, oMoveRange)

    '// remove column 2 (reference)
	oImportSheet.Columns.removeByIndex(2,1)


	oImportSheet.Columns.insertByIndex(COL_C, 1)

	oColumns = oImportSheet.getColumns()
	
	lCurrRow = lStartRow
	oDebitCol = oColumns.getByIndex(COLDEBIT)
	oDebitCol.Width = 2267
	oDescCol = oColumns.getByIndex(1)
	oDescCol.Width = 17256

	'// if have banking items, process date, transaction, amounts	
	if iBankItemCnt > 0 then

		'// fix up date fields
		iStatus = fFixDateM(oRange)		'// fix up date fields
		if iStatus < 0 then
			GoTo ErrorHandler
		endif

		iStatus = fRectTextM(oRange)	'// fix up transaction fields
		if iStatus < 0 then
			GoTo ErrorHandler
		endif
		
		iStatus = fRectValsM(oRange)	'// fix up values
'//		iStatus = fRectCValsM(oRange)	'// fix up values
		if iStatus < 0 then
			GoTo ErrorHandler
		endif
		
'//		iStatus = fInsRowM(oRange)	'// fix up values
		dim nSBChargeCOA	As Integer
		if InStr(sNewSheetName,"wmk") > 0 then
		  nSBChargeCOA = cnSynchChargeCOA
		elseif Instr(sNewSheetName,"eck") > 0 then
		  if Instr(sNewSheetName, "TJX") > 0 then
		    nSBChargeCOA = cnSynchEckCOA
		  else
		    nSBChargeCOA = cnSynchTJXCOA
		  endif
	    else
		  nSBChargeCOA = cnSynchChargeCOA
		endif

		if Instr(sNewSheetName,"eck") > 0 then
		  iStatus = fInsSBCredRowM(oRange, nSBChargeCOA)	'// make double-entry
		else
		  iStatus = fInsAXCredRowM(oRange, nSBChargeCOA)	'// make double-entry
		endif
		
		if iStatus < 0 then
			GoTo ErrorHandler
		endif

		'// at this point iBankItemCount should be half the total rows.
dim dbug as integer
		oRange.EndRow = (2*iBankItemCnt)-1
		SetSynchAccounts(oRange)

	endif		'// end have bank items conditional
	
NormalExit:
	exit sub

ErrorHandler:
	msgBox("ImportSynch - unprocessed error.")
	GoTo NormalExit
			
End Sub		'// end ImportSynch	12/14/26.
'/**/
