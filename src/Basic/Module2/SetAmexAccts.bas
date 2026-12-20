'// SetAmexAccts.bas
'//---------------------------------------------------------------
'// SetAmexAccts - Set missing COAs in Amex transactions.
'//		1/3/26.	wmk.	07:52
'//---------------------------------------------------------------

public sub SetAmexAccts(poTransRange AS Object)

'//	Usage.	macro call or
'//			call SetAmexAccts(oTransRange)
'//
'// Entry.	User in Amex transaction sheet
'//
'//	Exit.	transaction COA numbers set where empty and
'//			 have matching number for reference text
'//
'// Calls.
'//
'//	Modification history.
'//	---------------------
'// 1/3/25.		wmk.	dead code sections removed; check for 'eck charges and
'// 1/3/25.		 set 'Autopay account accordingly.
'// 12/31/25.	wmk.	original; adapted from SetFBAccts2.
'//
'//	Notes. The Amex .csv transaction download only has
'// 3 columns. There is no "reference" field in these new downloads, so the
'// Description field is used to set the COA.
'//
'// The nAcctVal array values are set using the numbers from the Chart of
'// Accounts sheet strings. These are 'hard-coded' here (but could theoretically
'// be preset into a module-wide array by reading the COA sheet). Since each
'// type of bank download has its own matching strings that may not hit all
'// COAs, it is simpler (and maybe cleaner) to just hard-code the arrays for
'// each type of bank download. (e.g. SetWFAccts, SetSWAccts, etc.)
'//

'//	constants.
const COLDESC=1		'// Description - column B
const COLACCT=4		'// Account - column E
const COLREF=5		'// Reference - column F

'// local predefined arrays.
const nDiners=19	'// max diners index
Dim sDiners(19)		As String	'// array of restaurant names
 sDiners(0) = "BREAKFAST"
 sDiners(1) = "BURGER KING"
 sDiners(2) = "BOGEY'S"
 sDiners(3) = "CAFE"
 sDiners(4) = "CARRABBAS"
 sDiners(5) = "CRACKER BARREL"
 sDiners(6) = "ARBY S"
 sDiners(7) = "Asaro's"
 sDiners(8) = "CULVERS"
 sDiners(9) = "DUNKIN"
 sDiners(10) = "EATERY"
 sDiners(11) = "MCDONALDS"
 sDiners(12) = "PERKINS"
 sDiners(13) = "RESTAU"
 sDiners(14) = "Subway"
 sDiners(15) = "STEAK-N-SHAKE"
 sDiners(16) = "TACO BELL"
 sDiners(17) = "WAFFLE HOUSE"
 sDiners(18) = "YODERS"
 sDiners(19) = "8TH & ROAST"


'//	local variables.
Dim oDoc As Object
Dim oSheet As Object
Dim NewColumn As Object
dim oSel as Object
dim iSheetIx as integer
dim oRange as Object
dim li As long				'// row loop index
dim lThisRow as long		'// current row selected on sheet
dim oCellAcct		As Object		'// current account cell
dim oCellDesc		As Object		'// current description cell
dim oCellRef		As Object		'// current reference cell
dim nAccount		As Integer		'// anchor account number
dim sRef			As String		'// reference text
dim sDesc			As String		'// description text
dim nAutopayCOA		As Integer		'// autopay coa numer

'//	code.
	ON ERROR GOTO ErrorHandler
	oDoc = ThisComponent
	oRange = poTransRange
	iSheetIx = oRange.Sheet
	oSheet = oDoc.Sheets(iSheetIx)

if ( 1=0 ) then
	'// stub.
	GOTO NormalReturn
endif

	'// initialize matching arrays.
const	cnMatchCnt = 3
	dim sMatchStr(cnMatchCnt)	As String	'// array of matching strings
	dim nAcctVal(cnMatchCnt)	As Integer	'// array of account values
	sMatchStr(0) = "Interest"			'// 4200
	nAcctVal(0) = 4200
	sMatchStr(1) = "Autopay"			'// 1020
	nAcctVal(1) = 1020
	sMatchStr(2) =  "Online payment"	'// 1020
	nAcctVal(2) =  1020
	sMatchStr(3) =  "Late fee"			'// 4300
	nAcctVal(3) =  4300
	'// unused entries..
if ( 1=0 ) then
	sMatchStr(4) =  "Publix"			'// 4000
	nAcctVal(4) =  4000
	sMatchStr(5) =  "Sprouts"			'// 4000
	nAcctVal(5) =  4000
	sMatchStr(6) =  "Exxon"				'// 4032
	nAcctVal(6) =  4031
	sMatchStr(7) =  "Firehouse"			'// 4012
	nAcctVal(7) =  4012
	sMatchStr(8) =  "Aldi"				'// 4053
	nAcctVal(8) =  4053
	sMatchStr(9) =  "Bonefish"			'// 4012
	nAcctVal(9) =  4012
	sMatchStr(10) =  "Loti"				'// 4010
	nAcctVal(10) =  4010
endif

	'// special-case "Autopay" for 'eck'.
	'// find first non-empty COA field and check for cnAXeckChargeCOA.
	for li = 0 to oRange.EndRow
	  oCellAcct = oSheet.getCellByPosition(COLACCT, li)

	  if len(oCellAcct.String) > 0 then
	    nAccount = int(oCellAcct.String)
		if(nAccount = cnAXeckChargeCOA) then
		  nAutoPayCOA = 1120
		else
		  nAutoPayCOA = 1020
		endif	'// end 'eck conditional
		
		exit for
	  endif
	next li

	'// loop on sheet row data setting empty COA fields.
	for li = 0 to oRange.EndRow
	  oCellAcct = oSheet.getCellByPosition(COLACCT, li)
	  oCellRef = oSheet.getCellByPosition(COLREF, li)
	  if len(oCellAcct.String) = 0 then
	    sRef = oCellRef.String
	    oCellDesc = oSheet.getCellByPosition(COLDESC, li)
	    sDesc = oCellDesc.String

  	  '// attempt match on description field.
  	  nMatch = -1          
	  for ix = 0 to cnMatchCnt
        if instr(sDesc,sMatchStr(ix)) > 0 then
          nMatch = ix 
        endif

		if nMatch >= 0 then
		
		  '// special-case nAcctVal(nMatch) == 1020.
		  dim isPayment	As boolean
		  isPayment =(strcomp(sMatchStr(nMatch),"Autopay") = 0)
		  isPayment = isPayment OR (strcomp(sMatchStr(nMatch),"Online payment") = 0)
		  if isPayment then
		    oCellAcct.SetValue(nAutoPayCOA)
		  else
		    oCellAcct.SetValue(nAcctVal(nMatch))
		  endif
		  exit for
		  
		endif	'// end matched

      next ix
      
      endif		'// end 0-length account string

	next li		'// next entry row
	GOTO NormalReturn

NormalReturn:
	exit sub
	
ErrorHandler:
	msgbox("in SetAmexAccts - unprocessed error.")
	GoTo NormalReturn
	
end sub		'// end SetAmexAccts	1/3/26.
'/**/'// SetAmexAccts2.bas
