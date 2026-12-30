'// fCheckCOAVersion.bas
'//--------------------------------------------------------------------
'// fCheckCOAVersion - Check COA version for current build.
'//		12/30/26.	wmk.
'//--------------------------------------------------------------------

public function fCheckCOAVersion() As Boolean

'// Usage.	bvar = fCheckCOAVersion()
'//
'// Entry.	csCOAVersion = version string to match (e.g. BUILD_2026.2.0.4)
'//
'// Exit. bvar = true if version ok; false if not matched.
'//
'// Modification History.
'// ---------------------
'//	12/26/26.	wmk.	build.2027.2.0.22.
'//	12/26/26.	wmk.	build.2027.2.0.21.
'// 12/20/26.	wmk.	build.2026.2.0.20.
'// 9/4/26.		wmk.	build.2026.2.0.16.
'// 8/17/26.	wmk.	build.2026.2.0.15.
'// 7/14/26.	wmk.	build.2026.2.0.12.
'// 6/2/26.		wmk.	build.2026.2.0.11.
'// 4/7/26.		wmk.	build.2026.2.0.10.
'// 3/17/26.	wmk.	build.2026_2.0.9.
'// 3/16/26.	wmk.	build.2026_2.0.8.
'// 3/10/26.	wmk.	build.2026_2.0.7.
'// 2/18/26.	wmk.	build.2026_2.0.6.
'// 1/12/26.	wmk.	BUILD_2026.2.0.5.
'// 1/4/26.		wmk.	original.
'//
'// get BUILD version from sheet "Chart Of Accounts" D6 cell
'//

'// constants.
const csCOAsheet = "Chart of Accounts"
const COL_D = 3
const ROW_VER = 5
const csCOAversion = "BUILD_2027.2.0.22"

'// local variables.
dim bVar 		as Boolean		'// returned value
dim lCol		As Long
dim lRow		As Long
dim oDoc 		as Object
dim oRange 		as Object
dim oSheets 	as Object
dim oSel 		as Object
dim oVerCell 	as Object
dim oSheet 		as Object
dim sVersion	As String		'// extracted version

	'// code.
	ON ERROR GOTO ErrorHandler

	bvar = false
	oRange = new com.sun.star.table.CellRangeAddress
	oDoc = ThisComponent
	oSheets = oDoc.getSheets()			'// get sheet collection
	'oSel = oDoc.getCurrentSelection()	'// get current cell selection(s) info
	'oRange = oSel.RangeAddress			'// extract range information
	oSheet = oSheets.getByName(csCOAsheet)
	oVerCell = oSheet.getCellByPosition(COL_D,ROW_VER)
	sVersion = oVerCell.String
	bvar = (strcomp(sVersion, csCOAVersion)=0)
	
	if NOT bvar then
	 msgbox("** WARNING - Chart of Accounts is " + sVersion + ".." + CHR(13)+CHR(10)_
	  + " expected " & csCOAVersion)
	endif
	
NormalExit:
	fCheckCOAVersion = bvar
	exit function
	
ErrorHandler:
	msgbox(" fCheckCOAVersion - unprocessed error")
	GoTo NormalExit

end function		'// end fCheckCOAVersion	12/30/26.
'/**/
