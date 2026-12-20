'// fIdxToCol.bas
'//---------------------------------------------------------
'// fIdxToCol - convert numerical index to column letter(s).
'//		6/1/25.
'//---------------------------------------------------------
function fIdxToCol( plColIndex ) as string

'//	Usage.	sColumn = fIdxToCol( lColIndex )
'//
'//			lColIndex = 0-based column index (long)
'//
'//	Exit.	sColumn = "A" .. "ZZ"
'//			if lColIndex > 52 "You gotta be kidding")

dim sColumn as string

sColumn = "You gotta be kidding"

if plColIndex <= 25 then
	sColumn = CHR(65+plColIndex)
elseif plColIndex <=52 then
	sColumn = "A" + CHR(65+plColIndex)
endif

fIdxToCol = sColumn
end function	'// end fIdxToCol 6/1/25
'/**/
