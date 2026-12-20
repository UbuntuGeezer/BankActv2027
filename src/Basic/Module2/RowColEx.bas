'// RowColEx.bas
'//----------------------------------------------
'// RowColEx - row/column examples.
'//----------------------------------------------
public sub RowColEx 

'// declarations.
Dim Doc As Object
Dim Sheet As Object
Dim Row As Object
Dim Col As Object
Dim I As Integer
const NROWS=3 	'// preset row processing count


'// code.
Doc = ThisComponent
Sheet = Doc.Sheets(0)
 
For I = 0 To NROWS-1
   Row = Sheet.Rows(I)
   Row.OptimalHeight = True
Next I
 
Col = Sheet.Columns(1)
Col.IsVisible = False

end sub		'// end RowColEx sub
'/**/
