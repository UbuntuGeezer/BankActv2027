'// TransposeFB.bas
'//---------------------------------------------------------------
'// TransposeFB - Transpose FB column data into rows.
'//		7/3/22.	wmk.	22:30
'//---------------------------------------------------------------

sub TransposeFB (psSrcSheet AS String, psSrcCell AS String,_
                    psTargSheet AS String, psTargCell As String)

'// Usage.	TransposeFB( sSrcSheet, sSrcCell, sTargSheet, sTargCell)
'//
'//		sSrcSheet = source sheet name (e.g. 'FB December_2')
'//		sSrcCell = start cell in source sheet (e.g. '$A$1')
'//		sTargSheet = target sheet name (e.g. 'FB December_3')
'//		sTargCell = start cell in target sheet (e.g. '$A$1')
'//
'// use this to transpose a source cell block to a target cellblock
'// e.g. FB transacions are all in column A, imported from
'// FB-Download-mmdd.csv.
'// 	Date			mm/dd/yyyy
'//		empty line
'//		Description		transaction description
'//		Type			[Restaurants.. etc.]
'//		Amount			$x,xxx.yy

'// local variables.
dim sSrcSheet	As String
dim sSrcCell	As String
dim sTargSheet	As String
dim sTargCell	As String
dim iStartRow	As Integer
dim iRowInc		As Integer
dim iTargRow	As Integer

'// code.
	ON ERROR GOTO ErrorHandler
'sSrcCell = "$A$6"		'// psSrcCell
'sTargCell = "$'Sheet2'.$A$3"		'// psTargCell
sSrcSheet = psSrcSheet		'// psSrcSheet
sSrcCell = psSrcCell		'// psSrcCell
sTargSheet = psTargSheet	'// psTargSheet
sTargCell = psTargCell		'// psTargCell

rem ----------------------------------------------------------------------
rem define variables
dim document   as object
dim dispatcher as object
rem ----------------------------------------------------------------------
rem get access to the document
document   = ThisComponent.CurrentController.Frame
dispatcher = createUnoService("com.sun.star.frame.DispatchHelper")

rem ----------------------------------------------------------------------
dim args1(0) as new com.sun.star.beans.PropertyValue
args1(0).Name = "ToPoint"
'args1(0).Value = "$A$6"
args1(0).Value = "$'" & sSrcSheet & "'." & sSrcCell

dispatcher.executeDispatch(document, ".uno:GoToCell", "", 0, args1())

rem ----------------------------------------------------------------------
dim args2(0) as new com.sun.star.beans.PropertyValue
args2(0).Name = "By"
args2(0).Value = 1

dispatcher.executeDispatch(document, ".uno:GoDownSel", "", 0, args2())

rem ----------------------------------------------------------------------
dim args3(0) as new com.sun.star.beans.PropertyValue
args3(0).Name = "By"
args3(0).Value = 1

dispatcher.executeDispatch(document, ".uno:GoDownSel", "", 0, args3())

rem ----------------------------------------------------------------------
dim args4(0) as new com.sun.star.beans.PropertyValue
args4(0).Name = "By"
args4(0).Value = 1

dispatcher.executeDispatch(document, ".uno:GoDownSel", "", 0, args4())

rem ----------------------------------------------------------------------
dim args5(0) as new com.sun.star.beans.PropertyValue
args5(0).Name = "By"
args5(0).Value = 1

dispatcher.executeDispatch(document, ".uno:GoDownSel", "", 0, args5())

rem ----------------------------------------------------------------------
dispatcher.executeDispatch(document, ".uno:Copy", "", 0, Array())

rem ----------------------------------------------------------------------
dim args7(0) as new com.sun.star.beans.PropertyValue
args7(0).Name = "ToPoint"
'//args7(0).Value = "$A$26"
args7(0).Value = "$'" & sTargSheet & "'." & sTargCell

dispatcher.executeDispatch(document, ".uno:GoToCell", "", 0, args7())

rem ----------------------------------------------------------------------
dim args8(5) as new com.sun.star.beans.PropertyValue
args8(0).Name = "Flags"
args8(0).Value = "SVD"
args8(1).Name = "FormulaCommand"
args8(1).Value = 0
args8(2).Name = "SkipEmptyCells"
args8(2).Value = false
args8(3).Name = "Transpose"
args8(3).Value = true
args8(4).Name = "AsLink"
args8(4).Value = false
args8(5).Name = "MoveMode"
args8(5).Value = 4

dispatcher.executeDispatch(document, ".uno:InsertContents", "", 0, args8())


rem ----------------------------------------------------------------------
rem define variables

rem ----------------------------------------------------------------------
dim args9(0) as new com.sun.star.beans.PropertyValue
args9(0).Name = "ToPoint"
'args1(0).Value = "$A$6"
args9(0).Value = "$'" & sSrcSheet &  "'." & sSrcCell

dispatcher.executeDispatch(document, ".uno:GoToCell", "", 0, args9())

NormalExit:
	exit sub

ErrorHandler:
	msgbox("TransposeFB - unprocessed error.")
	GOTO NormalExit

end sub		'// end TransposeFB
'/**/
