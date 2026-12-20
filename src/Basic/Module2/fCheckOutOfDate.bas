'// fCheckOutOfDate.bas
function fCheckOutOfDate() As Boolean
	fCheckOutOfDate = true
'//	local variables.
dim oDoc			As Object	'// generic document object
dim sBaseName		As string	'// target base filename
dim sBasePath		As String	'// target base folder
dim sTargPath		As String	'// target access path
dim sTargFile		As string	'// target filename to open
dim sTerrID			As String	'// local territory ID
dim sFullTargPath	As String	'// full target path
dim sTargetURL		As String	'// target URL
dim oTestDoc		As Object	'// document object

	'// code.
	ON ERROR GOTO ErrorHandler
	oTestDoc = ThisComponent

'// open OUTOFDATE (csv)
    sFullTargPath = "/home/vncwmk3/Accounting/2024/Personal/OUTOFDATE"
		
	sTargetURL = convertToURL(sFullTargPath)
'    Empty() = Array()
dim Args(1)	As new com.sun.star.beans.PropertyValue 
   Args(1).name = "FilterName"
   Args(1).Value = "Text - txt - csv"
   Args(0).name = "Hidden"
   Args(0).value = true
    oTestDoc = StarDesktop.loadComponentFromURL(sTargetURL, "_blank", 0, Args())
    fCheckOutOfDate = true
	oTestDoc.Close(1)
    GOTO ShowOutOfDate

NormalExit:
	exit function
	
ShowOutOfDate:
	msgbox("** WARNING: folder 2024/Personal is OUTOFDATE")
	GoTo NormalExit

	
ErrorHandler:
	fCheckOutOfDate = false
'//	msgbox(" - unprocessed error")
	GoTo NormalExit
	
end function	'// end fCheckOutOfDate	1/5/24.
'/**/
