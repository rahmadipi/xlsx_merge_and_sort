On Error Resume Next
Set objFSO = CreateObject("Scripting.FileSystemObject")

Dim outputPath, col1, col2
namaHasil   = WScript.Arguments.Item(0)
col1        = CInt(WScript.Arguments.Item(1))
col2        = CInt(WScript.Arguments.Item(2))

WScript.Echo "+++++++++++++++++++++++++++++++++++++++++++++++++++"
WScript.Echo "Sorting File : " & objFSO.GetFileName(namaHasil) 
WScript.Echo "Urutkan berdasarkan kolom " & col1 & " dan " & col2

Set objExcel = CreateObject("Excel.Application")
objExcel.Visible = False
objExcel.DisplayAlerts = False

Set objWorkbook = objExcel.Workbooks.Open(namaHasil)

If objWorkbook Is Nothing Then
    WScript.Echo "Error: File tidak ditemukan atau tidak bisa dibuka."
    WScript.Echo "+++++++++++++++++++++++++++++++++++++++++++++++++++"
    WScript.Quit 1
End If

Set objSheet = objWorkbook.Worksheets(1)
Set objRange = objSheet.UsedRange

Const xlAscending = 1
Const xlYes = 1

objRange.Sort objSheet.Columns(col1), xlAscending, objSheet.Columns(col2), , xlAscending, , , xlYes

objWorkbook.Save
objWorkbook.Close False
objExcel.Quit

WScript.Echo "Success: Proses pengurutan selesai."
WScript.Echo "+++++++++++++++++++++++++++++++++++++++++++++++++++"
WScript.Quit 0