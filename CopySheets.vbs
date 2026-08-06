On Error Resume Next

Dim excelApp, wbSource, wbDest, wsSource, wsDest, i, j, sheetExists
Dim pathSource, pathDest, totalSheets, sheetName, fso, prevSheet, firstSheet

' ===== PENETAPAN PATH (WAJIB DARI ARGUMEN PARAMETER) =====
If WScript.Arguments.Count < 2 Then
    WScript.Echo "[ERROR] Parameter pathSource dan pathDest tidak ditemukan!"
    WScript.Echo "        Silakan jalankan melalui RunCopySheet.bat"
    WScript.Quit 1
End If

pathSource = WScript.Arguments(0)
pathDest   = WScript.Arguments(1)

' Konversi path ke Absolute Path (mencegah error jika pakai path relatif)
Set fso = CreateObject("Scripting.FileSystemObject")
pathSource = fso.GetAbsolutePathName(pathSource)
pathDest   = fso.GetAbsolutePathName(pathDest)
Set fso = Nothing

WScript.Echo "=== PROSES COPY WORKSHEET EXCEL ==="
WScript.Echo "Source      : " & pathSource
WScript.Echo "Destination : " & pathDest
WScript.Echo "----------------------------------------"

' 1. Inisialisasi Excel Application
WScript.Echo "[1/5] Membuka Excel Background Application..."
Set excelApp = CreateObject("Excel.Application")
If Err.Number <> 0 Then
    WScript.Echo "[ERROR] Gagal membuka Microsoft Excel application. Pastikan Excel ter-install."
    WScript.Echo "        Detail Error: " & Err.Description & " (Code: " & Err.Number & ")"
    WScript.Quit 1
End If

excelApp.Visible = False
excelApp.DisplayAlerts = False

' 2. Membuka File Sumber (File A)
WScript.Echo "[2/5] Membuka file sumber (File A)..."
Set wbSource = excelApp.Workbooks.Open(pathSource, False, True) ' ReadOnly = True
If Err.Number <> 0 Then
    WScript.Echo "[ERROR] Gagal membuka file sumber: " & pathSource
    WScript.Echo "        Detail Error: " & Err.Description & " (Code: " & Err.Number & ")"
    Cleanup
    WScript.Quit 1
End If

' 3. Membuka File Tujuan (File B)
WScript.Echo "[3/5] Membuka file tujuan (File B)..."
Set wbDest = excelApp.Workbooks.Open(pathDest)
If Err.Number <> 0 Then
    WScript.Echo "[ERROR] Gagal membuka file tujuan: " & pathDest
    WScript.Echo "        Detail Error: " & Err.Description & " (Code: " & Err.Number & ")"
    Cleanup
    WScript.Quit 1
End If

' 4. Process Copying & Preserving Exact Sheet Order from Source
totalSheets = wbSource.Sheets.Count
WScript.Echo "[4/5] Memproses copy & menyelaraskan isi/format/font (" & totalSheets & " sheet)..."

For i = 1 To totalSheets
    Set wsSource = wbSource.Sheets(i)
    sheetName = wsSource.Name
    sheetExists = False
    Set wsDest = Nothing

    ' Cek apakah sheet dengan nama sama sudah ada di file tujuan
    For j = 1 To wbDest.Sheets.Count
        If LCase(wbDest.Sheets(j).Name) = LCase(sheetName) Then
            sheetExists = True
            Set wsDest = wbDest.Sheets(j)
            Exit For
        End If
    Next

    If i = 1 Then
        ' Untuk sheet pertama dari File A (posisikan SEBELUM sheet pertama di File B)
        Set firstSheet = wbDest.Sheets(1)
        If sheetExists Then
            WScript.Echo "  -> [1/" & totalSheets & "] Sheet '" & sheetName & "' (Sudah ada: dipindahkan ke awal & copy format/isi...)"
            If wsDest.Name <> firstSheet.Name Then
                wsDest.Move firstSheet ' Move BEFORE firstSheet
            End If
            wsDest.Cells.Clear
            wsSource.Cells.Copy wsDest.Cells
            ' Copy presisi untuk Lebar Kolom (Column Widths)
            wsSource.Cells.Copy
            wsDest.Cells.PasteSpecial 8 ' xlPasteColumnWidths = 8
            excelApp.CutCopyMode = False
        Else
            WScript.Echo "  -> [1/" & totalSheets & "] Sheet '" & sheetName & "' (Belum ada: disisipkan di awal beserta seluruh format/font...)"
            wsSource.Copy firstSheet ' Copy Entire Sheet Object (semua font, format & detail ikut ter-copy 100%)
        End If
    Else
        ' Untuk sheet ke-2 dan seterusnya dari File A (posisikan SETELAH sheet ke i - 1)
        Set prevSheet = wbDest.Sheets(i - 1)
        If sheetExists Then
            WScript.Echo "  -> [" & i & "/" & totalSheets & "] Sheet '" & sheetName & "' (Sudah ada: dipindahkan setelah '" & prevSheet.Name & "' & copy format/isi...)"
            wsDest.Move , prevSheet ' Move AFTER prevSheet
            wsDest.Cells.Clear
            wsSource.Cells.Copy wsDest.Cells
            ' Copy presisi untuk Lebar Kolom (Column Widths)
            wsSource.Cells.Copy
            wsDest.Cells.PasteSpecial 8 ' xlPasteColumnWidths = 8
            excelApp.CutCopyMode = False
        Else
            WScript.Echo "  -> [" & i & "/" & totalSheets & "] Sheet '" & sheetName & "' (Belum ada: disisipkan setelah '" & prevSheet.Name & "' beserta seluruh format/font...)"
            wsSource.Copy , prevSheet ' Copy Entire Sheet Object
        End If
    End If

    If Err.Number <> 0 Then
        WScript.Echo "[ERROR] Gagal menyalin / mengurutkan sheet '" & sheetName & "'."
        WScript.Echo "        Detail Error: " & Err.Description & " (Code: " & Err.Number & ")"
        Cleanup
        WScript.Quit 1
    End If
Next

' 5. Menyimpan & Menutup Workbook
WScript.Echo "[5/5] Menyimpan file tujuan dan membersihkan proses..."
wbDest.Save
If Err.Number <> 0 Then
    WScript.Echo "[ERROR] Gagal menyimpan file tujuan."
    WScript.Echo "        Detail Error: " & Err.Description & " (Code: " & Err.Number & ")"
    Cleanup
    WScript.Quit 1
End If

Cleanup
WScript.Echo "----------------------------------------"
WScript.Echo "[SUKSES] Seluruh worksheet, format, font, dan detail berhasil disalin persis seperti sumber!"
WScript.Quit 0

Sub Cleanup()
    On Error Resume Next
    If Not excelApp Is Nothing Then excelApp.CutCopyMode = False
    If Not wbSource Is Nothing Then wbSource.Close False
    If Not wbDest Is Nothing Then wbDest.Close
    If Not excelApp Is Nothing Then
        excelApp.DisplayAlerts = True
        excelApp.Quit
    End If
    Set wsSource = Nothing
    Set wsDest = Nothing
    Set prevSheet = Nothing
    Set firstSheet = Nothing
    Set wbSource = Nothing
    Set wbDest = Nothing
    Set excelApp = Nothing
End Sub
