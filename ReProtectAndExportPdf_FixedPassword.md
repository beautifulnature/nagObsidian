```vb
Sub ReProtectAndExportPdf_FixedPassword()
    Dim doc As Document
    Dim pdfPath As String
    Dim baseName As String
    Dim pwd As String

    Set doc = ActiveDocument
    pwd = "AGMSBE@1234"

    If doc.Path = "" Then
        MsgBox "Please save the document first.", vbExclamation
        Exit Sub
    End If

    On Error Resume Next
    If doc.ProtectionType <> wdNoProtection Then
        doc.Unprotect Password:=pwd
    End If
    On Error GoTo 0

    doc.Protect Type:=wdAllowOnlyReading, NoReset:=True, Password:=pwd
    doc.Save

    baseName = Left(doc.Name, InStrRev(doc.Name, ".") - 1)
    pdfPath = doc.Path & "\" & baseName & ".pdf"

    doc.ExportAsFixedFormat _
        OutputFileName:=pdfPath, _
        ExportFormat:=wdExportFormatPDF, _
        CreateBookmarks:=wdExportCreateHeadingBookmarks

    MsgBox "Done: " & pdfPath, vbInformation
End Sub
```