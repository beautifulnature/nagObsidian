```vb
Sub RemoveEditingPassword_Fixed()
    Dim doc As Document
    Dim pwd As String

    Set doc = ActiveDocument
    pwd = "AGMSBE@1234"

    On Error GoTo ErrHandler

    If doc.ProtectionType <> wdNoProtection Then
        doc.Unprotect Password:=pwd
        doc.Save
        MsgBox "Protection removed and document saved.", vbInformation
    Else
        MsgBox "Document is not protected.", vbInformation
    End If

    Exit Sub

ErrHandler:
    MsgBox "Failed to remove protection. Check password or protection type.", vbCritical
End Sub
```