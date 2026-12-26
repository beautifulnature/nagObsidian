```vb
Sub RestrictToTrackedChanges()
    Dim pwd As String
    pwd = "AGMSBE@1234"
    
    With ActiveDocument
        ' Make sure Track Changes is on first
        .TrackRevisions = True
        
        ' Remove any existing protection before applying a new one
        If .ProtectionType <> wdNoProtection Then
            .Unprotect Password:=pwd
        End If
        
        ' Allow only tracked changes, protected by password
        .Protect Type:=wdAllowOnlyRevisions, Password:=pwd
    End With
    
    MsgBox "Editing restricted to tracked changes."
End SubSub RestrictToTrackedChanges()
    Dim pwd As String
    pwd = "AGMSBE@1234"
    
    With ActiveDocument
        ' Make sure Track Changes is on first
        .TrackRevisions = True
        
        ' Remove any existing protection before applying a new one
        If .ProtectionType <> wdNoProtection Then
            .Unprotect Password:=pwd
        End If
        
        ' Allow only tracked changes, protected by password
        .Protect Type:=wdAllowOnlyRevisions, Password:=pwd
    End With
    
    MsgBox "Editing restricted to tracked changes."
End Sub
```