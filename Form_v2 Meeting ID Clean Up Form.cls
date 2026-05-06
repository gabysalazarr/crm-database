VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_v2 Meeting ID Clean Up Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub btnSave_Click()
    On Error GoTo SaveError
    ' save correct meeting id to sharepoint to sharepoint
    If Me.Dirty Then
        Me.Dirty = False
        MsgBox "Saved to SharePoint!Re-run sync", vbInformation
    Else
        MsgBox "No changes were made to save.", vbExclamation
    End If
    DoCmd.Close acForm, Me.name
Exit_Sub:
    Exit Sub
SaveError:
    MsgBox "Could not save. Error: " & Err.Description, vbCritical
    Resume Exit_Sub
End Sub

Private Sub Form_Open(Cancel As Integer)
    ' filter to show records where Meeting ID is blank (fail safe) or where the Meeting ID doesn't exist
    Me.Filter = "[Meeting ID] Is Null OR [Meeting ID] Not In (SELECT ID FROM Meeting)"
    Me.FilterOn = True
    ' debug: if everything clean, tell user and close form
    Me.OrderBy = "[ID] DESC"
    Me.OrderByOn = True
    If Me.Recordset.RecordCount = 0 Then
        MsgBox "No records need fixing!", vbInformation
        Cancel = True
    End If
End Sub
