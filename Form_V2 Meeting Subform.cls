VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_V2 Meeting Subform"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit
Dim blnAllowSave As Boolean
Dim blnAllowChildSave As Boolean

' archive button
Private Sub btnArchive_Click()
    If MsgBox("Archive this specific record?", vbYesNo + vbQuestion) = vbYes Then
        blnAllowChildSave = True
    Me.[Is Active] = False
    If Me.Dirty Then Me.Dirty = False
    blnAllowChildSave = False
    Me.Parent.ResetDashboard
    MsgBox "Record archived.", vbInformation
    End If
End Sub


' allow save or not
Private Sub Form_BeforeUpdate(Cancel As Integer)
    If blnAllowSave = False And blnAllowChildSave = False Then
    MsgBox "Please click the Save button to keep changes, or Cancel to discard.", vbCritical
    Cancel = True
    End If
End Sub

Private Sub btnSave_Click()
    On Error GoTo ErrorHandler
    ' 1. Check if the form actually has changes
    If Not Me.Dirty Then
    MsgBox "No changes to save.", vbInformation
    Exit Sub
    End If
    ' 2. Allow the save
    blnAllowSave = True
    ' 3. Attempt to save
    RunCommand acCmdSaveRecord
    ' 4. If we got here, it actually saved
    MsgBox "Saved successfully.", vbInformation
    ' 5. Clean up
    blnAllowSave = False
    Me.Parent.ResetDashboard
    Exit Sub
ErrorHandler:
    ' If validation fails (e.g., missing date), Access throws an error
    ' and the code jumps here, skipping the "Saved successfully" box.
    blnAllowSave = False
    MsgBox "Save failed. Please ensure all required fields (like Date) are filled.", vbCritical
End Sub


' cancel button
Private Sub btnCancel_Click()
    ' no save
    blnAllowSave = False
    ' wipe changes
    If Me.Dirty Then Me.Undo
    ' reset dashbaord
    Me.Parent.ResetDashboard
End Sub

