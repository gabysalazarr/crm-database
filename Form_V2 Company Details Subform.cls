VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_V2 Company Details Subform"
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

' save button
Private Sub btnSave_Click()
    ' allow save
    blnAllowSave = True
    ' save
    If Me.Dirty Then Me.Dirty = False
    ' no save
    blnAllowSave = False
    ' reset dashboard
    Me.Parent.ResetDashboard
    MsgBox "Saved successfully."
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

