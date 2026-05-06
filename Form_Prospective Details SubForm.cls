VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_Prospective Details SubForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Public Sub ResetDashboard()
    Me.BuildingSqftMin.Enabled = False: Me.BuildingSqftMin.Visible = False
    Me.BuildingSqftMax.Enabled = False: Me.BuildingSqftMax.Visible = False
    Me.AcresMin.Enabled = False: Me.AcresMin.Visible = False
    Me.AcresMax.Enabled = False: Me.AcresMax.Visible = False
End Sub

Private Sub AcresMax_BeforeUpdate(Cancel As Integer)

End Sub

Private Sub AcresMin_BeforeUpdate(Cancel As Integer)

End Sub

Private Sub Auto_Logo0_Click()

End Sub

Private Sub BuildingSqftMax_BeforeUpdate(Cancel As Integer)

End Sub

Private Sub Detail_Click()

End Sub

Private Sub Form_Load()
    Call ResetDashboard
End Sub

Private Sub FramePref_AfterUpdate()
    Call ResetDashboard
' Value 1 is Existing Building, Value 2 is Greenfield
    If Me.FramePref = 1 Then
        ' Show Building fields, hide/disable Greenfield
        Me.BuildingSqftMin.Enabled = True: Me.BuildingSqftMin.Visible = True
        Me.BuildingSqftMax.Enabled = True: Me.BuildingSqftMax.Visible = True
    Else
        ' Show Greenfield fields, hide/disable Building
         Me.AcresMin.Enabled = True: Me.AcresMin.Visible = True
        Me.AcresMax.Enabled = True: Me.AcresMax.Visible = True
    End If
End Sub

