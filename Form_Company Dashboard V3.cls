VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_Company Dashboard V3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

' --- HELPER FUNCTIONS ---
' set button states
Public Sub SetCompanyButtonsState()
    Dim btnNames As Variant
    Dim btn As Variant
    ' define all possible buttons
    btnNames = Array( _
    "btnCreateCompany", "btnUpdate", "btnEstablish", "btnCreateChild", _
    "btnArchiveCompany", "btnSaveCompany", "btnSyncMeeting", "btnSyncProspectTable", "btnCancelCompany" _
    )
    ' hide and disable all buttons
    For Each btn In btnNames
        If ControlExists(btn) Then
            Me.Controls(btn).Enabled = False
            Me.Controls(btn).Visible = False
        End If
    Next btn
    ' set properties of only the buttons needed
    Select Case Me.companyStatusFilter
        Case 1 ' Prospective
            Me.btnCreateCompany.Visible = True: Me.btnCreateCompany.Enabled = True
            Me.btnUpdate.Visible = True: Me.btnUpdate.Enabled = True
            Me.btnCreateChild.Visible = True: Me.btnCreateChild.Enabled = True
            Me.btnArchiveCompany.Visible = True: Me.btnArchiveCompany.Enabled = True
            Me.btnSyncProspectTable.Visible = True: Me.btnSyncProspectTable.Enabled = True
            Me.btnCancelCompany.Visible = True: Me.btnCancelCompany.Enabled = True
            Me.btnSaveCompany.Visible = True: Me.btnSaveCompany.Enabled = True
            Me.btnEstablish.Visible = True: Me.btnEstablish.Enabled = True
        Case 2 ' Establsihed
            Me.btnCreateCompany.Visible = True: Me.btnCreateCompany.Enabled = True
            Me.btnUpdate.Visible = True: Me.btnUpdate.Enabled = True
            Me.btnCreateChild.Visible = True: Me.btnCreateChild.Enabled = True
            Me.btnArchiveCompany.Visible = True: Me.btnArchiveCompany.Enabled = True
            Me.btnSyncMeeting.Visible = True: Me.btnSyncMeeting.Enabled = True
            Me.btnCancelCompany.Visible = True: Me.btnCancelCompany.Enabled = True
            Me.btnSaveCompany.Visible = True: Me.btnSaveCompany.Enabled = True
        Case 3 ' Archive nothing
            
    End Select
End Sub

' set report states
Public Sub SetReportState()
    Dim rptNames As Variant
    Dim rpt As Variant
    ' define all possible buttons
    rptNames = Array( _
    "btnArchiveReport", "btnActivityReport", "btnTagReport", "btnCompanyReport", _
    "btnProspectReport", "btnContactInfoReport", "btnCompanyDetails", "btnMeetingReport" _
    )
    ' hide and disable all buttons
    For Each rpt In rptNames
        If ControlExists(rpt) Then
            Me.Controls(rpt).Enabled = False
            Me.Controls(rpt).Visible = False
        End If
    Next rpt
    ' set properties of only the rpt needed
    Select Case Me.companyStatusFilter
        Case 1 ' Prospective
            Me.btnCompanyReport.Visible = True: Me.btnCompanyReport.Enabled = True
            Me.btnProspectReport.Visible = True: Me.btnProspectReport.Enabled = True
            Me.btnContactInfoReport.Visible = True: Me.btnContactInfoReport.Enabled = True
            Me.btnCompanyDetails.Visible = True: Me.btnCompanyDetails.Enabled = True
            Me.btnMeetingReport.Visible = True: Me.btnMeetingReport.Enabled = True
        Case 2 ' Establsihed
            Me.btnActivityReport.Visible = True: Me.btnActivityReport.Enabled = True
            Me.btnTagReport.Visible = True: Me.btnTagReport.Enabled = True
            Me.btnCompanyReport.Visible = True: Me.btnCompanyReport.Enabled = True
            Me.btnProspectReport.Visible = True: Me.btnProspectReport.Enabled = True
            Me.btnContactInfoReport.Visible = True: Me.btnContactInfoReport.Enabled = True
            Me.btnCompanyDetails.Visible = True: Me.btnCompanyDetails.Enabled = True
            Me.btnMeetingReport.Visible = True: Me.btnMeetingReport.Enabled = True
        Case 3 ' Archive nothing
            Me.btnArchiveReport.Visible = True: Me.btnArchiveReport.Enabled = True
    End Select
End Sub

' show only specified tab pages depending on mode
Public Sub ShowOnlyPages(tabCtl As TabControl, pageNames As Variant)
    Dim pg As Page
    Dim name As Variant
    ' hide all pages
    For Each pg In tabCtl.Pages
        pg.Visible = False
    Next pg
    ' show only pages on list
    For Each name In pageNames
        If ControlExists(CStr(name)) Then
            tabCtl.Pages(CStr(name)).Visible = True
        End If
    Next name
    ' set focus to first visble page
    If UBound(pageNames) >= 0 Then
        tabCtl.Value = tabCtl.Pages(CStr(pageNames(0))).PageIndex
    End If
End Sub

' prevent crashes
Public Function ControlExists(ByVal ctrlName As Variant) As Boolean
    On Error Resume Next
    ControlExists = Not Me.Controls(ctrlName) Is Nothing
End Function

' open subforms with correct properties corresponding to new/update
Private Sub PrepareSubform(subformControl As SubForm, allowNew As Boolean)
    ' is subform loaded
    If subformControl.SourceObject = "" Then Exit Sub
    On Error GoTo ErrorHandler
    With subformControl.Form
        .AllowAdditions = allowNew
        .AllowEdits = True
        ' open to new record
        If allowNew Then
            subformControl.SetFocus
            .Recordset.AddNew
        Else
            .Requery
        End If
    End With
    Exit Sub
ErrorHandler:
    If Err.Number = 2467 Then Resume Next
End Sub

' toggle archive across multiple subforms if needed
Public Sub ToggleArchiveOnSubforms(isVisible As Boolean, subformNames As Variant)
    Dim sfName As Variant
    Dim ctrl As Control
    For Each sfName In subformNames
        ' Check if the subform control itself exists on the dashboard
        If ControlExists(CStr(sfName)) Then
            Set ctrl = Me.Controls(CStr(sfName))
            ' Ensure it is actually a subform and has a form loaded
            On Error Resume Next
            If Not ctrl.Form Is Nothing Then
                ' Target the button inside the subform
                ctrl.Form!btnArchive.Visible = isVisible
            End If
            On Error GoTo 0
        End If
    Next sfName
End Sub

' subform array
Public Sub ToggleChildArchive(isVisible As Boolean)
    ToggleArchiveOnSubforms isVisible, Array( _
        "V2 Contact Info Subform", _
        "V2 Company Details Subform", _
        "V2 Meeting Subform", _
        "Prospective Details Subform", _
        "V2 Prospect Table Subform" _
    )
End Sub

' requery to hid archive buttons when switching between update and new
Public Sub RequeryAllSubforms()
    Me.[V2 Contact Info Subform].Requery
    Me.[V2 Company Details Subform].Requery
    Me.[V2 Meeting Subform].Requery
    Me.[V2 Prospect Table Subform].Requery
    Me.[Prospective Details SubForm].Requery
End Sub

' archive child records of archived companies
Private Sub SyncChildArchive(strTableName As String, lngCompanyID As Long)
    Dim strSQL As String
    ' ensure child table stays in sync with the parent's status
    strSQL = "UPDATE [" & strTableName & "] SET [Is Active] = False " & _
    "WHERE [Company ID] = " & lngCompanyID
    DoCmd.SetWarnings False
    DoCmd.RunSQL strSQL
    DoCmd.SetWarnings True
End Sub

' reset dashboard back to neutral state
Public Sub ResetDashboard()
    ' focus
    Me.cboSearchCompany.SetFocus
    ' hide tabCtl and archive child buttons
    Me.tabCtl.Visible = False
    'Call ToggleChildArchive(False)
    ' Instead of acNewRec, we filter to an impossible ID to keep it truly blank
    Me.Filter = "[ID] = 0"
    Me.FilterOn = True
    ' move to new record
    'DoCmd.GoToRecord , , acNewRec
    ' set seachbar to null
    Me.cboSearchCompany = Null
End Sub


' --- FORM ---
' hide archive text box
Private Sub Form_Current()
    If Me.[Company Status ID] = 3 Then
        Me.archiveType.Visible = True
    Else
        Me.archiveType.Visible = False
    End If
End Sub

' form loads with everything blank and locked
Private Sub Form_Load()
    ' lock search bar
    Me.companyStatusFilter = Null
    Me.cboSearchCompany = Null
    Me.tabCtl.Visible = False
    ' diable inputs and buttons
    Me.AllowAdditions = False
    Me.btnCreateCompany.Enabled = False
    Me.btnSaveCompany.Enabled = False
    ' keep records from showing
    Me.Filter = "[ID] = 0"
    Me.FilterOn = True
End Sub

' --- HEADER ---
' company search bar
Private Sub cboSearchCompany_AfterUpdate()
    If IsNull(Me.cboSearchCompany) Then Exit Sub
    ' hide table after search
    Me.tabCtl.Visible = False
    ' release blank filter
    Me.Filter = ""
    Me.FilterOn = False
    ' find record
    Dim rs As Object
    Set rs = Me.Recordset.Clone
    rs.FindFirst "[ID] = " & Me.cboSearchCompany
    If Not rs.NoMatch Then
        Me.Bookmark = rs.Bookmark
    End If
End Sub

' if company not in search bar
Private Sub cboSearchCompany_NotInList(NewData As String, Response As Integer)
    Response = acDataErrContinue
    If MsgBox("'" & NewData & "' is not in the system. Add it?", vbYesNo + vbQuestion) = vbYes Then
        ' prevent stuck
        Me.cboSearchCompany.Undo
        ' go to blank record with passed arg and focus on field
        DoCmd.GoToRecord , , acNewRec
        Me.[Company Name] = NewData
        Me.[Company Name].SetFocus
        ' tabs stay hidden
        Me.tabCtl.Visible = False
    Else
        Me.cboSearchCompany.Undo
    End If
End Sub

' toggle between prospective, established, archived mode
Private Sub companyStatusFilter_AfterUpdate()
    ' refresh search list
    Me.cboSearchCompany.Requery
    Me.cboSearchCompany = Null
    Me.cboSearchCompany.SetFocus
    ' handle addition properties
    If Me.companyStatusFilter = 3 Then ' archive cannot add new company.. still like to see fields
        Me.AllowAdditions = False
    Else ' for prospective and established mode, user can add new companies
        Me.AllowAdditions = True
    End If
    ' button properties
    SetCompanyButtonsState
    ' report propeties
    SetReportState
    'keep records blank until search
    Me.Filter = "[ID] = 0"
    Me.FilterOn = True
    ' hide tabctl
    Me.tabCtl.Visible = False
End Sub

' --- BUTTONS ---
' new company button
Private Sub btnCreateCompany_Click()
    ' clear fields and go to new record
    Me.cboSearchCompany = Null
    Me.FilterOn = False
    DoCmd.GoToRecord , , acNewRec
    ' hide tabCtl
    Me.tabCtl.Visible = False
    ' enable save/cancel buttons
    Me.btnSaveCompany.Enabled = True
    Me.btnCancelCompany.Enabled = True
End Sub
    
' archive company and related records button
Private Sub btnArchiveCompany_Click()
    If IsNull(Me.ID) Or Me.NewRecord Then Exit Sub
    If MsgBox("Archive this company and related record?", vbYesNo + vbExclamation) = vbYes Then
        blnAllowCompanySave = True
        ' store current status before changing it to 3
        Me.[Previous Status ID] = Me.[Company Status ID]
        ' set to archive status and save
        Me.[Company Status ID] = 3
        Me.[Is Active] = False
        If Me.Dirty Then Me.Dirty = False
        blnAllowCompanySave = False
        ' archive correct children depnding on mode
        Call SyncChildArchive("Contact Info", Me.ID)
        Call SyncChildArchive("Meeting", Me.ID)
        Call SyncChildArchive("Company Details", Me.ID)
        Call SyncChildArchive("Prospect Table", Me.ID)
        Call SyncChildArchive("Prospective Details", Me.ID)
        ' clean up
        Me.cboSearchCompany.Requery
        DoCmd.GoToRecord , , acNewRec
        Me.tabCtl.Visible = False
    End If
End Sub

' save company button
Private Sub btnSaveCompany_Click()
    ' validate company name inputted
    If IsNull(Me.[Company Name]) Or Me.[Company Name] = "" Then
        MsgBox "Please enter the Company Name.", vbCritical
        Exit Sub
    End If
    ' set the status field to current mode
    Me.[Company Status ID] = Me.companyStatusFilter
    ' set Is Active to true
    If Me.NewRecord Then
        Me.[Is Active] = True
    End If
    ' save and reset
    blnAllowCompanySave = True
    If Me.Dirty Then Me.Dirty = False
    blnAllowCompanySave = False
    ' refresh search
    Me.cboSearchCompany.Requery
    Call ResetDashboard
End Sub

' cancel company button
Private Sub btnCancelCompany_Click()
    blnAllowCompanySave = True
    If Me.Dirty Then Me.Undo
    blnAllowCompanySave = False
    Call ResetDashboard
    MsgBox "Changes Discarded.", vbInformation
End Sub

' new child button
Private Sub btnCreateChild_Click()
    If IsNull(Me.cboSearchCompany) Then Exit Sub
    Me.tabCtl.Visible = True
    Select Case Me.companyStatusFilter
        Case 1 ' Prospective
            ShowOnlyPages Me.tabCtl, Array("Prospect Table", "Prospective Details")
            PrepareSubform Me.[V2 Prospect Table Subform], True
            PrepareSubform Me.[Prospective Details SubForm], True
            RequeryAllSubforms
            ToggleChildArchive False
        Case 2 ' Established
            ShowOnlyPages Me.tabCtl, Array("Contact Info", "Company Details", "Meeting")
            ' Set the main subform to allow new records
            PrepareSubform Me.[V2 Contact Info Subform], True
            ' Set the others to just display/edit existing data to avoid focus crashes
            PrepareSubform Me.[V2 Company Details Subform], True
            PrepareSubform Me.[V2 Meeting Subform], True
            RequeryAllSubforms
            ToggleChildArchive False
            Me.[V2 Contact Info Subform].SetFocus
        ' no case for archive because button is hidden in that mode
    End Select
End Sub

' update child button
Private Sub btnUpdate_Click()
    If IsNull(Me.cboSearchCompany) Then Exit Sub
    Me.tabCtl.Visible = True
    Select Case Me.companyStatusFilter
        Case 1 ' Prospective
            ShowOnlyPages Me.tabCtl, Array("Prospect Table", "Prospective Details")
            PrepareSubform Me.[V2 Prospect Table Subform], False
            PrepareSubform Me.[Prospective Details SubForm], False
            RequeryAllSubforms
            ToggleChildArchive True
        Case 2 ' Established
            ShowOnlyPages Me.tabCtl, Array("Contact Info", "Company Details", "Meeting")
            ' Set the main subform to allow new records
            PrepareSubform Me.[V2 Contact Info Subform], False
            ' Set the others to just display/edit existing data to avoid focus crashes
            PrepareSubform Me.[V2 Company Details Subform], False
            PrepareSubform Me.[V2 Meeting Subform], False
            RequeryAllSubforms
            ToggleChildArchive True
            Me.[V2 Contact Info Subform].SetFocus
    End Select
End Sub

'sync prospects button
Private Sub btnSyncProspectTable_Click()

End Sub

' sync meeting button
Private Sub btnSyncMeeting_Click()
    Dim db As DAO.Database
    Dim movedCount As Long
    Dim remainingBroken As Long
    Set db = CurrentDb
    ' append queries
    db.Execute "Append Query Tag"
    movedCount = db.RecordsAffected
    db.Execute "Tag Link Query"
    ' check for stuck records
    remainingBroken = DCount("*", "PowerAutomateAccessTags", "[Meeting ID] Is Null OR [Meeting ID] Not In (SELECT ID FROM Meeting)")
    ' report success, failure
    If movedCount > 0 And remainingBroken = 0 Then
        MsgBox "Success! All " & movedCount & " records synced.", vbInformation, "Sync Complete"
    ElseIf remainingBroken > 0 Then
        ' offer cleanup form
        If MsgBox(movedCount & " records moved, but " & remainingBroken & " are stuck due to ID errors." & vbCrLf & _
            "Open the Cleanup Form to fix them now?", vbYesNo + vbExclamation, "Partial Sync") = vbYes Then
            DoCmd.OpenForm "V2 Meeting ID Clean Up Form"
        End If
    Else
        MsgBox "No new records were ready to sync.", vbInformation
    End If
        Me.Refresh
End Sub

' establish a prospective company
Private Sub btnEstablish_Click()
    ' no record
    If IsNull(Me.ID) Or Me.NewRecord Then Exit Sub
    If MsgBox("Promote this Prospect to an Established Client?", vbYesNo + vbQuestion) = vbYes Then
        blnAllowCompanySave = True
        ' change company status and save the change
        Me.[Company Status ID] = 2
        If Me.Dirty Then Me.Dirty = False
        blnAllowCompanySave = False
        ' refresh
        Me.cboSearchCompany.Requery
        DoCmd.GoToRecord , , acNewRec
        Me.tabCtl.Visible = False
        MsgBox "Company promoted to Established status!", vbInformation
    End If
End Sub

' --- REPORTS ---
' Company Report
Private Sub btnCompanyReport_Click()
    Dim strWhere As String
    ' if a company is selected, filter report to that company
    If Not IsNull(Me.cboSearchCompany) Then
        strWhere = "[ID] = " & Me.cboSearchCompany
    Else
        ' no filter, show all companies
        strWhere = vbNullString
    End If
    DoCmd.OpenReport "Company Report", acViewReport, , strWhere
End Sub

' Prospect Report
Private Sub btnProspectReport_Click()
Dim strWhere As String
    ' if a company is selected, filter report to that company
    If Not IsNull(Me.cboSearchCompany) Then
        strWhere = "[Company ID] = " & Me.cboSearchCompany
    Else
        ' no filter, show full report
        strWhere = vbNullString
    End If
    DoCmd.OpenReport "Prospect Table Report", acViewReport, , strWhere
End Sub

' Contact Info Report
Private Sub btnContactInfoReport_Click()
    Dim strWhere As String
    ' if a company is selected, filter report to that company
    If Not IsNull(Me.cboSearchCompany) Then
        strWhere = "[Company ID] = " & Me.cboSearchCompany
    Else
        ' no filter, show full report
        strWhere = vbNullString
    End If
    DoCmd.OpenReport "Contact Info Report", acViewReport, , strWhere
End Sub

' Company Details Report
Private Sub btnCompanyDetails_Click()
    Dim strWhere As String
    ' if company selected, filter by company and active
    If Not IsNull(Me.cboSearchCompany) Then
        strWhere = "[Company ID] = " & Me.cboSearchCompany
    Else ' no filter show full report
        strWhere = vbNullString
    End If
    DoCmd.OpenReport "Company Details Report", acViewReport, , strWhere
End Sub

' Meetings Report
Private Sub btnMeetingReport_Click()
    Dim strWhere As String
    ' if company selected, filter by company and active
    If Not IsNull(Me.cboSearchCompany) Then
        strWhere = "[Company ID] = " & Me.cboSearchCompany
    Else ' no company selected, show all active
        strWhere = vbNullString
    End If
    DoCmd.OpenReport "Meeting Report", acViewReport, , strWhere
End Sub

' Tag Report
Private Sub btnTagReport_Click()
    Dim strWhere As String
    ' tag must be selected to search, otherwise lwk a unfiltered meeting report
    If IsNull(Me.cboTagSearch) Then
        MsgBox "Please select a tag first.", vbCritical
        Exit Sub
    End If
    strWhere = "Tags.Tag = '" & Me.cboTagSearch & "'"
    DoCmd.OpenReport "Tag Report", acViewReport, , strWhere
    Me.cboTagSearch = Null
End Sub

' Activity Report
Private Sub btnActivityReport_Click()
    Dim strWhere As String
    ' if company selected, filter by company and active
    If Not IsNull(Me.cboSearchCompany) Then
         strWhere = "[Company ID] = " & Me.cboSearchCompany
    Else ' no company selected, show all active meetings (last thirty days)
        strWhere = vbNullString
    End If
    DoCmd.OpenReport "Activity Report", acViewReport, , strWhere
End Sub

' Archive Report
Private Sub btnArchiveReport_Click()
    Dim strWhere As String
    ' if company selected, filter by company and activity
    If Not IsNull(Me.cboSearchCompany) Then
        strWhere = "[ID] = " & Me.cboSearchCompany
    Else ' no filter show full report
        strWhere = vbNullString
    End If
    DoCmd.OpenReport "Archive Company Report", acViewReport, , strWhere
End Sub



