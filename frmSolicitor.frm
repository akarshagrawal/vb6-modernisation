VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmSolicitor 
   BackColor       =   &H80000018&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Solicitor"
   ClientHeight    =   4125
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9225
   Icon            =   "frmSolicitor.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4125
   ScaleWidth      =   9225
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraCase 
      BackColor       =   &H80000018&
      BorderStyle     =   0  'None
      Caption         =   " "
      Height          =   1695
      Left            =   120
      TabIndex        =   15
      Top             =   720
      Width           =   8895
      Begin VB.ComboBox cmbYear 
         Height          =   315
         ItemData        =   "frmSolicitor.frx":0442
         Left            =   6240
         List            =   "frmSolicitor.frx":048B
         TabIndex        =   1
         Text            =   " "
         Top             =   120
         Width           =   1095
      End
      Begin VB.ComboBox cmbSStat 
         Height          =   315
         ItemData        =   "frmSolicitor.frx":0519
         Left            =   6240
         List            =   "frmSolicitor.frx":0523
         TabIndex        =   6
         Text            =   " "
         Top             =   1200
         Width           =   1215
      End
      Begin MSMask.MaskEdBox mskSDate 
         Height          =   330
         Left            =   6240
         TabIndex        =   5
         Top             =   720
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   12
         Format          =   "dd-mm-yyyy"
         Mask            =   "(##-##-####)"
         PromptChar      =   "_"
      End
      Begin VB.ComboBox cmbSCourt 
         Height          =   315
         Left            =   2520
         TabIndex        =   4
         Text            =   " "
         Top             =   1200
         Width           =   2280
      End
      Begin VB.ComboBox cmbSLawyer 
         Height          =   315
         Left            =   2520
         TabIndex        =   3
         Text            =   " "
         Top             =   600
         Width           =   2280
      End
      Begin VB.ComboBox cmbSCaseNo 
         Height          =   315
         Left            =   2520
         TabIndex        =   2
         Text            =   " "
         Top             =   120
         Width           =   2280
      End
      Begin VB.Label lblYear 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   " Year"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   225
         Left            =   5640
         TabIndex        =   21
         Top             =   120
         Width           =   420
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Case No"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   225
         Left            =   240
         TabIndex        =   20
         Top             =   120
         Width           =   660
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Status"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   225
         Left            =   5550
         TabIndex        =   19
         Top             =   1200
         Width           =   510
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Date"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   225
         Left            =   5685
         TabIndex        =   18
         Top             =   720
         Width           =   375
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Court in which case came up"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   225
         Left            =   240
         TabIndex        =   17
         Top             =   1200
         Width           =   2250
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Name of the Lawyer"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   225
         Left            =   240
         TabIndex        =   16
         Top             =   600
         Width           =   1575
      End
   End
   Begin VB.CommandButton cmdReport 
      BackColor       =   &H00E0E0E0&
      Caption         =   " &Report"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   8280
      Picture         =   "frmSolicitor.frx":0530
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   3120
      Width           =   735
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Add"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   720
      TabIndex        =   0
      Top             =   3360
      Width           =   1095
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&xit"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   6720
      TabIndex        =   11
      Top             =   3360
      Width           =   1095
   End
   Begin VB.CommandButton cmdsave 
      Caption         =   "&Save/Update"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   1920
      TabIndex        =   7
      Top             =   3360
      Width           =   1095
   End
   Begin VB.CommandButton cmdview 
      Caption         =   "&View"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   3120
      TabIndex        =   8
      Top             =   3360
      Width           =   1095
   End
   Begin VB.CommandButton cmddel 
      Caption         =   "&Delete"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   4320
      TabIndex        =   9
      Top             =   3360
      Width           =   1095
   End
   Begin VB.CommandButton cmdcancel 
      Caption         =   "&Cancel"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   5520
      TabIndex        =   10
      Top             =   3360
      Width           =   1095
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid flexSol 
      Height          =   2415
      Left            =   80
      TabIndex        =   13
      Top             =   2520
      Visible         =   0   'False
      Width           =   9150
      _ExtentX        =   16140
      _ExtentY        =   4260
      _Version        =   393216
      BackColor       =   16777215
      ForeColor       =   0
      Rows            =   6
      Cols            =   6
      ForeColorFixed  =   16711680
      BackColorBkg    =   16777215
      AllowBigSelection=   0   'False
      ScrollBars      =   2
      FormatString    =   "Sno|Case No             |    Name of the lawyer  |Court in which case came up |Court Date  |Pay Stat"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   6
      _Band(0).GridLinesBand=   1
      _Band(0).TextStyleBand=   0
      _Band(0).TextStyleHeader=   0
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00E0E0E0&
      BackStyle       =   1  'Opaque
      Height          =   540
      Left            =   600
      Shape           =   4  'Rounded Rectangle
      Top             =   3240
      Width           =   7380
   End
   Begin VB.Label Label25 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "List of lawyers who were engaged and Perticulars of payment made"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   1680
      TabIndex        =   14
      Top             =   120
      Width           =   6540
   End
   Begin VB.Shape Shape3 
      BackColor       =   &H80000018&
      BackStyle       =   1  'Opaque
      Height          =   4095
      Left            =   0
      Shape           =   4  'Rounded Rectangle
      Top             =   0
      Width           =   9200
   End
   Begin VB.Menu Sol 
      Caption         =   "Solicitor"
      Visible         =   0   'False
      Begin VB.Menu Sol_Save 
         Caption         =   "&Save"
         Enabled         =   0   'False
      End
      Begin VB.Menu SolS_Gap 
         Caption         =   "-"
      End
      Begin VB.Menu Sol_Del 
         Caption         =   "&Delete"
      End
   End
End
Attribute VB_Name = "frmSolicitor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmbSCaseNo_GotFocus()

'    sRno = flexSol.Row
'    cmbSCaseNo.Visible = True
'    cmbSLawyer.Visible = False
'    cmbSCourt.Visible = False
'    mskSDate.Visible = False
'    cmbSStat.Visible = False
End Sub

Private Sub cmbSCaseNo_LostFocus()
    cmbSLawyer.SetFocus
'    If cmbSCaseNo.Text = "" Then GoTo 11
'        flexSol.TextMatrix(flexSol.Row, 1) = cmbSCaseNo.Text
'11
'        cmbSCaseNo.Visible = False
'        cmbSLawyer.Visible = True
'        cmbSLawyer.SetFocus
'        cmbSCaseNo.Text = ""
End Sub

Private Sub cmbSCourt_GotFocus()
    
'    cmbSCaseNo.Visible = False
'    cmbSLawyer.Visible = False
'    cmbSCourt.Visible = True
'    mskSDate.Visible = False
'    cmbSStat.Visible = False
'    If cmbSCourt.Text = "" Then GoTo 33
'    flexSol.TextMatrix(flexSol.Row, 3) = cmbSCourt.Text
'33
End Sub

Private Sub cmbSCourt_LostFocus()
    mskSDate.SetFocus
'If cmbSCourt.Text = "" Then GoTo 33
'    flexSol.TextMatrix(flexSol.Row, 3) = cmbSCourt.Text
'33
'    mskSDate.Visible = True
'    mskSDate.SetFocus
'    cmbSCourt.Text = ""
    
End Sub

Private Sub cmbSLawyer_GotFocus()
    
'    cmbSCaseNo.Visible = False
'    cmbSLawyer.Visible = True
'    cmbSCourt.Visible = False
'    mskSDate.Visible = False
'    cmbSStat.Visible = False

End Sub

Private Sub cmbSLawyer_LostFocus()
    cmbSCourt.SetFocus
'    If cmbSLawyer.Text = "" Then GoTo 22
'        flexSol.TextMatrix(flexSol.Row, 2) = cmbSLawyer.Text
'22
'        cmbSLawyer.Visible = False
'        cmbSCourt.Visible = True
'        cmbSCourt.SetFocus
'        cmbSLawyer.Text = ""
End Sub

Private Sub cmbSStat_GotFocus()
'    cmbSCaseNo.Visible = False
'    cmbSLawyer.Visible = False
'    cmbSCourt.Visible = False
'    mskSDate.Visible = False
'    cmbSStat.Visible = True
    
End Sub

Private Sub cmbSStat_KeyPress(KeyAscii As Integer)
'With flexSol
'    If KeyAscii = 13 Then
'        .Rows = .Rows + 1
'        .Row = .Row
'        flexSol_RowColChange
'        cmbSStat.Visible = False
'       flexSol.Col = 1
'    Else
'        .Text = .Text & Chr(KeyAscii)
'    End If
'
'End With
End Sub

Private Sub cmbSStat_LostFocus()
'If cmbSStat.Text = "" Then GoTo 55
'    flexSol.TextMatrix(flexSol.Row, 5) = cmbSStat.Text
'55
'    cmbSStat.Visible = True
'     cmbSStat.Text = ""
'    cmdsave.SetFocus
End Sub

Private Sub cmbYear_LostFocus()
'    cmbSCaseNo.SetFocus
'    mskSDate.SetFocus
End Sub

Private Sub cmdAdd_Click()
    Call cAdd(frmSolicitor)
    Call ClearValues(frmSolicitor)
    
    Set Rs = Nothing
    Qry = "select * from Solicitor_Master"
    'DataConnection
    Rs.Open Qry, cN, adOpenKeyset, adLockOptimistic
    Rs.AddNew
    f = True
End Sub

Private Sub cmdcancel_Click()
    Call cRefresh(frmSolicitor)
    Call ClearValues(frmSolicitor)
    flexSol.Clear
    flexSol.FormatString = "Sno|Case No             |    Name of the lawyer  |Court in which case came up |Court Date  |Pay Stat"
    flexSol.Visible = False
    flexSol.Top = 2520
    fraCase.Visible = True
    cmbSCaseNo.Visible = True
    cmbSLawyer.Visible = True
    cmbSCourt.Visible = True
    mskSDate.Visible = True
    cmbSStat.Visible = True
End Sub

Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub cmdReport_Click()
With ItEnvironment
    If .ItConnection.State <> 0 Then
        .ItConnection.Close
        .ItConnection.Open
        .Solicitor_Det_Grouping Trim(cmbYear.Text)
        SolicitorRpt.Show
    Else
        .ItConnection.Open
        .Solicitor_Det_Grouping Trim(cmbYear.Text)
        SolicitorRpt.Show
    End If
End With
End Sub

Private Sub cmdsave_Click()
Dim cIc As Integer
Set cRs = Nothing
    cSQl = "Select * from Solicitor_Master"
    cRs.Open cSQl, cN, adOpenKeyset, adLockOptimistic

If f = True Then
    'For cIc = 1 To .Rows - 1
        cRs.AddNew
        cRs("Year") = cmbYear.Text
        cRs("Case_No") = cmbSCaseNo.Text
        cRs("Court_Name") = cmbSCourt.Text
        cRs("Lawyer_Name") = cmbSLawyer.Text
        cRs("CDate") = Mid(mskSDate.Text, 2, Len(Trim(mskSDate.Text)) - 2)
        cRs("Pay_Stat") = cmbSStat.Text

        Confirm
            If msg = vbYes Then
                cRs.Update
                
            Else
                cRs.CancelUpdate
            End If
            Set cRs = Nothing

ElseIf f = False Then
        cSQl = "Select * from Solicitor_Master where Case_no ='" & Trim(cmbSCaseNo.Text) & "' and Court_Name ='" & Trim(cmbSCourt.Text) & "' and cDate='" & Trim(mskSDate.Text) & "'"
        cRs.Open cSQl, cN, adOpenKeyset, adLockOptimistic
    With flexSol
    For cIc = 1 To .Rows - 1
        cRs("Case_No") = .TextMatrix(cIc, 1)
        cRs("Lawyer_Name") = .TextMatrix(cIc, 2)
        cRs("Court_Name") = .TextMatrix(cIc, 3)
        cRs("CDate") = Mid(.TextMatrix(cIc, 4), 2, Len(Trim(.TextMatrix(cIc, 4))) - 2)
        cRs("Pay_Stat") = .TextMatrix(cIc, 5)
        speConfirm (.TextMatrix(cIc, 1))
      If msg = vbYes Then
        cRs.Update
      Else
        cRs.CancelUpdate
      End If
    Next cIc

    End With

        Set cRs = Nothing
      

End If

End Sub

Private Sub cmdview_Click()
    Call cView(frmSolicitor)
    qTable = "Solicitor_Master"
    cngForm = "frmSolicitor"
    frmLov.Show
End Sub

Private Sub flexSol_GotFocus()
  If flexSol.Col = 1 Then
    cmbSCaseNo.Visible = True
  End If
End Sub

Private Sub flexSol_KeyPress(KeyAscii As Integer)
On Error Resume Next
    With flexSol
    
'
'        If KeyAscii = vbKeyBack Then
'                .Text = Left(.TextMatrix(.Row, .Col), (Len(.TextMatrix(.Row, .Col)) - 1))
'        ElseIf KeyAscii = 13 Then
'
'                .Rows = .Rows + 1
'                .Row = .Row + 1
'                .TextMatrix(.Row, 0) = .Row
'            If .Rows > 8 Then
'
'                 cmbSCaseNo.Top = .Top + (8 * 330)
'                 cmbSLawyer.Top = .Top + (8 * 330)
'                 cmbSCourt.Top = .Top + (8 * 330)
'                 mskSDate.Top = .Top + (8 * 330)
'                 cmbSStat.Top = .Top + (8 * 330)
'
'
'
'                GoTo 15
'            End If
'
'                cmbSCaseNo.Top = .Top + Val(.Row) * 330
'                 cmbSLawyer.Top = .Top + Val(.Row) * 330
'                 cmbSCourt.Top = .Top + Val(.Row) * 330
'                 mskSDate.Top = .Top + Val(.Row) * 330
'                 cmbSStat.Top = .Top + Val(.Row) * 330
'15
'                cmbSCaseNo.Visible = True
'                cmbSLawyer.Visible = True
'                cmbSCourt.Visible = True
'                mskSDate.Visible = True
'                cmbSStat.Visible = True
'                cmbSCaseNo.SetFocus

                  .Col = 1
'                cmbSCaseNo.Visible = True
'
'          Else
'
'            .Text = .Text & Chr(KeyAscii)
'        End If
'    End With
'If Err Then
'    MsgBox Err.Description
'End If

End Sub

Private Sub flexSol_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
If Button = 2 Then
    frmSolicitor.PopupMenu Sol
End If
End Sub

Private Sub flexSol_RowColChange()
'On Error Resume Next
'        Dim bVal As String
'        Dim ic As Integer
'    With flexSol
'    .Row = .Row
'    If .Col = 1 Then
'        cmbSCaseNo.Visible = True
'        cmbSLawyer.Visible = False
'        cmbSCourt.Visible = False
'        mskSDate.Visible = False
'        cmbSStat.Visible = False
'
'    ElseIf .Col = 2 Then
'        cmbSCaseNo.Visible = False
'        cmbSLawyer.Visible = True
'        cmbSCourt.Visible = False
'        mskSDate.Visible = False
'        cmbSStat.Visible = False
'
'    ElseIf .Col = 3 Then
'        cmbSCaseNo.Visible = False
'        cmbSLawyer.Visible = False
'        cmbSCourt.Visible = True
'        mskSDate.Visible = False
'        cmbSStat.Visible = False
'    ElseIf .Col = 4 Then
'        cmbSCaseNo.Visible = False
'        cmbSLawyer.Visible = False
'        cmbSCourt.Visible = False
'        mskSDate.Visible = True
'        cmbSStat.Visible = False
'    ElseIf .Col = 5 Then
'        cmbSCaseNo.Visible = False
'        cmbSLawyer.Visible = False
'        cmbSCourt.Visible = False
'        mskSDate.Visible = False
'        cmbSStat.Visible = True
'    End If
'
'        .TextMatrix(1, 0) = 1
'        .TextMatrix(.Row, 0) = .Row
'        If .Row > 8 Then
'                 cmbSCaseNo.Top = .Top + (8 * 330)
'                 cmbSCourt.Top = .Top + (8 * 330)
'                 cmbSLawyer.Top = .Top + (8 * 330)
'                 mskSDate.Top = .Top + (8 * 330)
'                 cmbSStat.Top = .Top + (8 * 330)
'                 'cmbSStat.Top = .ScrollBars + 330
'
'                GoTo 25
'            End If
'
'                'cmbSStat.Visible = False
'                'cmbSCaseNo.Visible = True
'
'                cmbSCaseNo.Top = Val(flexSol.Row) * 330 + 720
'                cmbSCourt.Top = Val(flexSol.Row) * 330 + 720
'                cmbSLawyer.Top = Val(flexSol.Row) * 330 + 720
'                mskSDate.Top = Val(flexSol.Row) * 330 + 720
'                cmbSStat.Top = Val(flexSol.Row) * 330 + 720
'
'
'25
'
'
'    End With

End Sub

Private Sub flexSol_SelChange()
'With flexSol
'    .Row = .Row
'    If .Col = 1 Then
'
'        cmbSCaseNo.Visible = True
'        cmbSCaseNo.Left = .CellLeft
'
'    ElseIf .Col = 2 Then
'        cmbSLawyer.Left = .CellLeft
'        cmbSLawyer.Visible = True
'    ElseIf .Col = 3 Then
'        cmbSCourt.Left = .CellLeft
'        cmbSCourt.Visible = True
'    ElseIf .Col = 4 Then
'        mskSDate.Left = .CellLeft
'        mskSDate.Visible = True
'    ElseIf .Col = 5 Then
'        cmbSStat.Left = .CellLeft
'        cmbSStat.Visible = True
'
'    End If
'End With
End Sub

Private Sub Form_Load()
nStr = "0123456789."
    DataConnection
    Call Main_Name("Solicitor")
  'CValidation
'    cmbSCaseNo.Visible = False
'    cmbSLawyer.Visible = False
'    cmbSCourt.Visible = False
'    mskSDate.Visible = False
'    cmbSStat.Visible = False
End Sub
Private Sub CValidation()
Dim vCSql As String
Dim vcInt As Integer
vCSql = "Select * from Case_Master"
Set Rs = Nothing
Rs.Open vCSql, cN, adOpenKeyset, adLockOptimistic

If Rs.RecordCount <> 0 Then
    For vcInt = 1 To Rs.RecordCount
        cmbSCaseNo.AddItem Rs("Case_No")
    Next vcInt
End If

Set Rs = Nothing
vCSql = "Select * from Court"
Rs.Open vCSql, cN, adOpenKeyset, adLockOptimistic

If Rs.RecordCount <> 0 Then
    For vcInt = 1 To Rs.RecordCount
        cmbSCourt.AddItem Rs("C_Code")
    Next vcInt
End If

Set Rs = Nothing
vCSql = "Select * from Lawyer_Det"
Rs.Open vCSql, cN, adOpenKeyset, adLockOptimistic

If Rs.RecordCount <> 0 Then
    For vcInt = 1 To Rs.RecordCount
        cmbSLawyer.AddItem Rs("Lawyer_Name")
    Next vcInt
End If
Set Rs = Nothing
End Sub

Private Sub mskSDate_GotFocus()
'    cmbSCaseNo.Visible = False
'    cmbSLawyer.Visible = False
'    cmbSCourt.Visible = False
'    mskSDate.Visible = True
'    cmbSStat.Visible = False

End Sub

Private Sub mskSDate_LostFocus()
'If mskSDate.Text = "(__-__-____)" Then GoTo 44
'
'    flexSol.TextMatrix(flexSol.Row, 4) = Mid(mskSDate.Text, 2, Len(Trim(mskSDate.Text)) - 2)
'44
'
'    mskSDate.Visible = False
'    cmbSStat.Visible = True
'    cmbSStat.SetFocus
'    mskSDate.Text = "(__-__-____)"
    cmbSStat.SetFocus
End Sub

Private Sub Sol_Del_Click()
On Error Resume Next
Dim t As String, f As String
 With flexSol
'        t = .TextMatrix(.Row, 3)
'        f = .TextMatrix(.Row, 4)
'        MsgBox t & "--" & f
'        MsgBox .Row

        .RemoveItem .Row
        
        
    End With
    'sRno = sRno - 1
    cmbSCaseNo.Visible = False
    cmbSLawyer.Visible = False
    cmbSCourt.Visible = False
    mskSDate.Visible = False
    cmbSStat.Visible = False
If Err Then
    MsgBox Err.Description
End If
End Sub
