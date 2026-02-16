VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmBankAccount 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFF80&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Bank Account"
   ClientHeight    =   4275
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9045
   Icon            =   "frmBankAccount.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4275
   ScaleWidth      =   9045
   StartUpPosition =   1  'CenterOwner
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
      Height          =   615
      Left            =   7920
      Picture         =   "frmBankAccount.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   30
      ToolTipText     =   "Student Fee  Report"
      Top             =   3480
      Width           =   855
   End
   Begin VB.ComboBox cmbBankCode 
      Height          =   315
      Left            =   2160
      TabIndex        =   28
      ToolTipText     =   "Bank Code"
      Top             =   360
      Width           =   1575
   End
   Begin VB.Frame fraRel 
      BackColor       =   &H80000018&
      BorderStyle     =   0  'None
      Caption         =   " "
      Height          =   735
      Left            =   4440
      TabIndex        =   24
      Top             =   2280
      Visible         =   0   'False
      Width           =   3975
      Begin VB.ComboBox cmbRelation 
         Height          =   315
         ItemData        =   "frmBankAccount.frx":0884
         Left            =   2040
         List            =   "frmBankAccount.frx":0897
         TabIndex        =   8
         Text            =   " "
         ToolTipText     =   "Relation"
         Top             =   120
         Width           =   1815
      End
      Begin VB.TextBox txtJAcc 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2040
         MaxLength       =   20
         TabIndex        =   9
         Text            =   " "
         ToolTipText     =   "Joint Account holder name"
         Top             =   480
         Width           =   1845
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Relationship"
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
         Left            =   525
         TabIndex        =   26
         Top             =   120
         Width           =   1005
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   " Joint A/C Holder Name"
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
         Left            =   0
         TabIndex        =   25
         Top             =   480
         Width           =   1890
      End
   End
   Begin VB.Frame fraAcOP 
      BackColor       =   &H80000018&
      Caption         =   " "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   615
      Left            =   2160
      TabIndex        =   23
      Top             =   2400
      Width           =   2175
      Begin VB.OptionButton optJoint 
         BackColor       =   &H80000018&
         Caption         =   "Joint"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1080
         TabIndex        =   7
         ToolTipText     =   "Joint"
         Top             =   240
         Width           =   735
      End
      Begin VB.OptionButton optSingle 
         BackColor       =   &H80000018&
         Caption         =   "Single"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   120
         TabIndex        =   6
         ToolTipText     =   "Single"
         Top             =   240
         Width           =   855
      End
   End
   Begin MSMask.MaskEdBox mskoDate 
      Height          =   255
      Left            =   2160
      TabIndex        =   3
      ToolTipText     =   "Opening Date"
      Top             =   1800
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   450
      _Version        =   393216
      MaxLength       =   12
      Format          =   "dd-mm-yyyy"
      Mask            =   "(##-##-####)"
      PromptChar      =   "_"
   End
   Begin VB.TextBox txtAcHolder 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6360
      MaxLength       =   20
      TabIndex        =   4
      Text            =   " "
      ToolTipText     =   "Account holder name"
      Top             =   840
      Width           =   1600
   End
   Begin VB.TextBox txtAccNo 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2160
      MaxLength       =   20
      TabIndex        =   2
      Text            =   " "
      ToolTipText     =   "Account No"
      Top             =   1320
      Width           =   1600
   End
   Begin VB.ComboBox cmbAccName 
      Height          =   315
      ItemData        =   "frmBankAccount.frx":08C7
      Left            =   2160
      List            =   "frmBankAccount.frx":08D1
      TabIndex        =   1
      Text            =   " "
      ToolTipText     =   "Account Name"
      Top             =   840
      Width           =   1575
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
      Left            =   5400
      TabIndex        =   13
      Top             =   3600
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
      Left            =   4200
      TabIndex        =   12
      Top             =   3600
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
      Left            =   3000
      TabIndex        =   11
      Top             =   3600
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
      Left            =   1800
      TabIndex        =   10
      Top             =   3600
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
      Left            =   6600
      TabIndex        =   14
      Top             =   3600
      Width           =   1095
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
      Left            =   600
      TabIndex        =   0
      Top             =   3600
      Width           =   1095
   End
   Begin MSMask.MaskEdBox mskDob 
      Height          =   255
      Left            =   6360
      TabIndex        =   5
      ToolTipText     =   "Date of Birth"
      Top             =   1320
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   450
      _Version        =   393216
      MaxLength       =   12
      Format          =   "dd-mm-yyyy"
      Mask            =   "(##-##-####)"
      PromptChar      =   "_"
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Bank Name"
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
      Left            =   4920
      TabIndex        =   29
      Top             =   360
      Width           =   930
   End
   Begin VB.Label lblBankName 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   " "
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   6360
      TabIndex        =   27
      Top             =   360
      Width           =   75
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Account opening date"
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
      Left            =   360
      TabIndex        =   22
      Top             =   1800
      Width           =   1680
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   " Account operated by"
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
      Left            =   270
      TabIndex        =   21
      Top             =   2520
      Width           =   1620
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Date of Birth"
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
      Left            =   4935
      TabIndex        =   20
      Top             =   1320
      Width           =   1035
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Account Holder Name"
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
      Left            =   4245
      TabIndex        =   19
      Top             =   840
      Width           =   1725
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Account No"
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
      Left            =   360
      TabIndex        =   18
      Top             =   1320
      Width           =   900
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Account Name"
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
      Left            =   360
      TabIndex        =   17
      Top             =   840
      Width           =   1140
   End
   Begin VB.Label lblccode 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   " Bank Code"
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
      Left            =   360
      TabIndex        =   16
      Top             =   360
      Width           =   915
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H80000018&
      BackStyle       =   1  'Opaque
      Height          =   3015
      Left            =   120
      Shape           =   4  'Rounded Rectangle
      Top             =   240
      Width           =   8655
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H80000018&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00404040&
      FillColor       =   &H80000018&
      FillStyle       =   0  'Solid
      Height          =   540
      Left            =   480
      Shape           =   4  'Rounded Rectangle
      Top             =   3480
      Width           =   7380
   End
   Begin VB.Label lbldate 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   5880
      TabIndex        =   15
      Top             =   120
      Width           =   45
   End
End
Attribute VB_Name = "frmBankAccount"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
    Dim Qry As String
    Dim crdSql As String
    Dim dcMsg As String

Private Sub cmbBankCode_LostFocus()
Dim bSql As String
    Set nRs = Nothing
    
    bSql = "Select * from bank_master where Bank_Code='" & Trim(cmbBankCode.Text) & "'"
    nRs.Open bSql, cN, adOpenKeyset, adLockOptimistic
    
    If nRs("Bank_code") <> 0 Then
            lblBankName.Caption = nRs("B_Name")
    End If
        cmbAccName.SetFocus
    Set nRs = Nothing
End Sub

Private Sub cmdAdd_Click()
    Call cAdd(frmBankAccount)
    Call ClearValues(frmBankAccount)
    Set Rs = Nothing
    Qry = "select * from Bank_Account"
    Rs.Open Qry, cN, adOpenKeyset, adLockOptimistic
    Rs.AddNew
    f = True
End Sub

Private Sub cmdcancel_Click()
    Call cRefresh(frmBankAccount)
    Call ClearValues(frmBankAccount)
    mskDob.Mask = "##-##-####"
    mskoDate.Mask = "##-##-####"
End Sub

Private Sub cmddel_Click()
On Error Resume Next
    If Trim(txtAccNo.Text) = "" Then
            cmdAdd.Enabled = False
    MsgBox "Invalid Entry", vbInformation + vbOKOnly, "Invalid Selection"
            cmdsave.Enabled = False
            cmddel.Enabled = False
            cmdview.Enabled = True
            cmdview.SetFocus
                Exit Sub
    End If

dcMsg = MsgBox("Delete Account No " & "->" & txtAccNo.Text, vbQuestion + vbYesNo, "Deleting course ->" & Trim(txtAccNo.Text))
If dcMsg = vbYes Then
    crdSql = "select * from Bank_Account where Account_no='" & Trim(txtAccNo.Text) & "'"
    MsgBox crdSql
    cN.Execute crdSql
        cmdAdd.Enabled = True
        cmdsave.Enabled = False
        cmdview.Enabled = True
        cmddel.Enabled = False
    Call ClearValues(frmBankAccount)
Else
    Exit Sub
End If
    If Err Then
        MsgBox Err.Description
    End If
End Sub

Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub cmdReport_Click()
On Error Resume Next

If txtAccNo.Text = "" Then
MsgBox "Account No Empty", vbInformation, "Invalid Operation"
    Exit Sub
End If
    With ItEnvironment
        If .ItConnection.State = 0 Then
            .ItConnection.Open
            .BankAccount Trim(txtAccNo.Text)
            BankAccount.Show 1
            
        ElseIf .ItConnection.State <> 0 Then
                .ItConnection.Close
                .ItConnection.Open
                .BankAccount Trim(txtAccNo.Text)
            BankAccount.Show 1
        End If
    End With
If Err Then
    MsgBox Err.Description
End If
End Sub

Private Sub cmdsave_Click()
    Call cSave(frmBankAccount)
    If f = True And Trim(cmbBankCode.Text) = "" Then
        cmdAdd.Enabled = True
        MsgBox "Invalid Entry", vbInformation + vbOKOnly, "Enter Values"
        cmdsave.Enabled = False
        cmdAdd.SetFocus
            Exit Sub
    End If

If f = False Then
Set Rs = Nothing
     Qry = "select * from Bank_Account where Bank_Code='" & cmbBankCode.Text & "'"
    Rs.Open Qry, cN, adOpenKeyset, adLockOptimistic
    
        Rs("Acc_Name") = cmbAccName.Text
        Rs("Account_no") = txtAccNo.Text
        Rs("Acc_op_Date") = mskoDate.Text
        Rs("Acc_hol_Name") = txtAcHolder.Text
        Rs("Ac_Dob ") = mskDob.Text
    If optSingle.Value = True Then
        fraRel.Visible = True
        Rs("Ac_oper_Stat") = "Single"
        Rs("Rel_Name") = cmbRelation.Text
        Rs("oper_Rel") = txtJAcc.Text
    ElseIf optJoint.Value = True Then
        GoTo 11
        fraRel.Visible = False
        Rs("Ac_oper_Stat") = "Joint"
    End If
11
        
    
  
Else
      Rs("Bank_Code") = cmbBankCode.Text
        Rs("Acc_Name") = cmbAccName.Text
        Rs("Account_no") = txtAccNo.Text
        Rs("Acc_op_Date") = Mid(mskoDate.Text, 2, Len(Trim(mskoDate.Text)) - 2)
        Rs("Acc_hol_Name") = txtAcHolder.Text
        Rs("Ac_Dob") = Mid(mskDob.Text, 2, Len(Trim(mskDob.Text)) - 2)
    If optSingle.Value = True Then
        fraRel.Visible = True
        Rs("Ac_oper_Stat") = "Joint"
        Rs("Rel_Name") = cmbRelation.Text
        Rs("oper_Rel") = txtJAcc.Text
    ElseIf optJoint.Value = True Then
        GoTo 22
        fraRel.Visible = False
        Rs("Ac_oper_Stat") = "Single"
    End If
22
  
End If
Confirm
If msg = vbYes Then
    Rs.Update
Else
    Rs.CancelUpdate
End If

End Sub

Private Sub cmdview_Click()
    Call cView(frmBankAccount)
    cngForm = "frmBankAccount"
    qTable = "Bank_Master"
    frmLov.Show
End Sub


Private Sub Form_Load()
    
    Call Main_Name("Bank Account")
    DataConnection
    bnk
End Sub
Private Sub bnk()
Dim bkSql As String, bkInt As Integer
    bkSql = "Select * from bank_master"
    nRs.Open bkSql, cN, adOpenKeyset, adLockOptimistic
cmbBankCode.Clear
    For bkInt = 1 To nRs.RecordCount
        cmbBankCode.AddItem nRs("Bank_Code")
    Next bkInt

Set nRs = Nothing
End Sub
Private Sub txtCName_LostFocus()
    txtCName.Text = StrConv(txtCName.Text, vbProperCase)
End Sub

Private Sub optJoint_Click()
    If optJoint.Value = True Then
        fraRel.Visible = True
    ElseIf optJoint.Value = False Then
        fraRel.Visible = False
    End If
End Sub

Private Sub optSingle_Click()
    If optSingle.Value = True Then
        fraRel.Visible = False
    ElseIf optSingle.Value = False Then
        fraRel.Visible = True
    End If
End Sub

