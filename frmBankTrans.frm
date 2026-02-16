VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmBankTrans 
   Appearance      =   0  'Flat
   BackColor       =   &H80000018&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Bank Transaction"
   ClientHeight    =   4860
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8520
   Icon            =   "frmBankTrans.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4860
   ScaleWidth      =   8520
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraRel 
      BackColor       =   &H80000018&
      BorderStyle     =   0  'None
      Caption         =   " "
      Height          =   855
      Left            =   4320
      TabIndex        =   27
      Top             =   1320
      Width           =   3855
      Begin VB.Label lblRelName 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   " "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   2280
         TabIndex        =   31
         Top             =   600
         Width           =   75
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Name"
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
         Left            =   960
         TabIndex        =   30
         Top             =   600
         Width           =   465
      End
      Begin VB.Label lblRel 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   " "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   2280
         TabIndex        =   29
         Top             =   120
         Width           =   75
      End
      Begin VB.Label Label2 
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
         Left            =   480
         TabIndex        =   28
         Top             =   120
         Width           =   1005
      End
   End
   Begin VB.ComboBox cmbAccount 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      ItemData        =   "frmBankTrans.frx":0442
      Left            =   6600
      List            =   "frmBankTrans.frx":0444
      TabIndex        =   2
      Text            =   " "
      Top             =   120
      Width           =   1695
   End
   Begin VB.ComboBox cmbBank 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      ItemData        =   "frmBankTrans.frx":0446
      Left            =   1920
      List            =   "frmBankTrans.frx":0448
      TabIndex        =   1
      Text            =   " "
      Top             =   120
      Width           =   1695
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
      Left            =   240
      TabIndex        =   0
      Top             =   4320
      Width           =   975
   End
   Begin VB.TextBox txtSDLAmt 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   3600
      TabIndex        =   9
      Text            =   " "
      ToolTipText     =   "SDL Amount"
      Top             =   3720
      Visible         =   0   'False
      Width           =   1320
   End
   Begin VB.TextBox txtFDAmt 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   3600
      TabIndex        =   7
      Text            =   " "
      ToolTipText     =   "FD Amount"
      Top             =   3240
      Visible         =   0   'False
      Width           =   1320
   End
   Begin VB.TextBox txtSBAmt 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   3600
      TabIndex        =   5
      Text            =   " "
      ToolTipText     =   "SB A/C Amount"
      Top             =   2760
      Visible         =   0   'False
      Width           =   1320
   End
   Begin VB.CheckBox chkSBAc 
      Appearance      =   0  'Flat
      BackColor       =   &H80000018&
      Caption         =   " Savings Bank"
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
      Height          =   210
      Left            =   720
      TabIndex        =   4
      ToolTipText     =   "Savings Bank A/C"
      Top             =   2760
      Width           =   1455
   End
   Begin VB.CheckBox chkFD 
      Appearance      =   0  'Flat
      BackColor       =   &H80000018&
      Caption         =   "Fixed Deposits"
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
      Height          =   210
      Left            =   720
      TabIndex        =   6
      ToolTipText     =   "Fixed Deposit"
      Top             =   3240
      Width           =   1455
   End
   Begin VB.CheckBox chkSDL 
      Appearance      =   0  'Flat
      BackColor       =   &H80000018&
      Caption         =   "Safe Deposit Locker"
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
      Height          =   210
      Left            =   720
      TabIndex        =   8
      ToolTipText     =   "Safe Deposit Locker"
      Top             =   3720
      Width           =   1935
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
      Height          =   615
      Left            =   7560
      Picture         =   "frmBankTrans.frx":044A
      Style           =   1  'Graphical
      TabIndex        =   15
      ToolTipText     =   "Student Fee  Report"
      Top             =   4080
      Width           =   855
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
      Left            =   6120
      TabIndex        =   14
      Top             =   4320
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
      Left            =   1320
      TabIndex        =   10
      Top             =   4320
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
      Left            =   2520
      TabIndex        =   11
      Top             =   4320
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
      Left            =   3720
      TabIndex        =   12
      Top             =   4320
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
      Left            =   4920
      TabIndex        =   13
      Top             =   4320
      Width           =   1095
   End
   Begin MSMask.MaskEdBox mskbDate 
      Height          =   255
      Left            =   6600
      TabIndex        =   3
      ToolTipText     =   "Balance Date"
      Top             =   600
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   0
      MaxLength       =   12
      Format          =   "dd-mm-yyyy"
      Mask            =   "(##-##-####)"
      PromptChar      =   "_"
   End
   Begin VB.Label lblBal 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Balance as on "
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
      Index           =   2
      Left            =   5040
      TabIndex        =   32
      Top             =   600
      Width           =   1125
   End
   Begin VB.Label lblOperated 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   " "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   6600
      TabIndex        =   26
      Top             =   960
      Width           =   75
   End
   Begin VB.Label lblOperation 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "A/C is Operated by "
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
      Left            =   4350
      TabIndex        =   25
      Top             =   960
      Width           =   1530
   End
   Begin VB.Label lblbc 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Amount"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   225
      Left            =   3840
      TabIndex        =   24
      Top             =   2400
      Width           =   630
   End
   Begin VB.Label lblDob 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   " "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   1920
      TabIndex        =   23
      Top             =   1560
      Width           =   75
   End
   Begin VB.Label lblAcHolder 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   " "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   1920
      TabIndex        =   22
      Top             =   1080
      Width           =   75
   End
   Begin VB.Label lblAcName 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   " "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   1920
      TabIndex        =   21
      Top             =   600
      Width           =   75
   End
   Begin VB.Label lblStudent 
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
      Index           =   6
      Left            =   120
      TabIndex        =   20
      Top             =   120
      Width           =   930
   End
   Begin VB.Label lblStudent 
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
      Index           =   4
      Left            =   120
      TabIndex        =   19
      Top             =   1080
      Width           =   1725
   End
   Begin VB.Label lblStudent 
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
      Index           =   3
      Left            =   120
      TabIndex        =   18
      Top             =   1560
      Width           =   1035
   End
   Begin VB.Label lblStudent 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   " Accout No"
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
      Index           =   1
      Left            =   5040
      TabIndex        =   17
      Top             =   120
      Width           =   840
   End
   Begin VB.Label lblStudent 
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
      Index           =   0
      Left            =   120
      TabIndex        =   16
      Top             =   600
      Width           =   1140
   End
   Begin VB.Shape Shape3 
      BackColor       =   &H80000018&
      BackStyle       =   1  'Opaque
      Height          =   1695
      Left            =   240
      Top             =   2400
      Width           =   7260
   End
   Begin VB.Shape Shape1 
      FillColor       =   &H80000018&
      FillStyle       =   0  'Solid
      Height          =   540
      Left            =   120
      Shape           =   4  'Rounded Rectangle
      Top             =   4200
      Width           =   7260
   End
End
Attribute VB_Name = "frmBankTrans"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit





Private Sub chkFD_Click()
If chkFD.Value = Checked Then
    txtFDAmt.Visible = True
Else
    txtFDAmt.Visible = False
End If

End Sub

Private Sub chkSBAc_Click()
If chkSBAc.Value = Checked Then
    txtSBAmt.Visible = True
Else
    txtSBAmt.Visible = False
End If
End Sub

Private Sub chkSDL_Click()
If chkSDL.Value = Checked Then
    txtSDLAmt.Visible = True
Else
    txtSDLAmt.Visible = False
End If

End Sub

Private Sub cmbAccount_LostFocus()
DispVal (cmbAccount.Text)
End Sub

Private Sub cmbBank_LostFocus()
Dim bSql As String, bInt As Integer
    Set nRs = Nothing
    
    bSql = "Select * from bank_Account where Bank_Code='" & cmbBank.Text & "' "
    nRs.Open bSql, cN, adOpenKeyset, adLockOptimistic
    cmbAccount.Clear
    For bInt = 1 To nRs.RecordCount
        cmbAccount.AddItem nRs("Account_No")
    Next bInt
        'cmbAccName.SetFocus
    Set nRs = Nothing
End Sub

Private Sub cmdAdd_Click()

    Call cAdd(frmBankTrans)


       f = True
         
  
    Set Rs = Nothing
    sql = "Select * from Bank_Transaction"
    Rs.Open sql, cN, adOpenKeyset, adLockOptimistic
       
  Rs.AddNew
    cmdAdd.Enabled = False
  
End Sub

Private Sub cmdcancel_Click()
    
    Call cRefresh(frmBankTrans)
    Call ClearValues(frmBankTrans)
    cmdAdd.Enabled = False
    
    
End Sub

Private Sub cmddel_Click()
    If Trim(txtRegno.Text) = "" Then
            cmdAdd.Enabled = False
    MsgBox "Invalid Entry", vbInformation + vbOKOnly, "Invalid Selection"
            cmdsave.Enabled = True
            cmdview.Enabled = True
            cmddel.Enabled = False
            cmdview.SetFocus
                Exit Sub
    End If
On Error Resume Next
Dim dAlert As String

 fdSql = "delete from Stud_cfee where Reg_No='" & Trim(txtRegno.Text) & "'"
 rdSql = "delete from Stud_Reg where Reg_No='" & Trim(txtRegno.Text) & "'"
 
    If chkTfl.Value = 1 Or chkbcgre.Value = 1 Or chkBcGmat.Value = 1 Or chkBcSat.Value = 1 Then
        GoTo 1
    ElseIf chkTfl.Value = 0 And chkbcgre.Value = 0 And chkBcGmat.Value = 0 And chkBcSat.Value = 0 Then
        GoTo 2
    End If
1
    dAlert = MsgBox("Want to Delete Fee Details of " & Trim(txtRegno.Text), vbQuestion + vbYesNo, "Fee Deletion")
    If dAlert = vbYes Then
       cN.Execute fdSql
    End If
2
    dAlert = MsgBox("Want to delete the Registration of " & Trim(txtRegno.Text), vbQuestion + vbYesNo, "Registration Deletion")
    If dAlert = vbYes Then
       cN.Execute rdSql
    End If
 
 
    Call ClearValues(frmBankTrans)
        cmdAdd.Enabled = True
        cmddel.Enabled = False
        cmdsave.Enabled = False
        cmdAdd.SetFocus
    If Err Then
        MsgBox Err.Description
    End If
 
End Sub

Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub cmdReport_Click()
On Error Resume Next

    If Trim(cmbAccount.Text) = "" Then
        MsgBox "Field Not Selected", vbInformation + vbOKOnly, "Empty Selection"
        Exit Sub
    End If
    
    With ItEnvironment
      If .ItConnection.State = 0 Then
         .ItConnection.Open
         .BankTrans_Grouping Trim(cmbAccount.Text)
         BankTranRpt.Show 1
          
            
      ElseIf .ItConnection.State = 1 Then
         .ItConnection.Close
         .ItConnection.Open
         .BankTrans_Grouping Trim(cmbAccount.Text)
         BankTranRpt.Show 1
      
               
      End If
        
    
    End With
    
    If Err Then
        MsgBox Err.Description
    End If
End Sub
Private Sub cmdsave_Click()
    Call cSave(frmBankTrans)
     
    If Trim(cmbBank.Text) = "" Then
        cmdAdd.Enabled = True
        MsgBox "Invalid Entry", vbInformation + vbOKOnly, "Enter Values"
        cmdsave.Enabled = False
        cmdview.Enabled = True
        cmdAdd.SetFocus
            Exit Sub
    End If
    
    If f = False Then
            Set Rs = Nothing
            sql = "Select * from Bank_Transaction where Bank_Code='" & cmbBank.Text & "'"
            Rs.Open sql, cN, adOpenKeyset, adLockOptimistic
            Rs("Bank_Code") = cmbBank.Text
            Rs("Bal_on_Date") = mskbDate.Text
            If chkSBAc.Value = Checked Then
                Rs("SB_Stat") = "Yes"
                Rs("SB_Amt") = txtSBAmt.Text
            ElseIf chkSBAc.Value = Unchecked Then
                Rs("SB_Stat") = "No"
                Rs("SB_Amt") = 0
            End If
            If chkFD.Value = Checked Then
                Rs("FD_Stat") = "Yes"
                Rs("FD_Amt") = txtFDAmt.Text
            Else
                Rs("FD_Stat") = "No"
                Rs("FD_Amt") = 0
            End If
            If chkSDL.Value = Checked Then
                Rs("SD_Stat") = "Yes"
                Rs("SD_Amt") = txtFDAmt.Text
            Else
                Rs("SD_Stat") = "No"
                Rs("SD_Amt") = 0
            End If
    ElseIf f = True Then
              Rs("Account_No") = cmbAccount.Text
              Rs("Bank_Code") = cmbBank.Text
            Rs("Bal_on_Date") = mskbDate.Text
            If chkSBAc.Value = Checked Then
                Rs("SB_Stat") = "Yes"
                Rs("SB_Amt") = txtSBAmt.Text
            ElseIf chkSBAc.Value = Unchecked Then
                Rs("SB_Stat") = "No"
                Rs("SB_Amt") = ""
            End If
            If chkFD.Value = Checked Then
                Rs("FD_Stat") = "Yes"
                Rs("FD_Amt") = txtFDAmt.Text
            Else
                Rs("FD_Stat") = "No"
                Rs("FD_Amt") = ""
            End If
            If chkSDL.Value = Checked Then
                Rs("SD_Stat") = "Yes"
                Rs("SD_Amt") = txtFDAmt.Text
            Else
                Rs("SD_Stat") = "No"
                Rs("SD_Amt") = ""
            End If
            
    End If
        Confirm
    If msg = vbYes Then
        Rs.Update
    Else
        Rs.CancelUpdate
    End If
        
        
        
End Sub

Private Sub cmdview_Click()
    Call cView(frmBankTrans)
    cngForm = "frmBankTrans"
    qTable = "Bank_Transaction"
    frmLov.Show
    
End Sub
Private Sub CmbBank_GotFocus()
Dim bSql As String, bInt As Integer
    Set nRs = Nothing
    
    bSql = "Select * from Bank_Account"
    nRs.Open bSql, cN, adOpenKeyset, adLockOptimistic
    cmbBank.Clear
    For bInt = 1 To nRs.RecordCount
        cmbBank.AddItem nRs("Bank_Code")
    Next bInt
        'cmbAccName.SetFocus
    Set nRs = Nothing
End Sub

Private Sub Form_Load()
nStr = "0123456789."
Call Main_Name("Bank Transaction")
        
    Set Rs = Nothing
        DataConnection
       


    

    
           

End Sub




Private Sub txtFDAmt_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtSBAmt_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If

End Sub

Private Sub txtSDLAmt_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If

End Sub
