VERSION 5.00
Begin VB.Form frmBankMast 
   BackColor       =   &H00FFFF80&
   BorderStyle     =   1  'Fixed Single
   Caption         =   " Bank Details"
   ClientHeight    =   4260
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8475
   FillColor       =   &H80000014&
   Icon            =   "frmBankMast.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4260
   ScaleWidth      =   8475
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cmbState 
      Height          =   315
      ItemData        =   "frmBankMast.frx":0442
      Left            =   5880
      List            =   "frmBankMast.frx":0449
      TabIndex        =   8
      Text            =   " "
      ToolTipText     =   "State"
      Top             =   1680
      Width           =   2190
   End
   Begin VB.ComboBox cmbCity 
      Height          =   315
      ItemData        =   "frmBankMast.frx":045D
      Left            =   1440
      List            =   "frmBankMast.frx":0467
      TabIndex        =   7
      Text            =   " "
      ToolTipText     =   "City"
      Top             =   2760
      Width           =   2190
   End
   Begin VB.TextBox txtEmail 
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
      Left            =   5880
      TabIndex        =   11
      ToolTipText     =   "Email -Id"
      Top             =   2760
      Width           =   2175
   End
   Begin VB.TextBox txtFax 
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
      Left            =   5880
      TabIndex        =   10
      ToolTipText     =   "Fax No"
      Top             =   2400
      Width           =   2175
   End
   Begin VB.TextBox txtPhone 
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
      Left            =   5880
      TabIndex        =   9
      ToolTipText     =   "Phone No"
      Top             =   2040
      Width           =   2175
   End
   Begin VB.TextBox txtArea 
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
      Left            =   1440
      TabIndex        =   6
      ToolTipText     =   "Area"
      Top             =   2280
      Width           =   2175
   End
   Begin VB.TextBox txtAddress 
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
      Height          =   375
      Left            =   1440
      TabIndex        =   5
      ToolTipText     =   "Address"
      Top             =   1800
      Width           =   2175
   End
   Begin VB.TextBox txtManager 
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
      Left            =   5880
      TabIndex        =   4
      ToolTipText     =   "Manager Name"
      Top             =   720
      Width           =   2175
   End
   Begin VB.CommandButton cmdReport 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Report"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   7440
      Picture         =   "frmBankMast.frx":0484
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   3480
      Width           =   975
   End
   Begin VB.TextBox txtBcode 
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
      Left            =   1560
      TabIndex        =   1
      ToolTipText     =   "Bank Code"
      Top             =   240
      Width           =   2175
   End
   Begin VB.TextBox txtBName 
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
      Left            =   1560
      TabIndex        =   2
      ToolTipText     =   "Bank Name"
      Top             =   720
      Width           =   2175
   End
   Begin VB.TextBox txtBranch 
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
      Left            =   5880
      TabIndex        =   3
      ToolTipText     =   "Branch Name"
      Top             =   240
      Width           =   2175
   End
   Begin VB.CommandButton cmdcancel 
      Caption         =   "&Cancel"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   5040
      TabIndex        =   15
      Top             =   3720
      Width           =   1095
   End
   Begin VB.CommandButton CmdExit 
      Caption         =   "&Exit"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   6240
      TabIndex        =   16
      Top             =   3720
      Width           =   1095
   End
   Begin VB.CommandButton cmdDel 
      Caption         =   "&Delete"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   3840
      TabIndex        =   14
      Top             =   3720
      Width           =   1095
   End
   Begin VB.CommandButton cmdView 
      Caption         =   "&View"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   2640
      TabIndex        =   13
      Top             =   3720
      Width           =   1095
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "&Save/Update"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   1440
      TabIndex        =   12
      Top             =   3720
      Width           =   1095
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "&Add"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   240
      TabIndex        =   0
      Top             =   3720
      Width           =   1095
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Email Id"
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
      Left            =   4920
      TabIndex        =   28
      Top             =   2760
      Width           =   645
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Fax No"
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
      Left            =   5025
      TabIndex        =   27
      Top             =   2400
      Width           =   525
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Phone No"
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
      Left            =   4815
      TabIndex        =   26
      Top             =   2040
      Width           =   750
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "State"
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
      Left            =   5160
      TabIndex        =   25
      Top             =   1680
      Width           =   405
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "City"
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
      Left            =   360
      TabIndex        =   24
      Top             =   2760
      Width           =   345
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Area"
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
      Left            =   360
      TabIndex        =   23
      Top             =   2280
      Width           =   375
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Manager Name"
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
      Left            =   4440
      TabIndex        =   22
      Top             =   720
      Width           =   1185
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Branch "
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
      Left            =   5040
      TabIndex        =   21
      Top             =   270
      Width           =   615
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Bank Name"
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
      Left            =   360
      TabIndex        =   20
      Top             =   750
      Width           =   915
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Bank Code"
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
      Left            =   360
      TabIndex        =   19
      Top             =   240
      Width           =   870
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Address"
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
      Left            =   360
      TabIndex        =   18
      Top             =   1800
      Width           =   615
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00E0E0E0&
      BackStyle       =   1  'Opaque
      FillColor       =   &H00E0E0E0&
      FillStyle       =   0  'Solid
      Height          =   540
      Left            =   120
      Shape           =   4  'Rounded Rectangle
      Top             =   3600
      Width           =   7260
   End
   Begin VB.Shape Shape3 
      BackColor       =   &H80000018&
      BackStyle       =   1  'Opaque
      Height          =   1575
      Left            =   120
      Top             =   1560
      Width           =   8295
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H80000018&
      BackStyle       =   1  'Opaque
      Height          =   1335
      Left            =   120
      Shape           =   4  'Rounded Rectangle
      Top             =   120
      Width           =   8295
   End
End
Attribute VB_Name = "frmBankMast"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Dim fdSql As String
Dim Qry As String
Private Sub cmdAdd_Click()
    Call cAdd(frmBankMast)
    Call ClearValues(frmBankMast)
    txtBcode.SetFocus
    
    Set Rs = Nothing
    Qry = "select * from Bank_Master"
    Rs.Open Qry, cN, adOpenKeyset, adLockOptimistic
    Rs.AddNew
    f = True
End Sub

Private Sub cmdcancel_Click()
    Call cRefresh(frmBankMast)
    Call ClearValues(frmBankMast)
End Sub

Private Sub cmddel_Click()
On Error Resume Next
    Dim fdMsg As String
    If Trim(txtBcode.Text) = "" Then
            cmdAdd.Enabled = False
    MsgBox "Invalid Entry", vbInformation + vbOKOnly, "Invalid Selection"
            cmdsave.Enabled = False
            cmdview.Enabled = True
            cmddel.Enabled = False
            cmdview.SetFocus
                Exit Sub
    End If
    
'fdMsg = MsgBox("Delete Faculty - -" & Trim(txtecode.Text), vbQuestion + vbYesNo, "Deletinf faculty->" & Trim(txtecode.Text))
'    If fdMsg = vbYes Then
'        fdSql = "delete from faculty_mast where F_Code='" & Trim(txtecode.Text) & "'"
'        cN.Execute fdSql
'        cmdView.Enabled = True
'        cmdSave.Enabled = False
'        cmdAdd.Enabled = True
'        cmdDel.Enabled = False
'        Call ClearValues(frmBankMast)
'    Else
'        Exit Sub
'    End If
'

If Err Then
    MsgBox Err.Description
End If

End Sub

Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub cmdReport_Click()
If Trim(txtBcode.Text) = "" Then
    MsgBox "Bank_Code Not Selected", vbInformation, "Invalid Operation"
    Exit Sub
End If
    With ItEnvironment
        If .ItConnection.State = 0 Then
            .ItConnection.Open
            .BankMast (Trim(txtBcode.Text))
            BankMastRpt.Show
        ElseIf .ItConnection.State <> 0 Then
            .ItConnection.Close
            .ItConnection.Open
            .BankMast (Trim(txtBcode.Text))
            BankMastRpt.Show
        End If
    End With
End Sub
Private Sub vAdd(frm As String)
Select Case frm
Case "frmBankMast"
    frmBankMast.cmdAdd.Enabled = True
    frmBankMast.cmdAdd.SetFocus
        Exit Sub
End Select

End Sub
Private Sub cmdsave_Click()
Call cSave(frmBankMast)
If f = True And Trim(txtBName.Text) = "" Then
    cmdAdd.Enabled = True
    MsgBox "Invalid Entry", vbInformation + vbOKOnly, "Enter Values"
    cmdsave.Enabled = False
    cmdAdd.SetFocus
        Exit Sub
End If
    
If f = False Then
    Set Rs = Nothing
    Qry = "select * from Bank_Master where Bank_Code='" & Trim(txtBcode.Text) & "'"
    Rs.Open Qry, cN, adOpenKeyset, adLockOptimistic

    Rs("B_Name") = txtBName.Text
    Rs("Branch") = txtBranch.Text
    Rs("Mgr_Name") = txtManager.Text
    Rs("Address") = txtAddress.Text
    Rs("Street") = txtArea.Text
    Rs("City") = cmbCity.Text
    Rs("State") = cmbState.Text
    Rs("Phone") = txtPhone.Text
    Rs("Fax") = txtFax.Text
    Rs("Email") = txtEmail.Text
Else
    
    Rs("Bank_Code") = txtBcode.Text
    Rs("B_Name") = txtBName.Text
    Rs("Branch") = txtBranch.Text
    Rs("Mgr_Name") = txtManager.Text
    Rs("Address") = txtAddress.Text
    Rs("Street") = txtArea.Text
    Rs("City") = cmbCity.Text
    Rs("State") = cmbState.Text
    Rs("Phone") = txtPhone.Text
    Rs("Fax") = txtFax.Text
    Rs("Email") = txtEmail.Text
End If
Confirm
If msg = vbYes Then

    Rs.Update
    cmdAdd.Enabled = True
Else
    Rs.CancelUpdate
End If
End Sub

Private Sub cmdview_Click()
    Call cView(frmBankMast)
    qTable = "Bank_Master"
    cngForm = "frmBankMast"
    frmLov.Show
End Sub

Private Sub Form_Load()
Call Main_Name("Bank Master")
    DataConnection
Set Rs = Nothing
   ' Qry = "select * from faculty_mast"
   ' Rs.Open Qry, cN, adOpenKeyset, adLockOptimistic
End Sub

Private Sub txtename_LostFocus()
    txtename.Text = StrConv(txtename.Text, vbProperCase)
End Sub

