VERSION 5.00
Begin VB.Form frmCaseDetails 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFF80&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Case Details"
   ClientHeight    =   3795
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8070
   Icon            =   "frmCaseDetails.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3795
   ScaleWidth      =   8070
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtCdate 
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
      Left            =   5520
      MaxLength       =   20
      TabIndex        =   19
      Text            =   " "
      ToolTipText     =   "Date"
      Top             =   360
      Width           =   1935
   End
   Begin VB.ComboBox cmbYear 
      Height          =   315
      ItemData        =   "frmCaseDetails.frx":0442
      Left            =   1920
      List            =   "frmCaseDetails.frx":0470
      TabIndex        =   1
      Text            =   " "
      ToolTipText     =   "Year"
      Top             =   360
      Width           =   1935
   End
   Begin VB.TextBox txtRemarks 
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
      Height          =   615
      Left            =   5520
      MaxLength       =   20
      ScrollBars      =   2  'Vertical
      TabIndex        =   6
      Text            =   " "
      ToolTipText     =   "Remarks"
      Top             =   1560
      Width           =   1935
   End
   Begin VB.TextBox txtFeeRec 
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
      Left            =   5520
      MaxLength       =   20
      TabIndex        =   5
      Text            =   " "
      ToolTipText     =   "Fee Received"
      Top             =   840
      Width           =   1935
   End
   Begin VB.TextBox txtCaseDesc 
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
      Left            =   1920
      MaxLength       =   20
      TabIndex        =   4
      Text            =   " "
      ToolTipText     =   "Case Description"
      Top             =   1800
      Width           =   1935
   End
   Begin VB.TextBox txtClName 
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
      Left            =   1920
      MaxLength       =   20
      TabIndex        =   3
      Text            =   " "
      ToolTipText     =   "Client Name"
      Top             =   1320
      Width           =   1935
   End
   Begin VB.TextBox txtCaseNo 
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
      Left            =   1920
      MaxLength       =   20
      TabIndex        =   2
      ToolTipText     =   "Case No"
      Top             =   840
      Width           =   1935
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
      Left            =   5040
      TabIndex        =   10
      Top             =   3240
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
      Left            =   3840
      TabIndex        =   9
      Top             =   3240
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
      Left            =   2640
      TabIndex        =   8
      Top             =   3240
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
      Left            =   1440
      TabIndex        =   7
      Top             =   3240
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
      Left            =   6240
      TabIndex        =   11
      Top             =   3240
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
      Left            =   240
      TabIndex        =   0
      Top             =   3240
      Width           =   1095
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Date"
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
      TabIndex        =   20
      Top             =   360
      Width           =   360
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Remarks"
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
      Left            =   4680
      TabIndex        =   18
      Top             =   1800
      Width           =   705
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Fee Recived"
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
      Left            =   4470
      TabIndex        =   17
      Top             =   840
      Width           =   915
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Case Desc"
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
      Left            =   600
      TabIndex        =   16
      Top             =   1800
      Width           =   795
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Client Name"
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
      Left            =   600
      TabIndex        =   15
      Top             =   1320
      Width           =   1005
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Case No"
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
      Left            =   600
      TabIndex        =   14
      Top             =   840
      Width           =   645
   End
   Begin VB.Label lblccode 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Year"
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
      Left            =   600
      TabIndex        =   13
      Top             =   360
      Width           =   375
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H80000018&
      BackStyle       =   1  'Opaque
      Height          =   2535
      Left            =   120
      Shape           =   4  'Rounded Rectangle
      Top             =   120
      Width           =   7695
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H80000018&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00404040&
      FillColor       =   &H80000018&
      FillStyle       =   0  'Solid
      Height          =   540
      Left            =   120
      Shape           =   4  'Rounded Rectangle
      Top             =   3120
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
      Left            =   5760
      TabIndex        =   12
      Top             =   120
      Width           =   45
   End
End
Attribute VB_Name = "frmCaseDetails"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
    Dim Qry As String
    Dim crdSql As String
    Dim dcMsg As String
Private Sub cmdAdd_Click()
    Call cAdd(frmCaseDetails)
    Call ClearValues(frmCaseDetails)
    
    Set Rs = Nothing
    Qry = "select * from Case_Master"
    Rs.Open Qry, cN, adOpenKeyset, adLockOptimistic
    Rs.AddNew
    f = True
End Sub





Private Sub cmdcancel_Click()
    Call cRefresh(frmCaseDetails)
    Call ClearValues(frmCaseDetails)
End Sub

Private Sub cmddel_Click()
On Error Resume Next
    
'dcMsg = MsgBox("Delete Course", vbQuestion + vbYesNo, "Deleting course ->" & Trim(txtCCode.Text))
'If dcMsg = vbYes Then
'    crdSql = "Delete from Course_mast where C_Code='" & Trim(txtCCode.Text) & "'"
'    cN.Execute crdSql
'        cmdAdd.Enabled = True
'        cmdsave.Enabled = False
'        cmdview.Enabled = True
'        cmddel.Enabled = False
'    Call ClearValues(frmCrMaster)
'Else
'    Exit Sub
'End If
'    If Err Then
'        MsgBox Err.Description
'    End If
End Sub

Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub cmdsave_Click()
    Call cSave(frmCaseDetails)
    If f = True And Trim(cmbYear.Text) = "" Then
        cmdAdd.Enabled = True
        MsgBox "Invalid Entry", vbInformation + vbOKOnly, "Enter Values"
        cmdsave.Enabled = False
        cmdAdd.SetFocus
            Exit Sub
    End If

If f = False Then
Set Rs = Nothing
     Qry = "select * from Case_Master where Year='" & cmbYear.Text & "'"
    Rs.Open Qry, cN, adOpenKeyset, adLockOptimistic
    Rs("Case_No") = txtCaseNo.Text
    Rs("Client_Name") = txtClName.Text
    Rs("Case_Desc") = txtCaseDesc.Text
    Rs("cDate") = txtCdate.Text
    Rs("Fee_Rec") = txtFeeRec.Text
    Rs("Remarks") = txtRemarks.Text
    
Else
    Rs("Year") = cmbYear.Text
    Rs("Case_No") = txtCaseNo.Text
    Rs("Client_Name") = txtClName.Text
    Rs("Case_Desc") = txtCaseDesc.Text
    Rs("cDate") = txtCdate.Text
    Rs("Fee_Rec") = txtFeeRec.Text
    Rs("Remarks") = txtRemarks.Text
End If
Confirm
If msg = vbYes Then
    Rs.Update
Else
    Rs.CancelUpdate
End If

End Sub

Private Sub cmdview_Click()
    Call cView(frmCaseDetails)
    cngForm = "frmCaseDetails"
    qTable = "Case_Master"
    frmLov.Show
End Sub


Private Sub Form_Load()
    
    Call Main_Name("Case Detail Master")
    
Set Rs = Nothing
    DataConnection
    

End Sub

Private Sub txtCName_LostFocus()
    txtCName.Text = StrConv(txtCName.Text, vbProperCase)
End Sub

Private Sub Text1_Change()

End Sub

Private Sub txtClName_Change()
    txtClName.Text = StrConv(txtClName.Text, vbProperCase)
End Sub
