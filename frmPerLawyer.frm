VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmPerLawyer 
   BackColor       =   &H00FFFF80&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Lawyer Personal Details"
   ClientHeight    =   3675
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7755
   Icon            =   "frmPerLawyer.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3675
   ScaleWidth      =   7755
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin MSMask.MaskEdBox mskDob 
      Height          =   255
      Left            =   2400
      TabIndex        =   4
      Top             =   1920
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   0
      AllowPrompt     =   -1  'True
      HideSelection   =   0   'False
      MaxLength       =   12
      Format          =   "dd-mm-yyyy"
      Mask            =   "(##-##-####)"
      PromptChar      =   "_"
   End
   Begin VB.CommandButton cmdReport 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Report"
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
      Left            =   6360
      Picture         =   "frmPerLawyer.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   1800
      Width           =   1215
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
      TabIndex        =   8
      Top             =   3120
      Width           =   1095
   End
   Begin VB.CommandButton cmddel 
      Caption         =   "&Delete"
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
      TabIndex        =   7
      Top             =   3120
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
      TabIndex        =   6
      Top             =   3120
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
      TabIndex        =   5
      Top             =   3120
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
      Left            =   6120
      TabIndex        =   9
      Top             =   3120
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
      Left            =   120
      TabIndex        =   0
      Top             =   3120
      Width           =   1095
   End
   Begin VB.TextBox txtLName 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2400
      MaxLength       =   25
      TabIndex        =   2
      Text            =   " "
      ToolTipText     =   "Lawyer Name"
      Top             =   960
      Width           =   2175
   End
   Begin VB.TextBox txtLCode 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2400
      TabIndex        =   1
      Text            =   " "
      ToolTipText     =   "Identity No"
      Top             =   480
      Width           =   2175
   End
   Begin VB.TextBox txtLDesig 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2400
      MaxLength       =   100
      MultiLine       =   -1  'True
      TabIndex        =   3
      Text            =   "frmPerLawyer.frx":0884
      ToolTipText     =   "Designation"
      Top             =   1440
      Width           =   2175
   End
   Begin VB.Label Label4 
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
      Left            =   840
      TabIndex        =   14
      Top             =   1920
      Width           =   1035
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H80000018&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H80000017&
      FillColor       =   &H80000018&
      FillStyle       =   0  'Solid
      Height          =   540
      Left            =   0
      Shape           =   4  'Rounded Rectangle
      Top             =   3000
      Width           =   7380
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Lawyer Name"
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
      Left            =   840
      TabIndex        =   12
      Top             =   960
      Width           =   1080
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Identity Code"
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
      Left            =   840
      TabIndex        =   11
      Top             =   480
      Width           =   1065
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Designation"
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
      Left            =   840
      TabIndex        =   10
      Top             =   1440
      Width           =   960
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H80000018&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   2655
      Left            =   240
      Shape           =   4  'Rounded Rectangle
      Top             =   120
      Width           =   5655
   End
End
Attribute VB_Name = "frmPerLawyer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Dim cSQl As String
Dim dcSql As String
Dim dcMsg As String
Private Sub cmdAdd_Click()
Call cAdd(frmPerLawyer)
Call ClearValues(frmPerLawyer)
mskDob.Text = "(__-__-____)"
Set Rs = Nothing
DataConnection
maxLawId
cSQl = "Select * from Lawyer_Det"
Rs.Open cSQl, cN, adOpenKeyset, adLockOptimistic

    f = True
    cmdsave.Enabled = True
    Rs.AddNew
    txtLCode.Text = lawId
    txtLName.SetFocus
End Sub
Private Sub maxLawId()
Rs.Open "select Law_Id from Lawyer_Det", cN, adOpenKeyset
If Rs.RecordCount > 0 Then
    lawId = Rs("Law_Id") + 1
Else
    lawId = 1
End If

Set Rs = Nothing
End Sub
Private Sub cmdcancel_Click()
    Call cRefresh(frmPerLawyer)
    Call ClearValues(frmPerLawyer)
End Sub

Private Sub cmddel_Click()
On Error Resume Next
    dcSql = "Delete from Center where C_Code='" & txtCCode.Text & "'"
    dmsg = MsgBox("Want to Delete -->" & txtCCode & "" & "Brabch", vbQuestion + vbYesNo, "Deletion")
    If dmsg = vbYes Then
        cN.Execute dcSql
        'Call ClearValues(frmCngCenter)
        cmdAdd.Enabled = True
        cmdsave.Enabled = False
        cmddel.Enabled = False
        cmdview.Enabled = True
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
If txtLCode.Text = " " Then
MsgBox "Field not selected", vbInformation, "Invalid Entry"
Exit Sub
End If

With ItEnvironment
If .ItConnection.State = 0 Then
    .ItConnection.Open
    LawyerPer.Show
ElseIf .ItConnection.State <> 0 Then
    .ItConnection.Close
    .ItConnection.Open
    LawyerPer.Show
End If
End With


    If Err Then
        MsgBox Err.Description
    End If



End Sub

Private Sub cmdsave_Click()
    
    Call cSave(frmPerLawyer)
'    If f = True And Trim(txtLCode.Text) = "" Then
'            cmdAdd.Enabled = True
'        MsgBox "Invalid Entry", vbInformation + vbOKOnly, "Enter Values"
'            cmdsave.Enabled = False
'            cmdAdd.SetFocus
'                Exit Sub
'    End If
    
    If f = False Then
        Set Rs = Nothing
        cSQl = "Select * from Lawyer_Det where Law_Id='" & txtLCode.Text & "'"
        Rs.Open cSQl, cN, adOpenKeyset, adLockOptimistic
            Rs("Lawyer_Name") = txtLName.Text
            Rs("Desig") = txtLDesig.Text
            Rs("Dob") = Mid(mskDob.Text, 2, Len(Trim(mskDob.Text)) - 2)
        Else
'            Rs("Law_Id") = txtLCode.Text
            Rs("Lawyer_Name") = txtLName.Text
            Rs("Desig") = txtLDesig.Text
            Rs("Dob") = Mid(mskDob.Text, 2, Len(Trim(mskDob.Text)) - 2)
        End If
            Confirm
            If msg = vbYes Then
                 Rs.Update
            Else
                 Rs.CancelUpdate
            End If

End Sub
    
Private Sub cmdview_Click()
Call cView(frmPerLawyer)
    cngForm = "frmPerLaywer"
    qTable = "Lawyer_Det"
    frmLov.Show
End Sub

Private Sub Form_Load()

    Call Main_Name("Personal Details")
    'frmMainMenu.stsbar.Panels(2).Text = "Coaching India Center "

End Sub

Private Sub txtCCode_LostFocus()
    txtCCode.Text = StrConv(txtCCode.Text, vbProperCase)
End Sub

Private Sub txtIncharge_LostFocus()
    txtIncharge.Text = StrConv(txtIncharge.Text, vbProperCase)
End Sub

