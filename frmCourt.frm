VERSION 5.00
Begin VB.Form frmCourt 
   BackColor       =   &H00FFFF80&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Court Details"
   ClientHeight    =   4455
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8550
   Icon            =   "frmCourt.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4455
   ScaleWidth      =   8550
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cmbTypeofCase 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      ItemData        =   "frmCourt.frx":0442
      Left            =   2760
      List            =   "frmCourt.frx":0452
      TabIndex        =   18
      Text            =   " "
      Top             =   480
      Width           =   2175
   End
   Begin VB.ComboBox cmbState 
      Height          =   315
      ItemData        =   "frmCourt.frx":047C
      Left            =   2760
      List            =   "frmCourt.frx":0495
      TabIndex        =   5
      Text            =   " "
      ToolTipText     =   "State"
      Top             =   2760
      Width           =   2175
   End
   Begin VB.TextBox txtCity 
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
      Left            =   2760
      MaxLength       =   100
      MultiLine       =   -1  'True
      TabIndex        =   4
      Text            =   "frmCourt.frx":04EF
      ToolTipText     =   "City"
      Top             =   2310
      Width           =   2175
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
      Left            =   6240
      Picture         =   "frmCourt.frx":04F1
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   1920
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
      Left            =   5280
      TabIndex        =   9
      Top             =   3840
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
      Left            =   4080
      TabIndex        =   8
      Top             =   3840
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
      Left            =   2880
      TabIndex        =   7
      Top             =   3840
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
      Left            =   1680
      TabIndex        =   6
      Top             =   3840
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
      Left            =   6480
      TabIndex        =   10
      Top             =   3840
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
      Left            =   480
      TabIndex        =   0
      Top             =   3840
      Width           =   1095
   End
   Begin VB.TextBox txtDescription 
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
      Left            =   2760
      MaxLength       =   25
      TabIndex        =   2
      Text            =   " "
      ToolTipText     =   "Court Description"
      Top             =   1410
      Width           =   2175
   End
   Begin VB.TextBox txtCCode 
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
      Left            =   2760
      TabIndex        =   1
      Text            =   " "
      ToolTipText     =   "Court Code"
      Top             =   960
      Width           =   2175
   End
   Begin VB.TextBox txtAddr 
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
      Left            =   2760
      MaxLength       =   100
      MultiLine       =   -1  'True
      TabIndex        =   3
      Text            =   "frmCourt.frx":0933
      ToolTipText     =   "Address"
      Top             =   1860
      Width           =   2175
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Type of Case"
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
      Left            =   1080
      TabIndex        =   17
      Top             =   600
      Width           =   1020
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "State"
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
      Left            =   1080
      TabIndex        =   16
      Top             =   2760
      Width           =   420
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "City"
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
      Left            =   1080
      TabIndex        =   15
      Top             =   2310
      Width           =   345
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00FFFFFF&
      BorderColor     =   &H80000012&
      FillColor       =   &H80000018&
      FillStyle       =   0  'Solid
      Height          =   540
      Left            =   360
      Shape           =   4  'Rounded Rectangle
      Top             =   3720
      Width           =   7380
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Court Description"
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
      Left            =   1080
      TabIndex        =   13
      Top             =   1410
      Width           =   1425
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Court Code"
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
      Left            =   1080
      TabIndex        =   12
      Top             =   960
      Width           =   915
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Address"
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
      Left            =   1080
      TabIndex        =   11
      Top             =   1860
      Width           =   615
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   3495
      Left            =   600
      Shape           =   4  'Rounded Rectangle
      Top             =   120
      Width           =   5295
   End
End
Attribute VB_Name = "frmCourt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Dim cSQl As String
Dim dcSql As String
Dim dcMsg As String

Private Sub cmdAdd_Click()
Call cAdd(frmCourt)
Call ClearValues(frmCourt)
Set Rs = Nothing
DataConnection
cSQl = "Select * from Court"
Rs.Open cSQl, cN, adOpenKeyset, adLockOptimistic

    f = True
    cmdsave.Enabled = True
    Rs.AddNew
    txtCCode.SetFocus
End Sub

Private Sub cmdcancel_Click()
    Call cRefresh(frmCourt)
    Call ClearValues(frmCourt)
End Sub

Private Sub cmddel_Click()
On Error Resume Next
    dcSql = "Delete from Court where C_Code='" & txtCCode.Text & "'"
    dmsg = MsgBox("Want to Delete -->" & txtCCode & "" & "Brabch", vbQuestion + vbYesNo, "Deletion")
    If dmsg = vbYes Then
        cN.Execute dcSql
        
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
If txtCCode.Text <> " " Then
With ItEnvironment
      If .ItConnection.State = 0 Then
        
            .ItConnection.Open
            .Court_Det (Trim(txtCCode.Text))
            CourtRpt.Show
        ElseIf .ItConnection.State = 1 Then
            .ItConnection.Close
            .ItConnection.Open
            .Court_Det (Trim(txtCCode.Text))
            CourtRpt.Show
        End If
        End With
Else
    Unload Me
   cQry = "Court"
    frmInvQry.lblHead.Caption = "Court Code"
    iDt = False
    frmInvQry.Show
End If
    


    If Err Then
        MsgBox Err.Description
    End If



End Sub

Private Sub cmdsave_Click()
    
    Call cSave(frmCourt)
    If f = True And Trim(txtCCode.Text) = "" Then
            cmdAdd.Enabled = True
        MsgBox "Empty Field", vbInformation + vbOKOnly, "Invalid Entry"
            cmdsave.Enabled = False
            cmdAdd.SetFocus
                Exit Sub
    End If
    
    If f = False Then
        Set Rs = Nothing
        
        cSQl = "Select * from court where C_Code='" & txtCCode.Text & "'"
        Rs.Open cSQl, cN, adOpenKeyset, adLockOptimistic
            Rs("TypeOfCase") = cmbTypeofCase.Text
            Rs("C_Desc") = txtDescription.Text
            Rs("Addr") = txtAddr.Text
            Rs("City") = txtCity.Text
            Rs("State") = cmbState.Text
        Else
            
            Rs("C_Code") = txtCCode.Text
            Rs("TypeOfCase") = cmbTypeofCase.Text
            Rs("C_Desc") = txtDescription.Text
            Rs("Addr") = txtAddr.Text
            Rs("City") = txtCity.Text
            Rs("State") = cmbState.Text
        End If
            Confirm
            If msg = vbYes Then
                 Rs.Update
            Else
                 Rs.CancelUpdate
            End If

End Sub
    
Private Sub cmdview_Click()
Call cView(frmCourt)
    cngForm = "frmCourt"
    qTable = "Court"
    frmLov.Show
End Sub

Private Sub Form_Load()

    Call Main_Name("Court")
    'frmMainMenu.stsbar.Panels(2).Text = "Coaching India Center "

End Sub

Private Sub txtCCode_LostFocus()
    'txtCCode.Text = StrConv(txtCCode.Text,vbProperCase )
End Sub

Private Sub txtIncharge_LostFocus()
    txtIncharge.Text = StrConv(txtIncharge.Text, vbProperCase)
End Sub
