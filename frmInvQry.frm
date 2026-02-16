VERSION 5.00
Begin VB.Form frmInvQry 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Query Builder"
   ClientHeight    =   1890
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4290
   Icon            =   "frmInvQry.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1890
   ScaleWidth      =   4290
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.PictureBox Picture1 
      BorderStyle     =   0  'None
      Height          =   1815
      Left            =   0
      ScaleHeight     =   1815
      ScaleWidth      =   4215
      TabIndex        =   0
      Top             =   0
      Width           =   4215
      Begin VB.ComboBox cmbYear 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         ItemData        =   "frmInvQry.frx":0442
         Left            =   1800
         List            =   "frmInvQry.frx":0444
         TabIndex        =   2
         Text            =   " "
         ToolTipText     =   "Year"
         Top             =   480
         Width           =   1575
      End
      Begin VB.CommandButton cmdExecute 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&Run Report"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   240
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   1320
         Width           =   3735
      End
      Begin VB.Label lblHead 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Year     :"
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
         TabIndex        =   3
         Top             =   480
         Width           =   660
      End
      Begin VB.Shape Shape1 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   1  'Opaque
         Height          =   975
         Left            =   120
         Shape           =   4  'Rounded Rectangle
         Top             =   120
         Width           =   3975
      End
   End
End
Attribute VB_Name = "frmInvQry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim eSql As String
Dim eqRs As New ADODB.Recordset
Dim iEq As Integer
Dim iEq1 As Integer
Dim fDt As String
Dim eDt As String


Private Sub cmbEnqfDate_Change()

End Sub

Private Sub cmbYear_GotFocus()
If iDt = False Then
            yearVal
     
    iDt = True
End If
End Sub

Private Sub cmdExecute_Click()
On Error Resume Next


    With ItEnvironment
    If .ItConnection.State = 0 Then
        .ItConnection.Open
        If cQry = "Invest" Then
            .Investment_Grouping Trim(cmbYear.Text)
            InvestmentRpt.Show 1
        ElseIf cQry = "Trans" Then
            .BankTrans_Grouping Trim(cmbYear.Text)
            BankTranRpt.Show 1
        ElseIf cQry = "Leg_Prof" Then
            .Leg_Prof_Grouping Trim(cmbYear.Text)
            Leg_ProgRpt.Show 1
        ElseIf cQry = "Solicitor" Then
            .Solicitor_Det_Grouping Trim(cmbYear.Text)
                SolicitorRpt.Show 1
        ElseIf cQry = "Account" Then
            .BankAccount Trim(cmbYear.Text)
            BankAccount.Show 1
        ElseIf cQry = "Court" Then
        
            .Court_Det (Trim(cmbYear.Text))
            CourtRpt.Show
        End If
    ElseIf .ItConnection.State <> 0 Then
        .ItConnection.Close
        .ItConnection.Open
        If cQry = "Invest" Then
                .Investment_Grouping Trim(cmbYear.Text)
                    InvestmentRpt.Show 1
        ElseIf cQry = "Trans" Then
                .BankTrans_Grouping Trim(cmbYear.Text)
                    BankTranRpt.Show 1
        ElseIf cQry = "Leg_Prof" Then
                .Leg_Prof_Grouping Trim(cmbYear.Text)
                    Leg_ProgRpt.Show 1
        ElseIf cQry = "Solicitor" Then
             .Solicitor_Det_Grouping Trim(cmbYear.Text)
                 SolicitorRpt.Show
        ElseIf cQry = "Account" Then
            .BankAccount Trim(cmbYear.Text)
            BankAccount.Show 1
        ElseIf cQry = "Court" Then
        
            .Court_Det (Trim(cmbYear.Text))
            CourtRpt.Show
                    
        End If
    End If
End With



    If Err Then
    MsgBox Err.Description
    End If

End Sub

Private Sub Form_Load()
   ' Call Main_Name("Query Builder")

End Sub
Private Sub yearVal()

    Dim iInv As Integer, iCt As Integer
    cmbYear.Clear
    Set nRs = Nothing
    DataConnection
    If cQry = "Invest" Then
        sql = "select Year from Inv_Building_prop"
    ElseIf cQry = "Trans" Then
        sql = "Select Account_No from Bank_Transaction"
    ElseIf cQry = "Leg_Prof" Then
        sql = "Select Year from prof_Act_det"
    ElseIf cQry = "Solicitor" Then
        sql = "Select distinct(Year) from Solicitor_Master"
    ElseIf cQry = "Account" Then
        sql = "Select Account_No from Bank_Account"
    ElseIf cQry = "Court" Then
        sql = "Select C_Code from Court"
    End If
    nRs.Open sql, cN, adOpenKeyset, adLockOptimistic

    nRs.MoveLast
    iCt = nRs.RecordCount
    nRs.MoveFirst
    If cQry = "Invest" Then
            For iInv = 1 To iCt
                If nRs("Year") = "" Then GoTo 2
                    cmbYear.AddItem nRs("Year")
2
                nRs.MoveNext
            Next iInv
    ElseIf cQry = "Trans" Then
          For iInv = 1 To iCt
                If nRs("Account_No") = "" Then GoTo 4
                    cmbYear.AddItem nRs("Account_No")
4
                nRs.MoveNext
            Next iInv
    ElseIf cQry = "Leg_Prof" Then
      For iInv = 1 To iCt
                If nRs("Year") = "" Then GoTo 6
                    cmbYear.AddItem nRs("Year")
6
                nRs.MoveNext
            Next iInv
    ElseIf cQry = "Solicitor" Then
      For iInv = 1 To iCt
                If nRs("Year") = "" Then GoTo 8
                    cmbYear.AddItem nRs("Year")
8
                nRs.MoveNext
            Next iInv
    ElseIf cQry = "Account" Then
    For iInv = 1 To iCt
                If nRs("Account_No") = "" Then GoTo 10
                    cmbYear.AddItem nRs("Account_No")
10
                nRs.MoveNext
            Next iInv
    ElseIf cQry = "Court" Then
    For iInv = 1 To iCt
                If nRs("C_Code") = "" Then GoTo 12
                    cmbYear.AddItem nRs("C_Code")
12
                nRs.MoveNext
            Next iInv
    
    
    End If
    Set nRs = Nothing
End Sub

