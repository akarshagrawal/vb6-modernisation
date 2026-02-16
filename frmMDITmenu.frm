VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.MDIForm frmMDITMenu 
   BackColor       =   &H8000000C&
   Caption         =   " Accounting - Lawyer Firm"
   ClientHeight    =   5190
   ClientLeft      =   165
   ClientTop       =   450
   ClientWidth     =   8955
   Icon            =   "frmMDITmenu.frx":0000
   LinkTopic       =   "MDIForm1"
   LockControls    =   -1  'True
   Picture         =   "frmMDITmenu.frx":0442
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   720
      Top             =   2760
   End
   Begin MSComctlLib.StatusBar stsbar 
      Align           =   2  'Align Bottom
      Height          =   390
      Left            =   0
      TabIndex        =   0
      Top             =   4800
      Width           =   8955
      _ExtentX        =   15796
      _ExtentY        =   688
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   4
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   2117
            MinWidth        =   2117
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   5292
            MinWidth        =   5292
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   3528
            MinWidth        =   3528
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
         EndProperty
      EndProperty
   End
   Begin VB.Menu File 
      Caption         =   "&File"
      Begin VB.Menu Exit 
         Caption         =   "E&xit"
      End
   End
   Begin VB.Menu Lawyers 
      Caption         =   "Legal"
      Begin VB.Menu Legal_Profession 
         Caption         =   "&Legal Profession"
      End
      Begin VB.Menu Leg_Gap 
         Caption         =   "-"
      End
      Begin VB.Menu Lawyers_Yearly_Cases 
         Caption         =   "Lawyers_Cases"
      End
      Begin VB.Menu case_mast_gap 
         Caption         =   "-"
      End
      Begin VB.Menu Solicitor_Det 
         Caption         =   "Solicitors"
      End
      Begin VB.Menu sol_gapp 
         Caption         =   "-"
      End
      Begin VB.Menu case_mast 
         Caption         =   "Case Details Master"
      End
      Begin VB.Menu Case_det_Gap 
         Caption         =   "-"
      End
      Begin VB.Menu Law_Per_Det 
         Caption         =   "Junior Lawyer Details"
      End
      Begin VB.Menu Law_Per_Det_Gap 
         Caption         =   "-"
      End
      Begin VB.Menu Court_Det 
         Caption         =   "Court Details"
      End
   End
   Begin VB.Menu Exp_Details 
      Caption         =   "Expenditure "
      Begin VB.Menu Comp_Overheads 
         Caption         =   "&Overheads"
      End
      Begin VB.Menu Com_Gap 
         Caption         =   "-"
      End
      Begin VB.Menu Invest_prop 
         Caption         =   "&Investment in Property"
      End
   End
   Begin VB.Menu Others 
      Caption         =   "Bank and Personal"
      Begin VB.Menu Bank_Repp 
         Caption         =   "Bank "
         Begin VB.Menu Bank_Trans 
            Caption         =   "Bank Transaction"
         End
         Begin VB.Menu Bank_M_Gap 
            Caption         =   "-"
         End
         Begin VB.Menu Bank_Acc 
            Caption         =   "Bank Account"
         End
         Begin VB.Menu bankAC_Gap 
            Caption         =   "-"
         End
         Begin VB.Menu Bank_Mast 
            Caption         =   "Bank Details"
         End
      End
      Begin VB.Menu Tran_Gap 
         Caption         =   "-"
      End
      Begin VB.Menu Per_Details 
         Caption         =   "Personal Details"
      End
   End
   Begin VB.Menu Reports_Master 
      Caption         =   "Reports"
      Begin VB.Menu legap_Reports 
         Caption         =   "Legal "
         Begin VB.Menu Leg_prof_Rep 
            Caption         =   "Legal Profession Report"
         End
         Begin VB.Menu lgp_rep 
            Caption         =   "-"
         End
         Begin VB.Menu Sol_Rep 
            Caption         =   "Solicitor Report"
         End
         Begin VB.Menu sol_gap 
            Caption         =   "-"
         End
         Begin VB.Menu Lawyer_Report 
            Caption         =   "Lawyers Report"
         End
         Begin VB.Menu per_repr 
            Caption         =   "-"
         End
         Begin VB.Menu Court_List 
            Caption         =   "Court "
         End
      End
      Begin VB.Menu inv_Gap 
         Caption         =   "-"
      End
      Begin VB.Menu Inv_Rep 
         Caption         =   "Investment Report"
         Begin VB.Menu Inv_Land_Rep 
            Caption         =   "Investment in Property"
         End
      End
      Begin VB.Menu Bank_Gap 
         Caption         =   "-"
      End
      Begin VB.Menu Bank_Rep 
         Caption         =   "Bank "
         Begin VB.Menu Bank_Trans_Rep 
            Caption         =   "Bank Transaction"
         End
         Begin VB.Menu bank_tran_Gap 
            Caption         =   "-"
         End
         Begin VB.Menu Bank_Account_Rep 
            Caption         =   "Bank Account"
         End
      End
      Begin VB.Menu per_gap 
         Caption         =   "-"
      End
      Begin VB.Menu per_rep 
         Caption         =   "Personal Report"
      End
   End
   Begin VB.Menu Help_Mast 
      Caption         =   "&Help"
   End
End
Attribute VB_Name = "frmMDITMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Bank_Acc_Click()
    frmBankAccount.Show
End Sub

Private Sub Bank_Account_Rep_Click()
    cQry = "Account"
    frmInvQry.lblHead.Caption = "Account No"
    iDt = False
    frmInvQry.Show 1
End Sub

Private Sub Bank_Mast_Click()
    frmBankMast.Show
End Sub

Private Sub Bank_Trans_Click()
    frmBankTrans.Show
End Sub

Private Sub Bank_Trans_Rep_Click()
    cQry = "Trans"
    frmInvQry.lblHead.Caption = "Account No"
    iDt = False
    frmInvQry.Show 1
End Sub

Private Sub case_mast_Click()
    frmCaseDetails.Show
End Sub

Private Sub Close_Click()

End Sub

Private Sub Comp_Overheads_Click()
    frmExpenditure.Show
    
End Sub

Private Sub Court_Det_Click()
    frmCourt.Show
End Sub

Private Sub Court_List_Click()
   cQry = "Court"
    frmInvQry.lblHead.Caption = "Court Code"
    iDt = False
    frmInvQry.Show
End Sub

Private Sub Exit_Click()
    End
End Sub

Private Sub Inv_Land_Rep_Click()
    cQry = "Invest"
    frmInvQry.lblHead.Caption = "Year"
    iDt = False
    frmInvQry.Show
End Sub

Private Sub Invest_prop_Click()
    frmInvProperty.Show
End Sub

Private Sub Law_Per_Det_Click()
    frmPerLawyer.Show
End Sub

Private Sub Lawyer_Report_Click()
    LawyerPer.Show 1
End Sub

Private Sub Lawyers_Yearly_Cases_Click()
    frmLawyers.Show
End Sub

Private Sub Leg_prof_Rep_Click()
    cQry = "Leg_Prof"
    frmInvQry.lblHead.Caption = "Year"
    iDt = False
    frmInvQry.Show
End Sub

Private Sub Legal_Profession_Click()
    frmLegalProf.Show
End Sub

Private Sub MDIForm_Load()
stsbar.Panels(1).Text = Format(Date, "dd-mmm-yyyy")


End Sub

Private Sub Per_Details_Click()
    frmPersonal.Show
End Sub

Private Sub Per_Rep_Click()
    PersonalRpt.Show
End Sub

Private Sub Sol_Rep_Click()
    cQry = "Solicitor"
    frmInvQry.lblHead.Caption = "Year"
    iDt = False
    frmInvQry.Show
    
End Sub

Private Sub Solicitor_Det_Click()
    frmSolicitor.Show
End Sub

Private Sub Timer1_Timer()
stsbar.Panels(4).Text = Format(Time, "HH:MM:SS")
End Sub
