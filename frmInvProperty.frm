VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmInvProperty 
   BackColor       =   &H00FFFF80&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Investment in property"
   ClientHeight    =   6000
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   9030
   Icon            =   "frmInvProperty.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6000
   ScaleWidth      =   9030
   StartUpPosition =   1  'CenterOwner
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
      TabIndex        =   84
      Top             =   5595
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
      TabIndex        =   83
      Top             =   5595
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
      TabIndex        =   82
      Top             =   5595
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
      TabIndex        =   81
      Top             =   5595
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
      TabIndex        =   85
      Top             =   5595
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
      TabIndex        =   133
      Top             =   5595
      Width           =   1095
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
      Left            =   8040
      Style           =   1  'Graphical
      TabIndex        =   86
      Top             =   5445
      Width           =   855
   End
   Begin VB.PictureBox DateTime1 
      Height          =   585
      Left            =   6240
      ScaleHeight     =   525
      ScaleWidth      =   1590
      TabIndex        =   87
      Top             =   -840
      Width           =   1650
   End
   Begin TabDlg.SSTab sstabProp 
      Height          =   5415
      Left            =   0
      TabIndex        =   88
      Top             =   0
      Width           =   9000
      _ExtentX        =   15875
      _ExtentY        =   9551
      _Version        =   393216
      Style           =   1
      Tabs            =   4
      TabsPerRow      =   4
      TabHeight       =   520
      BackColor       =   14811135
      TabCaption(0)   =   "Immovable Property - Land"
      TabPicture(0)   =   "frmInvProperty.frx":0442
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Shape2"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label8"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label7"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label5"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label4"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label2"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Label1"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "lblLabel"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Label6"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Label3"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Label38"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "chkLandType"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "mskDtAcq"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "txtCostPurchased"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "txtImpAmt"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "txtTotLPCost"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "chkCDAcBook"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "txtMortDet"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "chkMortgageStat"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "txtMortAmt"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "monDt"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "cmbYear"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).ControlCount=   22
      TabCaption(1)   =   "Immovable Property - Building"
      TabPicture(1)   =   "frmInvProperty.frx":045E
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Shape3"
      Tab(1).Control(1)=   "Label9"
      Tab(1).Control(2)=   "Label10"
      Tab(1).Control(3)=   "Label11"
      Tab(1).Control(4)=   "lblMortAmt"
      Tab(1).Control(5)=   "Label39"
      Tab(1).Control(6)=   "mskDTHouse"
      Tab(1).Control(7)=   "chkConst"
      Tab(1).Control(8)=   "chkRConst"
      Tab(1).Control(9)=   "chkCnotDebAC"
      Tab(1).Control(10)=   "chkDebExpIncur"
      Tab(1).Control(11)=   "chkHMortgaged"
      Tab(1).Control(12)=   "txtConst"
      Tab(1).Control(13)=   "txtReconst"
      Tab(1).Control(14)=   "txtRenovation"
      Tab(1).Control(15)=   "txtAlteration"
      Tab(1).Control(16)=   "txtMajRepair"
      Tab(1).Control(17)=   "txtTotCost"
      Tab(1).Control(18)=   "txtMortHAmt"
      Tab(1).Control(19)=   "chkMajorRepairs"
      Tab(1).Control(20)=   "chkAlteration"
      Tab(1).Control(21)=   "chkRenovation"
      Tab(1).Control(22)=   "txtPurHCost"
      Tab(1).Control(23)=   "dtHouse"
      Tab(1).ControlCount=   24
      TabCaption(2)   =   "Movable Property - 1"
      TabPicture(2)   =   "frmInvProperty.frx":047A
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "txtTotMov"
      Tab(2).Control(1)=   "txtDepFam"
      Tab(2).Control(2)=   "txtDepFirm"
      Tab(2).Control(3)=   "txtDepCmpy"
      Tab(2).Control(4)=   "txtSBACBanks"
      Tab(2).Control(5)=   "txtDebCmpy"
      Tab(2).Control(6)=   "txtBearerBonds"
      Tab(2).Control(7)=   "txtPrizeBonds"
      Tab(2).Control(8)=   "txtTRBill"
      Tab(2).Control(9)=   "txtPOSBAC"
      Tab(2).Control(10)=   "txtNSC"
      Tab(2).Control(11)=   "txtPOCashCert"
      Tab(2).Control(12)=   "txtLoanLocalAuth"
      Tab(2).Control(13)=   "txtGovtSecCen"
      Tab(2).Control(14)=   "txtGovtSecSt"
      Tab(2).Control(15)=   "chkDepCmpy"
      Tab(2).Control(16)=   "chkDepFirms"
      Tab(2).Control(17)=   "chkGovtSecCen"
      Tab(2).Control(18)=   "chkLoanLocalAuth"
      Tab(2).Control(19)=   "chkPOCashCert"
      Tab(2).Control(20)=   "chkNSC"
      Tab(2).Control(21)=   "chkPOSBAC"
      Tab(2).Control(22)=   "chkTrBill"
      Tab(2).Control(23)=   "chkPrizeBonds"
      Tab(2).Control(24)=   "chkBearerBonds"
      Tab(2).Control(25)=   "chkDebCom"
      Tab(2).Control(26)=   "chkSBACBanks"
      Tab(2).Control(27)=   "chkGovtSecState"
      Tab(2).Control(28)=   "chkDepFam"
      Tab(2).Control(29)=   "Label41"
      Tab(2).Control(30)=   "Label25"
      Tab(2).Control(31)=   "Label24"
      Tab(2).Control(32)=   "Label23"
      Tab(2).Control(33)=   "Label22"
      Tab(2).Control(34)=   "Label21"
      Tab(2).Control(35)=   "Label20"
      Tab(2).Control(36)=   "Label19"
      Tab(2).Control(37)=   "Label18"
      Tab(2).Control(38)=   "Label17"
      Tab(2).Control(39)=   "Label16"
      Tab(2).Control(40)=   "Label15"
      Tab(2).Control(41)=   "Label14"
      Tab(2).Control(42)=   "Label13"
      Tab(2).Control(43)=   "Label12"
      Tab(2).Control(44)=   "Shape4"
      Tab(2).ControlCount=   45
      TabCaption(3)   =   "Movable Property - 2"
      TabPicture(3)   =   "frmInvProperty.frx":0496
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "txtTotMov2"
      Tab(3).Control(1)=   "chkJewellery"
      Tab(3).Control(2)=   "txtJewellery"
      Tab(3).Control(3)=   "txtCashBankLocker"
      Tab(3).Control(4)=   "txtCashOnHand"
      Tab(3).Control(5)=   "txtOrnaments"
      Tab(3).Control(6)=   "txtBullion"
      Tab(3).Control(7)=   "txtAggrPaidTax"
      Tab(3).Control(8)=   "txtLoanSec"
      Tab(3).Control(9)=   "txtAdvances"
      Tab(3).Control(10)=   "txtShaJSCmpy"
      Tab(3).Control(11)=   "txtDepAgencies"
      Tab(3).Control(12)=   "txtDepLeases"
      Tab(3).Control(13)=   "txtDepContracts"
      Tab(3).Control(14)=   "txtDepIndv"
      Tab(3).Control(15)=   "chkOrnaments"
      Tab(3).Control(16)=   "chkCashOnHand"
      Tab(3).Control(17)=   "chkDepIndv"
      Tab(3).Control(18)=   "chkContracts"
      Tab(3).Control(19)=   "chkLeases"
      Tab(3).Control(20)=   "chkAgencies"
      Tab(3).Control(21)=   "chkShareJSCmpy"
      Tab(3).Control(22)=   "chkAdvances"
      Tab(3).Control(23)=   "chkLoanSec"
      Tab(3).Control(24)=   "chkAggtPaidTaxIns"
      Tab(3).Control(25)=   "chkBullion"
      Tab(3).Control(26)=   "chkBankLocker"
      Tab(3).Control(27)=   "Label42"
      Tab(3).Control(28)=   "Label40"
      Tab(3).Control(29)=   "Label37"
      Tab(3).Control(30)=   "Label36"
      Tab(3).Control(31)=   "Label35"
      Tab(3).Control(32)=   "Label34"
      Tab(3).Control(33)=   "Label33"
      Tab(3).Control(34)=   "Label32"
      Tab(3).Control(35)=   "Label31"
      Tab(3).Control(36)=   "Label30"
      Tab(3).Control(37)=   "Label29"
      Tab(3).Control(38)=   "Label28"
      Tab(3).Control(39)=   "Label27"
      Tab(3).Control(40)=   "Label26"
      Tab(3).Control(41)=   "Shape5"
      Tab(3).ControlCount=   42
      Begin VB.TextBox txtTotMov2 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   -67440
         MaxLength       =   25
         TabIndex        =   136
         Text            =   " "
         ToolTipText     =   "Cost Purchased"
         Top             =   720
         Width           =   1200
      End
      Begin VB.TextBox txtTotMov 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   -67680
         MaxLength       =   25
         TabIndex        =   134
         Text            =   " "
         ToolTipText     =   "Cost Purchased"
         Top             =   4560
         Width           =   1200
      End
      Begin VB.CheckBox chkJewellery 
         BackColor       =   &H80000018&
         Caption         =   "Jewellery"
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
         Height          =   375
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   75
         ToolTipText     =   "Jewellery"
         Top             =   4240
         Width           =   2295
      End
      Begin VB.TextBox txtJewellery 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   76
         Text            =   " "
         ToolTipText     =   "Jewellery"
         Top             =   4240
         Visible         =   0   'False
         Width           =   1200
      End
      Begin MSComCtl2.MonthView dtHouse 
         Height          =   2370
         Left            =   -71640
         TabIndex        =   129
         Top             =   960
         Visible         =   0   'False
         Width           =   2700
         _ExtentX        =   4763
         _ExtentY        =   4180
         _Version        =   393216
         ForeColor       =   -2147483630
         BackColor       =   16777088
         Appearance      =   1
         StartOfWeek     =   95223809
         CurrentDate     =   37283
      End
      Begin VB.TextBox txtPurHCost 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -71640
         MaxLength       =   25
         TabIndex        =   11
         Text            =   " "
         ToolTipText     =   "Purchasing Cost "
         Top             =   1080
         Width           =   1200
      End
      Begin VB.ComboBox cmbYear 
         Appearance      =   0  'Flat
         BackColor       =   &H80000014&
         Height          =   315
         ItemData        =   "frmInvProperty.frx":04B2
         Left            =   3240
         List            =   "frmInvProperty.frx":04E0
         TabIndex        =   0
         Text            =   " "
         ToolTipText     =   "Year"
         Top             =   840
         Width           =   1815
      End
      Begin MSComCtl2.MonthView monDt 
         Height          =   2370
         Left            =   3240
         TabIndex        =   3
         Top             =   1440
         Visible         =   0   'False
         Width           =   2700
         _ExtentX        =   4763
         _ExtentY        =   4180
         _Version        =   393216
         ForeColor       =   -2147483630
         BackColor       =   16777088
         Appearance      =   1
         StartOfWeek     =   95223809
         CurrentDate     =   37283
      End
      Begin VB.TextBox txtCashBankLocker 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   80
         Text            =   " "
         ToolTipText     =   "Cash on Bank Locker"
         Top             =   4900
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtCashOnHand 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   78
         Text            =   " "
         ToolTipText     =   "Cash on hand"
         Top             =   4570
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtOrnaments 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   74
         Text            =   " "
         ToolTipText     =   "Ornaments"
         Top             =   3910
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtBullion 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   72
         Text            =   " "
         ToolTipText     =   "Bullion"
         Top             =   3580
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtAggrPaidTax 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   70
         Text            =   " "
         ToolTipText     =   " Aggregate Amount paid to Tax & Insurance"
         Top             =   3200
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtLoanSec 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   68
         Text            =   " "
         ToolTipText     =   " Loan against securities"
         Top             =   2800
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtAdvances 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   66
         Text            =   " "
         ToolTipText     =   "Advances"
         Top             =   2440
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtShaJSCmpy 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   64
         Text            =   " "
         ToolTipText     =   "Shares"
         Top             =   2100
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtDepAgencies 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   62
         Text            =   " "
         ToolTipText     =   " Deposit with agencies"
         Top             =   1750
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtDepLeases 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   60
         Text            =   " "
         ToolTipText     =   " Deposit with leases"
         Top             =   1400
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtDepContracts 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   58
         Text            =   " "
         ToolTipText     =   " Deposit with contracts"
         Top             =   1050
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtDepIndv 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   56
         Text            =   " "
         ToolTipText     =   " Deposit with Individuals"
         Top             =   720
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtDepFam 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   54
         Text            =   " "
         ToolTipText     =   " Deposit with Families"
         Top             =   4560
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtDepFirm 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   52
         Text            =   " "
         ToolTipText     =   "Deposit with Firms"
         Top             =   4260
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtDepCmpy 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   50
         Text            =   " "
         ToolTipText     =   "Deposit with companies"
         Top             =   3960
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtSBACBanks 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   48
         Text            =   " "
         ToolTipText     =   " SB A/C with Banks"
         Top             =   3660
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtDebCmpy 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   46
         Text            =   " "
         ToolTipText     =   "Debenture of companies"
         Top             =   3360
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtBearerBonds 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   44
         Text            =   " "
         ToolTipText     =   "Bearer Bonds"
         Top             =   3060
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtPrizeBonds 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   42
         Text            =   " "
         ToolTipText     =   "Prize Bonds"
         Top             =   2760
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtTRBill 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   40
         Text            =   " "
         ToolTipText     =   "Treasury Bills"
         Top             =   2460
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtPOSBAC 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   38
         Text            =   " "
         ToolTipText     =   " PO SB A/C"
         Top             =   2160
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtNSC 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   36
         Text            =   " "
         ToolTipText     =   " NSC"
         Top             =   1860
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtPOCashCert 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   34
         Text            =   " "
         ToolTipText     =   " PO Cash Certificate"
         Top             =   1560
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtLoanLocalAuth 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   32
         Text            =   " "
         ToolTipText     =   "Loan of Local Authorities"
         Top             =   1260
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtGovtSecCen 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   30
         Text            =   " "
         ToolTipText     =   "Govt Securities(Central)"
         Top             =   960
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtGovtSecSt 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   28
         Text            =   " "
         ToolTipText     =   "Govt Securities(State)"
         Top             =   660
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.CheckBox chkOrnaments 
         BackColor       =   &H80000018&
         Caption         =   "Ornaments"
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
         Height          =   375
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   73
         ToolTipText     =   "Ornaments"
         Top             =   3910
         Width           =   2295
      End
      Begin VB.CheckBox chkCashOnHand 
         BackColor       =   &H80000018&
         Caption         =   "Cash on hand"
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
         Height          =   375
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   77
         ToolTipText     =   "Cash on hand"
         Top             =   4570
         Width           =   2295
      End
      Begin VB.CheckBox chkDepIndv 
         BackColor       =   &H80000018&
         Caption         =   "Deposits with Individuals"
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
         Height          =   255
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   55
         ToolTipText     =   " Deposit with Individuals"
         Top             =   720
         Width           =   2415
      End
      Begin VB.CheckBox chkContracts 
         BackColor       =   &H80000018&
         Caption         =   "Deposits with contracts"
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
         Height          =   255
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   57
         ToolTipText     =   " Deposit with contracts"
         Top             =   1050
         Width           =   2295
      End
      Begin VB.CheckBox chkLeases 
         BackColor       =   &H80000018&
         Caption         =   "Deposits with Leases"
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
         Height          =   255
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   59
         ToolTipText     =   " Deposit with leases"
         Top             =   1400
         Width           =   2295
      End
      Begin VB.CheckBox chkAgencies 
         BackColor       =   &H80000018&
         Caption         =   "Deposits with agencies"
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
         Height          =   255
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   61
         ToolTipText     =   " Deposit with agencies"
         Top             =   1750
         Width           =   2415
      End
      Begin VB.CheckBox chkShareJSCmpy 
         BackColor       =   &H80000018&
         Caption         =   "Share in Joint Stock Company"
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
         Height          =   255
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   63
         ToolTipText     =   "Shares "
         Top             =   2100
         Width           =   2895
      End
      Begin VB.CheckBox chkAdvances 
         BackColor       =   &H80000018&
         Caption         =   "Advances"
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
         Height          =   255
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   65
         ToolTipText     =   "Advances"
         Top             =   2440
         Width           =   2055
      End
      Begin VB.CheckBox chkLoanSec 
         BackColor       =   &H80000018&
         Caption         =   "Loan Against Securities"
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
         Height          =   255
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   67
         ToolTipText     =   " Loan against securities"
         Top             =   2800
         Width           =   2655
      End
      Begin VB.CheckBox chkAggtPaidTaxIns 
         BackColor       =   &H80000018&
         Caption         =   "Aggregate amount paid to TAX and Insurance"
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
         Height          =   495
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   69
         ToolTipText     =   " Aggregate Amount paid to Tax & Insurance"
         Top             =   3100
         Width           =   2295
      End
      Begin VB.CheckBox chkBullion 
         BackColor       =   &H80000018&
         Caption         =   "Bullion"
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
         Height          =   375
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   71
         ToolTipText     =   "Bullion"
         Top             =   3580
         Width           =   2295
      End
      Begin VB.CheckBox chkBankLocker 
         BackColor       =   &H80000018&
         Caption         =   "Cash on Bank Locker"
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
         Height          =   375
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   79
         ToolTipText     =   "Cash on Bank Locker"
         Top             =   4900
         Width           =   2295
      End
      Begin VB.CheckBox chkDepCmpy 
         BackColor       =   &H80000018&
         Caption         =   "Deposit with companies"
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
         Height          =   255
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   49
         ToolTipText     =   "Deposit with companies"
         Top             =   3960
         Width           =   2295
      End
      Begin VB.CheckBox chkDepFirms 
         BackColor       =   &H80000018&
         Caption         =   "Deposits with Firms"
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
         Height          =   255
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   51
         ToolTipText     =   "Deposit with Firms "
         Top             =   4260
         Width           =   2055
      End
      Begin VB.CheckBox chkGovtSecCen 
         BackColor       =   &H80000018&
         Caption         =   "Govt Securities (Central)"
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
         Height          =   255
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   29
         ToolTipText     =   "Govt Securities(Central)"
         Top             =   960
         Width           =   2295
      End
      Begin VB.CheckBox chkLoanLocalAuth 
         BackColor       =   &H80000018&
         Caption         =   "Loan of local authorities"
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
         Height          =   255
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   31
         ToolTipText     =   "Loan of Local Authorities"
         Top             =   1260
         Width           =   2295
      End
      Begin VB.CheckBox chkPOCashCert 
         BackColor       =   &H80000018&
         Caption         =   "Post Office Cash Certificate"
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
         Height          =   255
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   33
         ToolTipText     =   " PO Cash Certificate"
         Top             =   1560
         Width           =   2655
      End
      Begin VB.CheckBox chkNSC 
         BackColor       =   &H80000018&
         Caption         =   "National Saving Certificate"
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
         Height          =   255
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   35
         ToolTipText     =   " NSC"
         Top             =   1860
         Width           =   2535
      End
      Begin VB.CheckBox chkPOSBAC 
         BackColor       =   &H80000018&
         Caption         =   "Post Office SB A/C"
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
         Height          =   255
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   37
         ToolTipText     =   " PO SB A/C"
         Top             =   2160
         Width           =   2055
      End
      Begin VB.CheckBox chkTrBill 
         BackColor       =   &H80000018&
         Caption         =   "Treasury Bills"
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
         Height          =   255
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   39
         ToolTipText     =   "Treasury Bills"
         Top             =   2460
         Width           =   2055
      End
      Begin VB.CheckBox chkPrizeBonds 
         BackColor       =   &H80000018&
         Caption         =   "Prize Bonds"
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
         Height          =   255
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   41
         ToolTipText     =   "Prize Bonds"
         Top             =   2760
         Width           =   2055
      End
      Begin VB.CheckBox chkBearerBonds 
         BackColor       =   &H80000018&
         Caption         =   "Bearer Bonds"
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
         Height          =   255
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   43
         ToolTipText     =   "Bearer Bonds"
         Top             =   3060
         Width           =   2055
      End
      Begin VB.CheckBox chkDebCom 
         BackColor       =   &H80000018&
         Caption         =   "Debenture of companies"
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
         Height          =   255
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   45
         ToolTipText     =   "Debenture of companies"
         Top             =   3360
         Width           =   2415
      End
      Begin VB.CheckBox chkSBACBanks 
         BackColor       =   &H80000018&
         Caption         =   "SB A/C with Banks"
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
         Height          =   255
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   47
         ToolTipText     =   " SB A/C with Banks"
         Top             =   3660
         Width           =   2055
      End
      Begin VB.CheckBox chkGovtSecState 
         BackColor       =   &H80000018&
         Caption         =   "Govt Securities( State)"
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
         Height          =   255
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   27
         ToolTipText     =   "Govt Securities(State)"
         Top             =   660
         Width           =   2415
      End
      Begin VB.CheckBox chkDepFam 
         BackColor       =   &H80000018&
         Caption         =   "Deposits with Families"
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
         Height          =   255
         Left            =   -74520
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   53
         ToolTipText     =   " Deposit with Families"
         Top             =   4560
         Width           =   2415
      End
      Begin VB.CheckBox chkRenovation 
         BackColor       =   &H80000018&
         Caption         =   "Renovation"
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
         Height          =   255
         Left            =   -74280
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   16
         ToolTipText     =   "Renovation"
         Top             =   2805
         Width           =   2055
      End
      Begin VB.CheckBox chkAlteration 
         BackColor       =   &H80000018&
         Caption         =   "Alteration"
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
         Height          =   255
         Left            =   -74280
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   18
         ToolTipText     =   " Alteration Expenses"
         Top             =   3165
         Width           =   2055
      End
      Begin VB.CheckBox chkMajorRepairs 
         BackColor       =   &H80000018&
         Caption         =   "Major Repairs"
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
         Height          =   255
         Left            =   -74280
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   20
         ToolTipText     =   "Major Reairs"
         Top             =   3510
         Width           =   2055
      End
      Begin VB.TextBox txtMortHAmt 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70800
         MaxLength       =   25
         TabIndex        =   26
         Text            =   " "
         ToolTipText     =   "Cost Purchased"
         Top             =   4740
         Width           =   1200
      End
      Begin VB.TextBox txtTotCost 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   255
         Left            =   -68280
         MaxLength       =   25
         TabIndex        =   22
         Text            =   " "
         ToolTipText     =   "Cost Purchased"
         Top             =   3660
         Width           =   1200
      End
      Begin VB.TextBox txtMajRepair 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -71640
         MaxLength       =   25
         TabIndex        =   21
         Text            =   " "
         ToolTipText     =   "Major Repairs"
         Top             =   3510
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtAlteration 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -71640
         MaxLength       =   25
         TabIndex        =   19
         Text            =   " "
         ToolTipText     =   " Alteration Expenses"
         Top             =   3165
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtRenovation 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -71640
         MaxLength       =   25
         TabIndex        =   17
         Text            =   " "
         ToolTipText     =   "Renovation"
         Top             =   2805
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtReconst 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -71640
         MaxLength       =   25
         TabIndex        =   15
         Text            =   " "
         ToolTipText     =   "Re-Construction"
         Top             =   2460
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtConst 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -71640
         MaxLength       =   25
         TabIndex        =   13
         Text            =   " "
         ToolTipText     =   " Construction"
         Top             =   2115
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.CheckBox chkHMortgaged 
         BackColor       =   &H80000018&
         Caption         =   "Whether Mortgaged ?"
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
         Height          =   255
         Left            =   -74280
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   25
         ToolTipText     =   " Mortgaged(?)"
         Top             =   4680
         Width           =   2055
      End
      Begin VB.CheckBox chkDebExpIncur 
         BackColor       =   &H80000018&
         Caption         =   "Whether it was so debited as and when expenditure incurred ?"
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
         Height          =   255
         Left            =   -74280
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   24
         ToolTipText     =   " Debited in A/C Books as and when expenditure incurred"
         Top             =   4320
         Width           =   5415
      End
      Begin VB.CheckBox chkCnotDebAC 
         BackColor       =   &H80000018&
         Caption         =   "Whether this cost was not debited to the account books at all"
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
         Height          =   255
         Left            =   -74280
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   23
         ToolTipText     =   " Debited to A/C Books(?)"
         Top             =   4020
         Width           =   5295
      End
      Begin VB.CheckBox chkRConst 
         BackColor       =   &H80000018&
         Caption         =   "Re - Construction"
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
         Height          =   255
         Left            =   -74280
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   14
         ToolTipText     =   "Re-Construction"
         Top             =   2460
         Width           =   2055
      End
      Begin VB.CheckBox chkConst 
         BackColor       =   &H80000018&
         Caption         =   "Construction"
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
         Height          =   255
         Left            =   -74280
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   12
         ToolTipText     =   " Construction"
         Top             =   2115
         Width           =   2055
      End
      Begin VB.TextBox txtMortAmt 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3360
         MaxLength       =   25
         TabIndex        =   9
         Text            =   " "
         ToolTipText     =   "Mortgage Amount"
         Top             =   4980
         Width           =   1200
      End
      Begin VB.CheckBox chkMortgageStat 
         BackColor       =   &H80000018&
         Caption         =   "Mortgage?"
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
         Height          =   495
         Left            =   600
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   7
         ToolTipText     =   " Mortgage (?)"
         Top             =   4380
         Width           =   1215
      End
      Begin VB.TextBox txtMortDet 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   2040
         MaxLength       =   25
         TabIndex        =   8
         Text            =   " "
         ToolTipText     =   " Mortgage Details"
         Top             =   4500
         Visible         =   0   'False
         Width           =   2760
      End
      Begin VB.CheckBox chkCDAcBook 
         BackColor       =   &H80000018&
         Caption         =   "Whether the above cost is debited to the account books ?"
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
         Height          =   495
         Left            =   600
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   6
         ToolTipText     =   " Above cost debited to A/C Books (?)"
         Top             =   3900
         Width           =   3975
      End
      Begin VB.TextBox txtTotLPCost 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3240
         MaxLength       =   25
         TabIndex        =   89
         Text            =   " "
         ToolTipText     =   " "
         Top             =   3420
         Width           =   1200
      End
      Begin VB.TextBox txtImpAmt 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3240
         MaxLength       =   25
         TabIndex        =   5
         Text            =   " "
         ToolTipText     =   "Cost of Improvements & Additions from the date of purchase"
         Top             =   2580
         Width           =   1200
      End
      Begin VB.TextBox txtCostPurchased 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3240
         MaxLength       =   25
         TabIndex        =   4
         Text            =   " "
         ToolTipText     =   "Cost Purchased"
         Top             =   2100
         Width           =   1200
      End
      Begin MSMask.MaskEdBox mskDtAcq 
         Height          =   255
         Left            =   3240
         TabIndex        =   2
         ToolTipText     =   "Acquisition Date"
         Top             =   1620
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   450
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   11
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   "_"
      End
      Begin VB.CheckBox chkLandType 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         BackColor       =   &H80000018&
         Caption         =   "Agriculture Land ?"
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
         Height          =   255
         Left            =   480
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   1
         ToolTipText     =   " Agriculture Land (?)"
         Top             =   1260
         Width           =   2950
      End
      Begin MSMask.MaskEdBox mskDTHouse 
         Height          =   255
         Left            =   -71640
         TabIndex        =   10
         ToolTipText     =   "Acquisition Date"
         Top             =   660
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   450
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   11
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   "_"
      End
      Begin VB.Label Label42 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total  Cost :"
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
         Left            =   -68640
         TabIndex        =   137
         Top             =   720
         Width           =   945
      End
      Begin VB.Label Label41 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total  Cost :"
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
         Left            =   -68880
         TabIndex        =   135
         Top             =   4560
         Width           =   945
      End
      Begin VB.Label Label40 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   132
         Top             =   4245
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label39 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cost, if purchased"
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
         Left            =   -74280
         TabIndex        =   131
         Top             =   1080
         Width           =   1410
      End
      Begin VB.Label Label38 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Assesment Year"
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
         Left            =   480
         TabIndex        =   130
         Top             =   840
         Width           =   1260
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "TOTAL"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2160
         TabIndex        =   128
         Top             =   3480
         Width           =   555
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2880
         TabIndex        =   127
         Top             =   3480
         Width           =   240
      End
      Begin VB.Label lblLabel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Date of acquisition of land"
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
         Left            =   480
         TabIndex        =   126
         Top             =   1680
         Width           =   2055
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cost if purchased ?"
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
         Left            =   480
         TabIndex        =   125
         Top             =   2160
         Width           =   1500
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Cost of subsequent additions and improvements from the date of acquition(upto date)"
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
         Height          =   705
         Left            =   480
         TabIndex        =   124
         Top             =   2640
         Width           =   2520
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2880
         TabIndex        =   123
         Top             =   2160
         Width           =   240
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2880
         TabIndex        =   122
         Top             =   2640
         Width           =   240
      End
      Begin VB.Label Label37 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   121
         Top             =   4905
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label36 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   120
         Top             =   4575
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label35 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   119
         Top             =   3915
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label34 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   118
         Top             =   3585
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label33 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   117
         Top             =   3200
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label32 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   116
         Top             =   2800
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label31 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   115
         Top             =   2440
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label30 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   114
         Top             =   2100
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label29 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   113
         Top             =   1750
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label28 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   112
         Top             =   1400
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label27 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   111
         Top             =   1050
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label26 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   110
         Top             =   720
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label25 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   109
         Top             =   4560
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label24 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   108
         Top             =   4260
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label23 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   107
         Top             =   3960
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label22 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   106
         Top             =   3660
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label21 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   105
         Top             =   3360
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   104
         Top             =   3060
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   103
         Top             =   2760
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   102
         Top             =   2460
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   101
         Top             =   2160
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   100
         Top             =   1860
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   99
         Top             =   1560
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   98
         Top             =   1260
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   97
         Top             =   960
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   96
         Top             =   660
         Visible         =   0   'False
         Width           =   240
      End
      Begin VB.Shape Shape5 
         BackColor       =   &H80000018&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00000000&
         Height          =   5055
         Left            =   -75000
         Top             =   360
         Width           =   8955
      End
      Begin VB.Shape Shape4 
         BackColor       =   &H80000018&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00000000&
         Height          =   5085
         Left            =   -75000
         Top             =   300
         Width           =   8955
      End
      Begin VB.Label lblMortAmt 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Amount :"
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
         Left            =   -71640
         TabIndex        =   95
         Top             =   4740
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "Cost of subsequent additions and improvements from the date of acquisition (upto date)"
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
         Height          =   705
         Left            =   -74280
         TabIndex        =   94
         Top             =   1380
         Visible         =   0   'False
         Width           =   4170
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total Cost :"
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
         Left            =   -69600
         TabIndex        =   93
         Top             =   3660
         Width           =   900
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Date of acquisition of House"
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
         Left            =   -74280
         TabIndex        =   92
         Top             =   600
         Width           =   2205
      End
      Begin VB.Shape Shape3 
         BackColor       =   &H80000018&
         BackStyle       =   1  'Opaque
         Height          =   5055
         Left            =   -75000
         Top             =   360
         Width           =   8955
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2880
         TabIndex        =   91
         Top             =   4980
         Width           =   240
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Mortgaged Amount"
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
         TabIndex        =   90
         Top             =   4980
         Width           =   1500
      End
      Begin VB.Shape Shape2 
         BackColor       =   &H80000018&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00000000&
         BorderWidth     =   2
         Height          =   5055
         Left            =   0
         Top             =   360
         Width           =   8955
      End
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00E0E0E0&
      BackStyle       =   1  'Opaque
      Height          =   540
      Left            =   480
      Shape           =   4  'Rounded Rectangle
      Top             =   5445
      Width           =   7380
   End
   Begin VB.Shape Shape6 
      BackColor       =   &H80000018&
      BackStyle       =   1  'Opaque
      Height          =   735
      Left            =   0
      Top             =   5400
      Width           =   9015
   End
End
Attribute VB_Name = "frmInvProperty"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim chk As String
Dim bldSql, lndSql, mSql As String
Dim dSql As String
Dim rSql As String
Dim mxRpt As String
Dim i As Integer
Dim j As Integer

Private Sub chkAdvances_Click()
    If chkAdvances.Value = Checked Then
        txtAdvances.Visible = True
    Else
        txtAdvances.Visible = False
    End If
End Sub

Private Sub chkAgencies_Click()
    If chkAgencies.Value = Checked Then
        txtDepAgencies.Visible = True
    Else
        txtDepAgencies.Visible = False
    End If
End Sub

Private Sub chkAggtPaidTaxIns_Click()
    If chkAggtPaidTaxIns.Value = Checked Then
        txtAggrPaidTax.Visible = True
    Else
        txtAggrPaidTax.Visible = False
    End If
End Sub

Private Sub chkAlteration_Click()
    If chkAlteration.Value = Checked Then
        txtAlteration.Visible = True
    Else
        txtAlteration.Visible = False
    End If
End Sub

Private Sub chkBankLocker_Click()
    If chkBankLocker.Value = Checked Then
        txtCashBankLocker.Visible = True
    Else
        txtCashBankLocker.Visible = False
    End If
End Sub

Private Sub chkBearerBonds_Click()
    If chkBearerBonds.Value = Checked Then
        txtBearerBonds.Visible = True
    Else
        txtBearerBonds.Visible = False
    End If
End Sub

Private Sub chkBullion_Click()
    If chkBullion.Value = Checked Then
        txtBullion.Visible = True
    Else
        txtBullion.Visible = False
    End If
End Sub

Private Sub chkCashOnHand_Click()
    If chkCashOnHand.Value = Checked Then
        txtCashOnHand.Visible = True
    Else
        txtCashOnHand.Visible = False
    End If
End Sub

Private Sub chkConst_Click()
    If chkConst.Value = Checked Then
        txtConst.Visible = True
    Else
        txtConst.Visible = False
    End If
End Sub

Private Sub chkContracts_Click()
    If chkContracts.Value = Checked Then
        txtDepContracts.Visible = True
    Else
        txtDepContracts.Visible = False
    End If
End Sub

Private Sub chkDebCom_Click()
    If chkDebCom.Value = Checked Then
        txtDebCmpy.Visible = True
    Else
        txtDebCmpy.Visible = False
    End If
End Sub

Private Sub chkDepCmpy_Click()
    If chkDepCmpy.Value = Checked Then
        txtDepCmpy.Visible = True
    Else
        txtDepCmpy.Visible = False
    End If
End Sub

Private Sub chkDepFam_Click()
    If chkDepFam.Value = Checked Then
        txtDepFam.Visible = True
    Else
        txtDepFam.Visible = False
    End If
End Sub

Private Sub chkDepFirms_Click()
    If chkDepFirms.Value = Checked Then
        txtDepFirm.Visible = True
    Else
        txtDepFirm.Visible = False
    End If
End Sub

Private Sub chkDepIndv_Click()
    If chkDepIndv.Value = Checked Then
        txtDepIndv.Visible = True
    Else
        txtDepIndv.Visible = False
    End If
End Sub

Private Sub chkGovtSecCen_Click()
    If chkGovtSecCen.Value = Checked Then
        txtGovtSecCen.Visible = True
    Else
        txtGovtSecCen.Visible = False
    End If
End Sub

Private Sub chkGovtSecState_Click()
    If chkGovtSecState.Value = Checked Then
        txtGovtSecSt.Visible = True
    Else
        txtGovtSecSt.Visible = False
    End If
End Sub

Private Sub chkJewellery_Click()
    If chkJewellery.Value = Checked Then
        txtJewellery.Visible = True
    Else
        txtJewellery.Visible = False
    End If
End Sub

Private Sub chkLeases_Click()
    If chkLeases.Value = Checked Then
        txtDepLeases.Visible = True
    Else
        txtDepLeases.Visible = False
    End If

End Sub

Private Sub chkLoanLocalAuth_Click()
    If chkLoanLocalAuth.Value = Checked Then
        txtLoanLocalAuth.Visible = True
    Else
        txtLoanLocalAuth.Visible = False
    End If
End Sub

Private Sub chkLoanSec_Click()
    If chkLoanSec.Value = Checked Then
        txtLoanSec.Visible = True
    Else
        txtLoanSec.Visible = False
    End If
End Sub

Private Sub chkMajorRepairs_Click()
    If chkMajorRepairs.Value = Checked Then
        txtMajRepair.Visible = True
    Else
        txtMajRepair.Visible = False
    End If
End Sub

Private Sub chkMortgageStat_Click()
    If chkMortgageStat.Value = Checked Then
        txtMortDet.Visible = True
    Else
        txtMortDet.Visible = False
    End If
End Sub

Private Sub chkNSC_Click()
    If chkNSC.Value = Checked Then
        txtNSC.Visible = True
    Else
        txtNSC.Visible = False
    End If
End Sub

Private Sub chkOrnaments_Click()
    If chkOrnaments.Value = Checked Then
        txtOrnaments.Visible = True
    Else
        txtOrnaments.Visible = False
    End If
End Sub

Private Sub chkPOCashCert_Click()
    If chkPOCashCert.Value = Checked Then
        txtPOCashCert.Visible = True
    Else
        txtPOCashCert.Visible = False
    End If
End Sub

Private Sub chkPOSBAC_Click()
    If chkPOSBAC.Value = Checked Then
        txtPOSBAC.Visible = True
    Else
        txtPOSBAC.Visible = False
    End If
End Sub

Private Sub chkPrizeBonds_Click()
    If chkPrizeBonds.Value = Checked Then
        txtPrizeBonds.Visible = True
    Else
        txtPrizeBonds.Visible = False
    End If
End Sub

Private Sub chkRConst_Click()
    If chkRConst.Value = Checked Then
        txtReconst.Visible = True
    Else
        txtReconst.Visible = False
    End If
End Sub

Private Sub chkRenovation_Click()
    If chkRenovation.Value = Checked Then
        txtRenovation.Visible = True
    Else
        txtRenovation.Visible = False
    End If
End Sub

Private Sub chkSBACBanks_Click()
    If chkSBACBanks.Value = Checked Then
        txtSBACBanks.Visible = True
    Else
        txtSBACBanks.Visible = False
    End If
End Sub

Private Sub chkShareJSCmpy_Click()
    If chkShareJSCmpy.Value = Checked Then
        txtShaJSCmpy.Visible = True
    Else
        txtShaJSCmpy.Visible = False
    End If
End Sub

Private Sub chkTrBill_Click()
    If chkTrBill.Value = Checked Then
        txtTRBill.Visible = True
    Else
        txtTRBill.Visible = False
    End If
End Sub

Private Sub cmbYear_GotFocus()
    year_Val
End Sub
Public Sub year_Val()
Dim yVal(30) As Integer
    yVal(0) = 1980
    yVal(1) = 1981
    yVal(2) = 1982
    yVal(3) = 1983
    yVal(4) = 1984
    yVal(5) = 1985
    yVal(6) = 1986
    yVal(7) = 1987
    yVal(8) = 1988
    yVal(9) = 1989
    yVal(10) = 1990
    yVal(11) = 1991
    yVal(12) = 1992
    yVal(13) = 1993
    yVal(14) = 1994
    yVal(15) = 1995
    yVal(16) = 1996
    yVal(17) = 1997
    yVal(18) = 1998
    yVal(19) = 1999
    yVal(20) = 2000
    yVal(21) = 2001
    yVal(22) = 2002
    yVal(23) = 2003
    yVal(24) = 2004
    yVal(25) = 2005
    yVal(26) = 2006
    yVal(27) = 2007
    yVal(28) = 2008
    yVal(29) = 2009
    yVal(30) = 2010


End Sub
Private Sub yearLVal()
Dim lySql As String, lgMsg As String
Set Vok = Nothing
lySql = "Select * from Inv_Land_Prop where year='" & Trim(cmbYear.Text) & "'"
Vok.Open lySql, cN, adOpenKeyset

If Vok.RecordCount <> 0 Then
lgMsg = MsgBox("Record already exists", vbYesNo, "Do you want to update the values")
    If lgMsg = vbYes Then
      Call Inv_Values(cmbYear.Text)
    ElseIf lgMsg = vbNo Then
        cmbYear.Text = ""
        cmbYear.SetFocus
    End If
Else
    Set Vok = Nothing
    Exit Sub
End If
Set Vok = Nothing
End Sub

Private Sub cmbYear_LostFocus()
If cmbYear.Text = "" Then
    MsgBox "Year not selected", vbInformation, "Invalid Entry"
    cmbYear.SetFocus
Else
    yearLVal
End If
End Sub

Private Sub cmdAdd_Click()
    Call cAdd(frmInvProperty)
    Call ClearValues(frmInvProperty)
    Set ilpRs = Nothing
lndSql = "Select * from Inv_Land_Prop"
bldSql = "Select * from Inv_Building_prop"
mSql = "select * from Inv_Move_Prop"

DataConnection
ilpRs.Open lndSql, cN, adOpenKeyset, adLockOptimistic
ihpRs.Open bldSql, cN, adOpenKeyset, adLockOptimistic
Rs.Open mSql, cN, adOpenKeyset, adLockOptimistic
    ilpRs.AddNew
    ihpRs.AddNew
    Rs.AddNew
    f = True
       sstabProp.Tab = 0
   ' txtStName.SetFocus
  '  mskEnqDate.Text = Date
End Sub

Private Sub cmdcancel_Click()
    Call cRefresh(frmInvProperty)
    Call ClearValues(frmInvProperty)
End Sub



Private Sub cmddel_Click()
    If Trim(cmbYear.Text) = "" Then

            cmdAdd.Enabled = False
        MsgBox "Invalid Entry", vbInformation + vbOKOnly, "Invalid Selection"
            cmdview.Enabled = True
            cmddel.Enabled = False
            cmdview.SetFocus
                Exit Sub
    End If
'dSql = "Delete from course_enquiry where Receipt_No='" & Trim(TxtRptno.Text) & "'"
 msgDel
        If dmsg = vbYes Then
               cN.Execute dSql
                cmdAdd.Enabled = True
        
        Else
            cmdsave.Enabled = False
            cmddel.Enabled = False
            cmdview.Enabled = True
           Exit Sub
        End If
        cmdsave.Enabled = False
        cmddel.Enabled = False
        cmdview.Enabled = True
        Call ClearValues(frmInvProperty)
        cmdAdd.SetFocus
       
End Sub

Private Sub cmdExit_Click()
    Unload Me
End Sub


Private Sub cmdRegister_Click()

End Sub

Private Sub cmdReport_Click()
If cmbYear.Text <> " " Then
With ItEnvironment
    If .ItConnection.State = 0 Then
        .ItConnection.Open
        .Investment_Grouping Trim(cmbYear.Text)
        InvestmentRpt.Show 1
    ElseIf .ItConnection.State <> 0 Then
        .ItConnection.Close
        .ItConnection.Open
        .Investment_Grouping Trim(cmbYear.Text)
        InvestmentRpt.Show 1
    End If
End With
Else
    Unload Me
    cQry = "Invest"
    frmInvQry.lblHead.Caption = "Year"
    iDt = False
    frmInvQry.Show
End If
End Sub

Private Sub cmdsave_Click()
Call cSave(frmInvProperty)
'    If f = True And Trim(txtStName.Text) = "" Then
'            cmdAdd.Enabled = True
'        MsgBox "Invalid Entry", vbInformation + vbOKOnly, "Enter Values"
'            cmdsave.Enabled = False
'            cmdAdd.SetFocus
'                Exit Sub
'    End If

    If f = False Then
            lndSql = "Select * from Inv_Land_Prop where year='" & cmbYear.Text & "'"
            bldSql = "Select * from Inv_Building_prop where year='" & cmbYear.Text & "'"
            mSql = "select * from Inv_Move_Prop where year='" & cmbYear.Text & "'"
            
            ilpRs.Open lndSql, cN, adOpenKeyset, adLockOptimistic
            ihpRs.Open bldSql, cN, adOpenKeyset, adLockOptimistic
            Rs.Open mSql, cN, adOpenKeyset, adLockOptimistic
                
            
            ilpRs("Agr_Land_stat") = IIf(chkLandType.Value = Checked, "Yes", "No")
            ilpRs("Date_Of_Acq") = mskDtAcq.Text
            ilpRs("Cost") = txtCostPurchased.Text
            ilpRs("Inv_Imp_Land_Cost") = txtImpAmt.Text
            ilpRs("Ab_Debt_Ac_Stat") = IIf(chkCDAcBook.Value = Checked, "Yes", "No")
            ilpRs("Mort_Stat") = IIf(chkMortgageStat.Value = Checked, "Y", "N")
            ilpRs("Mort_Det") = txtMortDet.Text
            ilpRs("Mort_Amt") = txtMortAmt.Text
            ilpRs("TotLandCost") = Val(txtTotLPCost.Text)
            
            'House Property
            
            
            ihpRs("Date_of_acq") = mskDTHouse.Text
            ihpRs("Pur_Cost") = txtPurHCost.Text
            ihpRs("add_const_cost") = txtConst.Text
            ihpRs("add_reconst_cost") = txtReconst.Text
            ihpRs("add_renovation_cost") = txtRenovation.Text
            ihpRs("add_alteration_cost") = txtAlteration.Text
            ihpRs("add_maj_repcost") = txtMajRepair.Text
            ihpRs("total_add_cost") = txtTotCost.Text
            ihpRs("cost_debt_stat") = IIf(chkCnotDebAC.Value = Checked, "Yes", "No")
            ihpRs("upto_inc_stat") = IIf(chkDebExpIncur.Value = Checked, "Yes", "No")
            ihpRs("mort_stat") = IIf(chkHMortgaged.Value = Checked, "Yes", "No")
            ihpRs("mort_amt") = txtMortHAmt.Text
            ihpRs("TotBldgCost") = Val(txtTotCost.Text)
            'movable property
            
            Rs("Govt_Sec_St_Amt") = txtGovtSecSt.Text
            Rs("Govt_Sec_Cen_Amt") = txtGovtSecCen.Text
            Rs("Loan_lcl_auth_amt") = txtLoanLocalAuth.Text
            Rs("po_cash_cert_amt") = txtPOCashCert.Text
            Rs("NSC_Amt") = txtNSC.Text
            Rs("Po_SB_AC_Amt") = txtPOSBAC.Text
            Rs("Tresury_Bill_Amt") = txtTRBill.Text
            Rs("Prize_Bond_Amt") = txtPrizeBonds.Text
            Rs("Bearer_Bond_Amt") = txtBearerBonds.Text
            Rs("Deb_Cmpy_Amt") = txtDebCmpy.Text
            Rs("SB_AC_Bank_Amt") = txtPOSBAC.Text
            Rs("Dep_Cmpy_Amt") = txtDebCmpy.Text
            Rs("Dep_Firms_Amt") = txtDepFirm.Text
            Rs("Dep_Fam_Amt") = txtDepFam.Text
            Rs("Dep_Indv_Amt") = txtDepIndv.Text
            Rs("Dep_Contract_Amt") = txtDepContracts.Text
            Rs("Dep_Lease_Amt") = txtDepLeases.Text
            Rs("Dep_Agencies_Amt") = txtDepAgencies.Text
            Rs("Joint_Stock_Samt") = txtShaJSCmpy.Text
            Rs("Advances_Amt") = txtAdvances.Text
            Rs("Loan_Sec_Amt") = txtLoanSec.Text
            Rs("Aggr_PTaxIns_Amt") = txtAggrPaidTax.Text
            Rs("Bullion_Amt") = txtBullion.Text
            Rs("Ornaments_Amt") = txtOrnaments.Text
            Rs("Jewellery_Amt") = txtJewellery.Text
            Rs("Cash_Onhand_Amt") = txtCashOnHand.Text
            Rs("Cash_Banklocker_Amt") = txtCashBankLocker.Text
            Rs("TotMoveCost") = Val(txtTotMov.Text)
            
        Else
            ilpRs("Year") = cmbYear.Text
            ilpRs("Agr_Land_stat") = IIf(chkLandType.Value = Checked, "Yes", "No")
            ilpRs("Date_Of_Acq") = mskDtAcq.Text
            ilpRs("Cost") = txtCostPurchased.Text
            ilpRs("Inv_Imp_Land_Cost") = txtImpAmt.Text
            ilpRs("Ab_Debt_Ac_Stat") = IIf(chkCDAcBook.Value = Checked, "Yes", "No")
            ilpRs("Mort_Stat") = IIf(chkMortgageStat.Value = Checked, "Y", "N")
            ilpRs("Mort_Det") = txtMortDet.Text
            ilpRs("Mort_Amt") = txtMortAmt.Text
            ilpRs("TotLandCost") = Val(txtTotLPCost.Text)
            
            'House Property
            
            ihpRs("Year") = cmbYear.Text
            ihpRs("Date_of_acq") = mskDTHouse.Text
            ihpRs("Pur_Cost") = txtPurHCost.Text
            ihpRs("add_const_cost") = txtConst.Text
            ihpRs("add_reconst_cost") = txtReconst.Text
            ihpRs("add_renovation_cost") = txtRenovation.Text
            ihpRs("add_alteration_cost") = txtAlteration.Text
            ihpRs("add_maj_repcost") = txtMajRepair.Text
            ihpRs("total_add_cost") = txtTotCost.Text
            ihpRs("cost_debt_stat") = IIf(chkCnotDebAC.Value = Checked, "Yes", "No")
            ihpRs("upto_inc_stat") = IIf(chkDebExpIncur.Value = Checked, "Yes", "No")
            ihpRs("mort_stat") = IIf(chkHMortgaged.Value = Checked, "Yes", "No")
            ihpRs("mort_amt") = txtMortHAmt.Text
            ihpRs("TotBldgCost") = Val(txtTotCost.Text)
            
            'movable property
            Rs("Year") = cmbYear.Text
            Rs("Govt_Sec_St_Amt") = txtGovtSecSt.Text
            Rs("Govt_Sec_Cen_Amt") = txtGovtSecCen.Text
            Rs("Loan_lcl_auth_amt") = txtLoanLocalAuth.Text
            Rs("po_cash_cert_amt") = txtPOCashCert.Text
            Rs("NSC_Amt") = txtNSC.Text
            Rs("Po_SB_AC_Amt") = txtPOSBAC.Text
            Rs("Tresury_Bill_Amt") = txtTRBill.Text
            Rs("Prize_Bond_Amt") = txtPrizeBonds.Text
            Rs("Bearer_Bond_Amt") = txtBearerBonds.Text
            Rs("Deb_Cmpy_Amt") = txtDebCmpy.Text
            Rs("SB_AC_Bank_Amt") = txtPOSBAC.Text
            Rs("Dep_Cmpy_Amt") = txtDebCmpy.Text
            Rs("Dep_Firms_Amt") = txtDepFirm.Text
            Rs("Dep_Fam_Amt") = txtDepFam.Text
            Rs("Dep_Indv_Amt") = txtDepIndv.Text
            Rs("Dep_Contract_Amt") = txtDepContracts.Text
            Rs("Dep_Lease_Amt") = txtDepLeases.Text
            Rs("Dep_Agencies_Amt") = txtDepAgencies.Text
            Rs("Joint_Stock_Samt") = txtShaJSCmpy.Text
            Rs("Advances_Amt") = txtAdvances.Text
            Rs("Loan_Sec_Amt") = txtLoanSec.Text
            Rs("Aggr_PTaxIns_Amt") = txtAggrPaidTax.Text
            Rs("Bullion_Amt") = txtBullion.Text
            Rs("Ornaments_Amt") = txtOrnaments.Text
            Rs("Jewellery_Amt") = txtJewellery.Text
            Rs("Cash_Onhand_Amt") = txtCashOnHand.Text
            Rs("Cash_Banklocker_Amt") = txtCashBankLocker.Text
            Rs("TotMoveCost") = Val(txtTotMov.Text)
    End If
Dim ss As String
ss = "Land Property"
    speConfirm (ss)
If msg = vbYes Then
    ilpRs.Update
    
Else
    ilpRs.CancelUpdate
End If
    
ss = "House Property"
    speConfirm (ss)

If msg = vbYes Then
    ihpRs.Update
    ihpRs.Update
Else
    ihpRs.CancelUpdate
End If
    
ss = "Movable Property"
    speConfirm (ss)

If msg = vbYes Then
    Rs.Update
    Rs.Update
Else
    Rs.CancelUpdate
End If
    
    Call cSave(frmInvProperty)
    If f = False Then Exit Sub
            
        
    
    
End Sub
Private Sub cmdview_Click()
Call cView(frmInvProperty)
    qTable = "Inv_Land_Prop"
    cngForm = "frmInvProperty"
    
    frmLov.Show
End Sub


Private Sub dtHouse_DateClick(ByVal DateClicked As Date)
    mskDTHouse.Text = dtHouse.Value
    dtHouse.Visible = False
    
End Sub

Private Sub Form_Load()
sstabProp.Tab = 0
DataConnection
nStr = "0123456789."
Call Main_Name("Investment Details")



End Sub





Private Sub monDt_DateClick(ByVal DateClicked As Date)
    mskDtAcq.Text = Format(monDt.Value, "dd-mm-yyyy")
    monDt.Visible = False
End Sub

Private Sub mskDtAcq_GotFocus()
    monDt.Visible = True
    monDt.Top = mskDtAcq.Top
    monDt.Left = mskDtAcq.Left
End Sub

Private Sub mskDTHouse_GotFocus()
    dtHouse.Visible = True
    dtHouse.Top = mskDTHouse.Top
    dtHouse.Left = mskDTHouse.Left
End Sub

Private Sub txtAdvances_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtAdvances_LostFocus()
    totMovCost
End Sub

Private Sub txtAggrPaidTax_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtAggrPaidTax_LostFocus()
    totMovCost
End Sub

Private Sub txtAlteration_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtAlteration_LostFocus()
   totImmCost
End Sub

Private Sub txtBearerBonds_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtBearerBonds_LostFocus()
    totMovCost
End Sub

Private Sub txtBullion_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtBullion_LostFocus()
    totMovCost
End Sub

Private Sub txtCashBankLocker_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtCashBankLocker_LostFocus()
    totMovCost
End Sub

Private Sub txtCashOnHand_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtCashOnHand_LostFocus()
    totMovCost
End Sub

Private Sub txtConst_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtConst_LostFocus()
   totImmCost
End Sub

Private Sub txtDepConracts_Change()

End Sub

Private Sub txtCostPurchased_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtCostPurchased_LostFocus()
    txtTotLPCost = Val(txtCostPurchased.Text) + Val(txtImpAmt.Text)
End Sub

Private Sub txtDebCmpy_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtDebCmpy_LostFocus()
    totMovCost
End Sub

Private Sub txtDepAgencies_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtDepAgencies_LostFocus()
    totMovCost
End Sub

Private Sub txtDepCmpy_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtDepCmpy_LostFocus()
    totMovCost
End Sub

Private Sub txtDepContracts_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtDepContracts_LostFocus()
    totMovCost
End Sub

Private Sub txtDepFam_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtDepFam_LostFocus()
    totMovCost
End Sub

Private Sub txtDepFirm_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtDepFirm_LostFocus()
    totMovCost
End Sub

Private Sub txtDepIndv_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtDepIndv_LostFocus()
    totMovCost
End Sub

Private Sub txtDepLeases_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtDepLeases_LostFocus()
    totMovCost
End Sub

Private Sub txtGovtSecCen_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtGovtSecCen_LostFocus()
    totMovCost
End Sub

Private Sub txtGovtSecSt_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtGovtSecSt_LostFocus()
    totMovCost
End Sub

Private Sub txtImpAmt_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtImpAmt_LostFocus()
    txtTotLPCost = Val(txtCostPurchased.Text) + Val(txtImpAmt.Text)
End Sub

Private Sub txtJewellery_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtJewellery_LostFocus()
    totMovCost
End Sub

Private Sub txtLoanLocalAuth_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtLoanLocalAuth_LostFocus()
    totMovCost
End Sub

Private Sub txtLoanSec_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtLoanSec_LostFocus()
    totMovCost
End Sub

Private Sub txtMajRepair_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtMajRepair_LostFocus()
   totImmCost
End Sub

Private Sub txtMortAmt_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtMortHAmt_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtMovCost2_Change()

End Sub

Private Sub txtNSC_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtNSC_LostFocus()
    totMovCost
End Sub

Private Sub txtOrnaments_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtOrnaments_LostFocus()
    totMovCost
End Sub

Private Sub txtPOCashCert_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtPOCashCert_LostFocus()
    totMovCost
End Sub

Private Sub txtPOSBAC_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtPOSBAC_LostFocus()
    totMovCost
End Sub

Private Sub txtPrizeBonds_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtPrizeBonds_LostFocus()
    totMovCost
End Sub

Private Sub txtPurHCost_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtPurHCost_LostFocus()
    totImmCost
End Sub

Private Sub txtReconst_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtReconst_LostFocus()
   totImmCost
End Sub

Private Sub txtRenovation_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtRenovation_LostFocus()
   totImmCost
End Sub

Private Sub txtSBACBanks_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtSBACBanks_LostFocus()
    totMovCost
End Sub

Private Sub txtShaJSCmpy_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtShaJSCmpy_LostFocus()
    totMovCost
End Sub

Private Sub txtTotCost_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtTotLPCost_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtTRBill_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Public Sub totImmCost()
totImvCost = Val(txtPurHCost.Text) + Val(txtConst.Text) + _
Val(txtReconst.Text) + Val(txtRenovation.Text) + _
Val(txtAlteration.Text) + Val(txtMajRepair.Text)
txtTotCost.Text = totImvCost

End Sub

Public Sub totMovCost()
totMvCost = Val(txtGovtSecSt.Text) + Val(txtGovtSecCen.Text) + _
Val(txtLoanLocalAuth.Text) + Val(txtPOCashCert.Text) + _
Val(txtNSC.Text) + Val(txtPOSBAC.Text) + Val(txtTRBill.Text) _
+ Val(txtPrizeBonds.Text) + Val(txtBearerBonds.Text) + Val(txtDebCmpy.Text) _
 + Val(txtSBACBanks.Text) + Val(txtDepCmpy.Text) + Val(txtDepFirm.Text) + _
Val(txtDepFam.Text) + Val(txtDepIndv.Text) + Val(txtDepContracts.Text) + _
Val(txtDepLeases.Text) + Val(txtDepAgencies.Text) + Val(txtShaJSCmpy.Text) + _
Val(txtAdvances.Text) + Val(txtLoanSec.Text) + Val(txtAggrPaidTax.Text) + _
Val(txtBullion.Text) + Val(txtOrnaments.Text) + Val(txtJewellery.Text) + _
Val(txtCashOnHand.Text) + Val(txtCashBankLocker.Text)
txtTotMov.Text = totMvCost
txtTotMov2.Text = totMvCost
End Sub

Private Sub txtTRBill_LostFocus()
    totMovCost
End Sub
