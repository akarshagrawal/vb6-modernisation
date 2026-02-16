VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmExpenditure 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Expenditure Details"
   ClientHeight    =   5655
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   8970
   Icon            =   "frmExpenditure.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   5655
   ScaleWidth      =   8970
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
      Height          =   465
      Left            =   7680
      Picture         =   "frmExpenditure.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   149
      Top             =   5160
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
      Left            =   5160
      TabIndex        =   143
      Top             =   5190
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
      Left            =   3960
      TabIndex        =   142
      Top             =   5190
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
      Left            =   2760
      TabIndex        =   141
      Top             =   5190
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
      Left            =   1560
      TabIndex        =   140
      Top             =   5190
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
      Left            =   6360
      TabIndex        =   139
      Top             =   5190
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
      Left            =   360
      TabIndex        =   138
      Top             =   5160
      Width           =   1000
   End
   Begin VB.PictureBox DateTime1 
      Height          =   585
      Left            =   6240
      ScaleHeight     =   525
      ScaleWidth      =   1590
      TabIndex        =   0
      Top             =   -720
      Width           =   1650
   End
   Begin TabDlg.SSTab ssTabExpenditure 
      Height          =   5055
      Left            =   0
      TabIndex        =   62
      Top             =   0
      Width           =   9015
      _ExtentX        =   15901
      _ExtentY        =   8916
      _Version        =   393216
      Tabs            =   4
      TabsPerRow      =   4
      TabHeight       =   520
      TabCaption(0)   =   " Office Expenses"
      TabPicture(0)   =   "frmExpenditure.frx":0884
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Shape2"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Shape7"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label5"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "lblRent"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label6"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label1"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Label8"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Label9"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Label11"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Label12"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Label21"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "Label22"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Label23"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "Label24"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "Label32"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "Label37"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "Label38"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "Label39"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "Label3"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "Label25"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "txtTotoExp"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "Label50"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "txtRent"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "txtElectricity"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "txtPhone"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "chkRent"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "chkElectricity"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).Control(27)=   "chkPhone"
      Tab(0).Control(27).Enabled=   0   'False
      Tab(0).Control(28)=   "chkPostage"
      Tab(0).Control(28).Enabled=   0   'False
      Tab(0).Control(29)=   "chkStationary"
      Tab(0).Control(29).Enabled=   0   'False
      Tab(0).Control(30)=   "chkXerox"
      Tab(0).Control(30).Enabled=   0   'False
      Tab(0).Control(31)=   "chkPurLawBooks"
      Tab(0).Control(31).Enabled=   0   'False
      Tab(0).Control(32)=   "chkSubBarAssn"
      Tab(0).Control(32).Enabled=   0   'False
      Tab(0).Control(33)=   "chkSubWelAssn"
      Tab(0).Control(33).Enabled=   0   'False
      Tab(0).Control(34)=   "chkPerJournals"
      Tab(0).Control(34).Enabled=   0   'False
      Tab(0).Control(35)=   "chkTravelling"
      Tab(0).Control(35).Enabled=   0   'False
      Tab(0).Control(36)=   "chkATravelling"
      Tab(0).Control(36).Enabled=   0   'False
      Tab(0).Control(37)=   "chkEntertainment"
      Tab(0).Control(37).Enabled=   0   'False
      Tab(0).Control(38)=   "chkGifts"
      Tab(0).Control(38).Enabled=   0   'False
      Tab(0).Control(39)=   "chkProfTax"
      Tab(0).Control(39).Enabled=   0   'False
      Tab(0).Control(40)=   "txtPostage"
      Tab(0).Control(40).Enabled=   0   'False
      Tab(0).Control(41)=   "txtStationery"
      Tab(0).Control(41).Enabled=   0   'False
      Tab(0).Control(42)=   "txtXerox"
      Tab(0).Control(42).Enabled=   0   'False
      Tab(0).Control(43)=   "txtPurLawBooks"
      Tab(0).Control(43).Enabled=   0   'False
      Tab(0).Control(44)=   "txtSubBarAssn"
      Tab(0).Control(44).Enabled=   0   'False
      Tab(0).Control(45)=   "txtSubWelAssn"
      Tab(0).Control(45).Enabled=   0   'False
      Tab(0).Control(46)=   "txtPerJournals"
      Tab(0).Control(46).Enabled=   0   'False
      Tab(0).Control(47)=   "txtTravelling"
      Tab(0).Control(47).Enabled=   0   'False
      Tab(0).Control(48)=   "txtATravelling"
      Tab(0).Control(48).Enabled=   0   'False
      Tab(0).Control(49)=   "txtEntertainment"
      Tab(0).Control(49).Enabled=   0   'False
      Tab(0).Control(50)=   "txtProfTax"
      Tab(0).Control(50).Enabled=   0   'False
      Tab(0).Control(51)=   "txtIntPaid"
      Tab(0).Control(51).Enabled=   0   'False
      Tab(0).Control(52)=   "txtGifts"
      Tab(0).Control(52).Enabled=   0   'False
      Tab(0).Control(53)=   "chkIntPaid"
      Tab(0).Control(53).Enabled=   0   'False
      Tab(0).Control(54)=   "cmbYear"
      Tab(0).Control(54).Enabled=   0   'False
      Tab(0).ControlCount=   55
      TabCaption(1)   =   "Salaries"
      TabPicture(1)   =   "frmExpenditure.frx":08A0
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Shape3"
      Tab(1).Control(1)=   "Label10"
      Tab(1).Control(2)=   "Label36"
      Tab(1).Control(3)=   "Label40"
      Tab(1).Control(4)=   "Label41"
      Tab(1).Control(5)=   "Label42"
      Tab(1).Control(6)=   "Label43"
      Tab(1).Control(7)=   "Label44"
      Tab(1).Control(8)=   "Label45"
      Tab(1).Control(9)=   "Label46"
      Tab(1).Control(10)=   "Label47"
      Tab(1).Control(11)=   "Label48"
      Tab(1).Control(12)=   "txtAssistants"
      Tab(1).Control(13)=   "txtPaPsRec"
      Tab(1).Control(14)=   "txtManager"
      Tab(1).Control(15)=   "txtAccountant"
      Tab(1).Control(16)=   "txtCompProgrammer"
      Tab(1).Control(17)=   "txtClerks"
      Tab(1).Control(18)=   "chkPaPsRe"
      Tab(1).Control(19)=   "chkManager"
      Tab(1).Control(20)=   "chkClerks"
      Tab(1).Control(21)=   "chkCompProgrammer"
      Tab(1).Control(22)=   "chkAccountant"
      Tab(1).Control(23)=   "chkAssistants"
      Tab(1).Control(24)=   "txtAttendents"
      Tab(1).Control(25)=   "txtCarDriver"
      Tab(1).Control(26)=   "txtWatchWard"
      Tab(1).Control(27)=   "chkAttendants"
      Tab(1).Control(28)=   "chkCarDriver"
      Tab(1).Control(29)=   "chkWatchWard"
      Tab(1).Control(30)=   "txtTotalSal"
      Tab(1).ControlCount=   31
      TabCaption(2)   =   "Depreciation"
      TabPicture(2)   =   "frmExpenditure.frx":08BC
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Shape4"
      Tab(2).Control(1)=   "Label20"
      Tab(2).Control(2)=   "Label19"
      Tab(2).Control(3)=   "Label18"
      Tab(2).Control(4)=   "Label17"
      Tab(2).Control(5)=   "Label16"
      Tab(2).Control(6)=   "Label15"
      Tab(2).Control(7)=   "Label14"
      Tab(2).Control(8)=   "Label13"
      Tab(2).Control(9)=   "Label2"
      Tab(2).Control(10)=   "Label49"
      Tab(2).Control(11)=   "txtOpt3Amt"
      Tab(2).Control(12)=   "txtOpt2Amt"
      Tab(2).Control(13)=   "txtOpt1Amt"
      Tab(2).Control(14)=   "txtAirCondition"
      Tab(2).Control(15)=   "txtElectrical"
      Tab(2).Control(16)=   "txtFurniture"
      Tab(2).Control(17)=   "txtMotorCycle"
      Tab(2).Control(18)=   "txtMotorCar"
      Tab(2).Control(19)=   "ChkMotorCar"
      Tab(2).Control(20)=   "chkMotorCycle"
      Tab(2).Control(21)=   "chkFurniture"
      Tab(2).Control(22)=   "chkElectrical"
      Tab(2).Control(23)=   "chkAirCondition"
      Tab(2).Control(24)=   "chkOpt1"
      Tab(2).Control(25)=   "chkOpt2"
      Tab(2).Control(26)=   "chkOpt3"
      Tab(2).Control(27)=   "txtTotalDep"
      Tab(2).Control(28)=   "txtOptName1"
      Tab(2).Control(29)=   "txtOptName2"
      Tab(2).Control(30)=   "txtOptName3"
      Tab(2).ControlCount=   31
      TabCaption(3)   =   "Other Expences"
      TabPicture(3)   =   "frmExpenditure.frx":08D8
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "Shape5"
      Tab(3).Control(1)=   "Label26"
      Tab(3).Control(2)=   "Label27"
      Tab(3).Control(3)=   "Label28"
      Tab(3).Control(4)=   "Label29"
      Tab(3).Control(5)=   "Label30"
      Tab(3).Control(6)=   "Label31"
      Tab(3).Control(7)=   "Label33"
      Tab(3).Control(8)=   "Label34"
      Tab(3).Control(9)=   "Label35"
      Tab(3).Control(10)=   "Label7"
      Tab(3).Control(11)=   "Label4"
      Tab(3).Control(12)=   "chkMunicipalTax"
      Tab(3).Control(13)=   "chkAdvIT"
      Tab(3).Control(14)=   "chkCarMaint"
      Tab(3).Control(15)=   "chkRepayLoan"
      Tab(3).Control(16)=   "chkLIPremium"
      Tab(3).Control(17)=   "chkDonation"
      Tab(3).Control(18)=   "chkEduDep"
      Tab(3).Control(19)=   "chkMedExp"
      Tab(3).Control(20)=   "txtMedExp"
      Tab(3).Control(21)=   "txtEduDep"
      Tab(3).Control(22)=   "txtDonation"
      Tab(3).Control(23)=   "txtLIPremium"
      Tab(3).Control(24)=   "txtRepayLoan"
      Tab(3).Control(25)=   "txtCarMaint"
      Tab(3).Control(26)=   "txtAdvIT"
      Tab(3).Control(27)=   "txtMuncipalTax"
      Tab(3).Control(28)=   "txtTotOther"
      Tab(3).ControlCount=   29
      Begin VB.TextBox txtOptName3 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -73320
         MaxLength       =   25
         TabIndex        =   70
         Text            =   " "
         ToolTipText     =   " "
         Top             =   4080
         Visible         =   0   'False
         Width           =   2040
      End
      Begin VB.TextBox txtOptName2 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -73320
         MaxLength       =   25
         TabIndex        =   67
         Text            =   " "
         ToolTipText     =   " "
         Top             =   3600
         Visible         =   0   'False
         Width           =   2040
      End
      Begin VB.TextBox txtOptName1 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -73320
         MaxLength       =   25
         TabIndex        =   64
         Text            =   " "
         ToolTipText     =   " "
         Top             =   3120
         Visible         =   0   'False
         Width           =   2040
      End
      Begin VB.ComboBox cmbYear 
         Appearance      =   0  'Flat
         BackColor       =   &H80000014&
         Height          =   315
         ItemData        =   "frmExpenditure.frx":08F4
         Left            =   1080
         List            =   "frmExpenditure.frx":08FE
         TabIndex        =   1
         Text            =   " "
         Top             =   480
         Width           =   1335
      End
      Begin VB.TextBox txtTotalDep 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   -67200
         MaxLength       =   25
         TabIndex        =   112
         Text            =   " "
         ToolTipText     =   " "
         Top             =   4200
         Width           =   1080
      End
      Begin VB.CheckBox chkOpt3 
         BackColor       =   &H80000018&
         Caption         =   "Option - 3"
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
         TabIndex        =   69
         ToolTipText     =   " "
         Top             =   4140
         Width           =   2055
      End
      Begin VB.CheckBox chkOpt2 
         BackColor       =   &H80000018&
         Caption         =   "Option - 2"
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
         TabIndex        =   66
         ToolTipText     =   " "
         Top             =   3660
         Width           =   2055
      End
      Begin VB.CheckBox chkOpt1 
         BackColor       =   &H80000018&
         Caption         =   "Option - 1"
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
         ToolTipText     =   " "
         Top             =   3180
         Width           =   2055
      End
      Begin VB.CheckBox chkAirCondition 
         BackColor       =   &H80000018&
         Caption         =   "Air - Conditioners"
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
         TabIndex        =   60
         ToolTipText     =   "Air-Condition Cost"
         Top             =   2640
         Width           =   2055
      End
      Begin VB.CheckBox chkElectrical 
         BackColor       =   &H80000018&
         Caption         =   "Electrical Fittings"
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
         TabIndex        =   58
         ToolTipText     =   "Electrical Fittings Cost"
         Top             =   2220
         Width           =   2535
      End
      Begin VB.CheckBox chkFurniture 
         BackColor       =   &H80000018&
         Caption         =   "Furniture and Fittings"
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
         TabIndex        =   56
         ToolTipText     =   "Furniture & Fittings Cost"
         Top             =   1680
         Width           =   2655
      End
      Begin VB.CheckBox chkMotorCycle 
         BackColor       =   &H80000018&
         Caption         =   "Motor Cycle"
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
         TabIndex        =   54
         ToolTipText     =   "Motor Cycle Cost"
         Top             =   1260
         Width           =   2295
      End
      Begin VB.CheckBox ChkMotorCar 
         BackColor       =   &H80000018&
         Caption         =   "Motor Car"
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
         TabIndex        =   52
         ToolTipText     =   " "
         Top             =   780
         Width           =   2295
      End
      Begin VB.TextBox txtMotorCar 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70320
         MaxLength       =   25
         TabIndex        =   53
         Text            =   " "
         ToolTipText     =   "Motor Car Cost"
         Top             =   720
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtMotorCycle 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70320
         MaxLength       =   25
         TabIndex        =   55
         Text            =   " "
         ToolTipText     =   "Cost Purchased"
         Top             =   1200
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtFurniture 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70320
         MaxLength       =   25
         TabIndex        =   57
         Text            =   " "
         ToolTipText     =   "Cost Purchased"
         Top             =   1680
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtElectrical 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70320
         MaxLength       =   25
         TabIndex        =   59
         Text            =   " "
         ToolTipText     =   "Cost Purchased"
         Top             =   2160
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtAirCondition 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70320
         MaxLength       =   25
         TabIndex        =   61
         Text            =   " "
         ToolTipText     =   "Cost Purchased"
         Top             =   2640
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtOpt1Amt 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70320
         MaxLength       =   25
         TabIndex        =   65
         Text            =   " "
         ToolTipText     =   " "
         Top             =   3120
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtOpt2Amt 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70320
         MaxLength       =   25
         TabIndex        =   68
         Text            =   " "
         ToolTipText     =   " "
         Top             =   3600
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtOpt3Amt 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70320
         MaxLength       =   25
         TabIndex        =   71
         Text            =   " "
         ToolTipText     =   " "
         Top             =   4080
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtTotalSal 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   -67560
         MaxLength       =   25
         TabIndex        =   103
         Text            =   " "
         ToolTipText     =   "Cost Purchased"
         Top             =   4500
         Width           =   1200
      End
      Begin VB.CheckBox chkWatchWard 
         BackColor       =   &H80000018&
         Caption         =   "Watch and Ward"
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
         TabIndex        =   50
         ToolTipText     =   " Watch & Ward Salaries"
         Top             =   4440
         Width           =   2055
      End
      Begin VB.CheckBox chkCarDriver 
         BackColor       =   &H80000018&
         Caption         =   "Car Driver(s) / Chauffers"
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
         TabIndex        =   48
         ToolTipText     =   " Car Driver & Chauffers Salaries"
         Top             =   3960
         Width           =   2295
      End
      Begin VB.CheckBox chkAttendants 
         BackColor       =   &H80000018&
         Caption         =   "Attendant(s) - Peons"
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
         TabIndex        =   46
         ToolTipText     =   " Attendants & Peons Salaries"
         Top             =   3480
         Width           =   2055
      End
      Begin VB.TextBox txtWatchWard 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70680
         MaxLength       =   25
         TabIndex        =   51
         Text            =   " "
         ToolTipText     =   " Watch & Ward Salaries"
         Top             =   4440
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtCarDriver 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70680
         MaxLength       =   25
         TabIndex        =   49
         Text            =   " "
         ToolTipText     =   " Car Driver & Chauffers Salaries"
         Top             =   3960
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtAttendents 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70680
         MaxLength       =   25
         TabIndex        =   47
         Text            =   " "
         ToolTipText     =   " Attendants & Peons Salaries"
         Top             =   3480
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.CheckBox chkAssistants 
         BackColor       =   &H80000018&
         Caption         =   "Assistant(s)"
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
         TabIndex        =   44
         ToolTipText     =   " Assistants Salaries"
         Top             =   3060
         Width           =   2055
      End
      Begin VB.CheckBox chkIntPaid 
         BackColor       =   &H80000018&
         Caption         =   "Interest Paid"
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
         Left            =   4680
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   32
         ToolTipText     =   " Interest Paid Amount"
         Top             =   4080
         Width           =   1815
      End
      Begin VB.TextBox txtGifts 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   7440
         MaxLength       =   25
         TabIndex        =   29
         Text            =   " "
         ToolTipText     =   "Employees Gifts Expenses"
         Top             =   3060
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtIntPaid 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   7440
         MaxLength       =   25
         TabIndex        =   33
         Text            =   " "
         ToolTipText     =   " Interest Paid Amount"
         Top             =   4080
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtProfTax 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   7440
         MaxLength       =   25
         TabIndex        =   31
         Text            =   " "
         ToolTipText     =   " Professional Tax "
         Top             =   3555
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtEntertainment 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   7440
         MaxLength       =   25
         TabIndex        =   27
         Text            =   " "
         ToolTipText     =   "Entertainment Expenses"
         Top             =   2640
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtATravelling 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   7440
         MaxLength       =   25
         TabIndex        =   25
         Text            =   " "
         ToolTipText     =   " Abroad Travelling Expenses"
         Top             =   2175
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtTravelling 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   7440
         MaxLength       =   25
         TabIndex        =   23
         Text            =   " "
         ToolTipText     =   "Travelling Expenses"
         Top             =   1740
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtPerJournals 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   7440
         MaxLength       =   25
         TabIndex        =   21
         Text            =   " "
         ToolTipText     =   " Periodical / Journals Expenses"
         Top             =   1320
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtSubWelAssn 
         Appearance      =   0  'Flat
         Height          =   255
         Left            =   7440
         MaxLength       =   25
         TabIndex        =   19
         Text            =   " "
         ToolTipText     =   "Welfare Association Subscription Charges"
         Top             =   820
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtSubBarAssn 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3120
         MaxLength       =   25
         TabIndex        =   17
         ToolTipText     =   "Bar Association Subscription Charges"
         Top             =   3915
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtPurLawBooks 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3120
         MaxLength       =   25
         TabIndex        =   15
         Text            =   " "
         ToolTipText     =   "Law Books Cost"
         Top             =   3480
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtXerox 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3120
         MaxLength       =   25
         TabIndex        =   13
         Text            =   " "
         ToolTipText     =   "Xerox Expenses"
         Top             =   3045
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtStationery 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3120
         MaxLength       =   25
         TabIndex        =   11
         Text            =   " "
         ToolTipText     =   "Stationery Charges"
         Top             =   2595
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtPostage 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3120
         MaxLength       =   25
         TabIndex        =   9
         Text            =   " "
         ToolTipText     =   "Cost of Improvements & Additions from the date of purchase"
         Top             =   2160
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.CheckBox chkProfTax 
         BackColor       =   &H80000018&
         Caption         =   "Profession Tax"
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
         Left            =   4680
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   30
         ToolTipText     =   " Professional Tax "
         Top             =   3555
         Width           =   1935
      End
      Begin VB.CheckBox chkGifts 
         BackColor       =   &H80000018&
         Caption         =   "Gifts to emplyees"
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
         Left            =   4680
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   28
         ToolTipText     =   "Employees Gifts Expenses"
         Top             =   3060
         Width           =   1815
      End
      Begin VB.CheckBox chkEntertainment 
         BackColor       =   &H80000018&
         Caption         =   "Entertainment"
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
         Left            =   4680
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   26
         ToolTipText     =   "Entertainment Expenses"
         Top             =   2640
         Width           =   1815
      End
      Begin VB.CheckBox chkATravelling 
         BackColor       =   &H80000018&
         Caption         =   "Travelling (Abroad)"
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
         Left            =   4680
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   24
         ToolTipText     =   " Abroad Travelling Expenses"
         Top             =   2175
         Width           =   1815
      End
      Begin VB.CheckBox chkTravelling 
         BackColor       =   &H80000018&
         Caption         =   "Travelling"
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
         Left            =   4680
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   22
         ToolTipText     =   "Travelling Expenses"
         Top             =   1740
         Width           =   1815
      End
      Begin VB.CheckBox chkPerJournals 
         BackColor       =   &H80000018&
         Caption         =   "Periodical / Journals"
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
         Left            =   4680
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   20
         ToolTipText     =   " Periodical / Journals Expenses"
         Top             =   1320
         Width           =   1935
      End
      Begin VB.CheckBox chkSubWelAssn 
         BackColor       =   &H80000018&
         Caption         =   "Subscription to Welfare Association"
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
         Left            =   4680
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   18
         ToolTipText     =   "Welfare Association Subscription Charges"
         Top             =   820
         Width           =   2295
      End
      Begin VB.CheckBox chkSubBarAssn 
         BackColor       =   &H80000018&
         Caption         =   "Subscription to Bar Association"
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
         Left            =   240
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   16
         ToolTipText     =   "Bar Association Subscription Charges"
         Top             =   3915
         Width           =   2415
      End
      Begin VB.CheckBox chkPurLawBooks 
         BackColor       =   &H80000018&
         Caption         =   "Purchase of Law Books"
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
         Left            =   240
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   14
         ToolTipText     =   "Law Books Cost"
         Top             =   3480
         Width           =   2295
      End
      Begin VB.CheckBox chkXerox 
         BackColor       =   &H80000018&
         Caption         =   "Xerox Copies"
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
         Left            =   240
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   12
         ToolTipText     =   "Xerox Expenses"
         Top             =   3045
         Width           =   2055
      End
      Begin VB.CheckBox chkStationary 
         BackColor       =   &H80000018&
         Caption         =   "Stationary"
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
         Left            =   240
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   10
         ToolTipText     =   "Stationery Charges"
         Top             =   2595
         Width           =   2055
      End
      Begin VB.CheckBox chkPostage 
         BackColor       =   &H80000018&
         Caption         =   "Postage and Telegram"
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
         Left            =   240
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   8
         ToolTipText     =   " "
         Top             =   2160
         Width           =   2295
      End
      Begin VB.CheckBox chkPhone 
         BackColor       =   &H80000018&
         Caption         =   "Telephone"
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
         Left            =   240
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   6
         ToolTipText     =   "Telephone Bill"
         Top             =   1725
         Width           =   2055
      End
      Begin VB.CheckBox chkElectricity 
         BackColor       =   &H80000018&
         Caption         =   "Electricity"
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
         Left            =   240
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   4
         ToolTipText     =   "Electricity Charges"
         Top             =   1275
         Width           =   2055
      End
      Begin VB.CheckBox chkRent 
         BackColor       =   &H80000018&
         Caption         =   "Office Rent"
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
         Left            =   240
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   2
         ToolTipText     =   " Office Rent"
         Top             =   820
         Width           =   2055
      End
      Begin VB.TextBox txtTotOther 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         Height          =   285
         Left            =   -67320
         MaxLength       =   25
         TabIndex        =   89
         Text            =   " "
         ToolTipText     =   "Cost Purchased"
         Top             =   4320
         Width           =   1200
      End
      Begin VB.TextBox txtMuncipalTax 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   87
         Text            =   " "
         ToolTipText     =   "Muncipal Tax"
         Top             =   4320
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtAdvIT 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   85
         Text            =   " "
         ToolTipText     =   " Income Tax Advances"
         Top             =   3840
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtCarMaint 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   83
         Text            =   " "
         ToolTipText     =   " Motor Car Maintainance "
         Top             =   3000
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtRepayLoan 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   81
         Text            =   " "
         ToolTipText     =   " Repayments"
         Top             =   2520
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtLIPremium 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   79
         Text            =   " "
         ToolTipText     =   " Life Insurance Premium"
         Top             =   2040
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtDonation 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   77
         Text            =   " "
         ToolTipText     =   " Donations"
         Top             =   1560
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtEduDep 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   75
         Text            =   " "
         ToolTipText     =   "Dependants education expenses"
         Top             =   1080
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtMedExp 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70560
         MaxLength       =   25
         TabIndex        =   73
         Text            =   " "
         ToolTipText     =   " Medical Expenses"
         Top             =   600
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.CheckBox chkMedExp 
         BackColor       =   &H80000018&
         Caption         =   "Medical Expenses"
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
         TabIndex        =   72
         ToolTipText     =   " Medical Expenses"
         Top             =   600
         Width           =   2415
      End
      Begin VB.CheckBox chkEduDep 
         BackColor       =   &H80000018&
         Caption         =   "Education of dependant"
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
         TabIndex        =   74
         ToolTipText     =   "Dependants education expenses"
         Top             =   1080
         Width           =   2295
      End
      Begin VB.CheckBox chkDonation 
         BackColor       =   &H80000018&
         Caption         =   "Donation"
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
         TabIndex        =   76
         ToolTipText     =   " Donations"
         Top             =   1560
         Width           =   2295
      End
      Begin VB.CheckBox chkLIPremium 
         BackColor       =   &H80000018&
         Caption         =   "Life Insurance Premium"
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
         TabIndex        =   78
         ToolTipText     =   " Life Insurance Premium"
         Top             =   2040
         Width           =   2415
      End
      Begin VB.CheckBox chkRepayLoan 
         BackColor       =   &H80000018&
         Caption         =   "Repayment of having loan"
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
         TabIndex        =   80
         ToolTipText     =   " Repayments"
         Top             =   2520
         Width           =   2895
      End
      Begin VB.CheckBox chkCarMaint 
         BackColor       =   &H80000018&
         Caption         =   "Motor Car Maintainanace"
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
         TabIndex        =   82
         ToolTipText     =   " Motor Car Maintainance "
         Top             =   3000
         Width           =   2415
      End
      Begin VB.CheckBox chkAdvIT 
         BackColor       =   &H80000018&
         Caption         =   "Income Tax (Advance)"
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
         TabIndex        =   84
         ToolTipText     =   " Income Tax Advances"
         Top             =   3720
         Width           =   2295
      End
      Begin VB.CheckBox chkMunicipalTax 
         BackColor       =   &H80000018&
         Caption         =   "Municipal Tax"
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
         TabIndex        =   86
         ToolTipText     =   "Muncipal Tax"
         Top             =   4200
         Width           =   2295
      End
      Begin VB.CheckBox chkAccountant 
         BackColor       =   &H80000018&
         Caption         =   "Accountant"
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
         TabIndex        =   38
         ToolTipText     =   " Accountant Salary"
         Top             =   1620
         Width           =   2055
      End
      Begin VB.CheckBox chkCompProgrammer 
         BackColor       =   &H80000018&
         Caption         =   "Computer Programmer"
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
         TabIndex        =   40
         ToolTipText     =   " Computer Programmer Salary"
         Top             =   2100
         Width           =   2295
      End
      Begin VB.CheckBox chkClerks 
         BackColor       =   &H80000018&
         Caption         =   "Clerk(s) / Typist(s)"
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
         TabIndex        =   42
         ToolTipText     =   " Clerks & Typist Salaries"
         Top             =   2580
         Width           =   2055
      End
      Begin VB.CheckBox chkManager 
         BackColor       =   &H80000018&
         Caption         =   "Manager"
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
         TabIndex        =   36
         ToolTipText     =   " Manager Salary"
         Top             =   1140
         Width           =   2055
      End
      Begin VB.CheckBox chkPaPsRe 
         BackColor       =   &H80000018&
         Caption         =   "PAs / PSs / Receptionist"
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
         TabIndex        =   34
         ToolTipText     =   "PA / PS /Receptionist Salaries"
         Top             =   660
         Width           =   2415
      End
      Begin VB.TextBox txtPhone 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3120
         MaxLength       =   25
         TabIndex        =   7
         Text            =   " "
         ToolTipText     =   "Telephone Bill"
         Top             =   1725
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtElectricity 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3120
         MaxLength       =   25
         TabIndex        =   5
         Text            =   " "
         ToolTipText     =   "Electricity Charges"
         Top             =   1275
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtRent 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   3120
         MaxLength       =   25
         TabIndex        =   3
         Text            =   " "
         ToolTipText     =   " Office Rent"
         Top             =   820
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtClerks 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70680
         MaxLength       =   25
         TabIndex        =   43
         Text            =   " "
         ToolTipText     =   " Clerks & Typist Salaries"
         Top             =   2580
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtCompProgrammer 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70680
         MaxLength       =   25
         TabIndex        =   41
         Text            =   " "
         ToolTipText     =   " Computer Programmer Salary"
         Top             =   2100
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtAccountant 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70680
         MaxLength       =   25
         TabIndex        =   39
         Text            =   " "
         ToolTipText     =   " Accountant Salary"
         Top             =   1620
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtManager 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70680
         MaxLength       =   25
         TabIndex        =   37
         Text            =   " "
         ToolTipText     =   " Manager Salary"
         Top             =   1140
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtPaPsRec 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70680
         MaxLength       =   25
         TabIndex        =   35
         Text            =   " "
         ToolTipText     =   "PA / PS /Receptionist Salaries"
         Top             =   720
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtAssistants 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -70680
         MaxLength       =   25
         TabIndex        =   45
         Text            =   " "
         ToolTipText     =   " Assistants Salaries"
         Top             =   3060
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.Label Label50 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2640
         TabIndex        =   148
         Top             =   4560
         Width           =   180
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -67680
         TabIndex        =   147
         Top             =   4320
         Width           =   180
      End
      Begin VB.Label txtTotoExp 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         Caption         =   " "
         ForeColor       =   &H80000008&
         Height          =   225
         Left            =   3120
         TabIndex        =   146
         Top             =   4560
         Width           =   1155
      End
      Begin VB.Label Label25 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Year"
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
         TabIndex        =   145
         Top             =   480
         Width           =   375
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total Expences"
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
         Left            =   1200
         TabIndex        =   144
         Top             =   4560
         Width           =   1185
      End
      Begin VB.Label Label49 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -67560
         TabIndex        =   137
         Top             =   4200
         Width           =   180
      End
      Begin VB.Label Label48 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -67920
         TabIndex        =   136
         Top             =   4500
         Width           =   180
      End
      Begin VB.Label Label47 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   135
         Top             =   4440
         Width           =   180
      End
      Begin VB.Label Label46 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   134
         Top             =   3960
         Width           =   180
      End
      Begin VB.Label Label45 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   133
         Top             =   3480
         Width           =   180
      End
      Begin VB.Label Label44 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   132
         Top             =   3060
         Width           =   180
      End
      Begin VB.Label Label43 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   131
         Top             =   2580
         Width           =   180
      End
      Begin VB.Label Label42 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   130
         Top             =   2100
         Width           =   180
      End
      Begin VB.Label Label41 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   129
         Top             =   1620
         Width           =   180
      End
      Begin VB.Label Label40 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   128
         Top             =   1140
         Width           =   180
      End
      Begin VB.Label Label36 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   127
         Top             =   660
         Width           =   180
      End
      Begin VB.Label Label39 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   7080
         TabIndex        =   126
         Top             =   4080
         Width           =   180
      End
      Begin VB.Label Label38 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   7080
         TabIndex        =   125
         Top             =   3555
         Width           =   180
      End
      Begin VB.Label Label37 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   7080
         TabIndex        =   124
         Top             =   3060
         Width           =   180
      End
      Begin VB.Label Label32 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   7080
         TabIndex        =   123
         Top             =   2640
         Width           =   180
      End
      Begin VB.Label Label24 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   7080
         TabIndex        =   122
         Top             =   2175
         Width           =   180
      End
      Begin VB.Label Label23 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   7080
         TabIndex        =   121
         Top             =   1740
         Width           =   180
      End
      Begin VB.Label Label22 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   7080
         TabIndex        =   120
         Top             =   1320
         Width           =   180
      End
      Begin VB.Label Label21 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2640
         TabIndex        =   119
         Top             =   3480
         Width           =   180
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2640
         TabIndex        =   118
         Top             =   3045
         Width           =   180
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2640
         TabIndex        =   117
         Top             =   3915
         Width           =   180
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   7080
         TabIndex        =   116
         Top             =   820
         Width           =   180
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2640
         TabIndex        =   115
         Top             =   2595
         Width           =   180
      End
      Begin VB.Label Label7 
         BackColor       =   &H80000018&
         BackStyle       =   0  'Transparent
         Caption         =   "Tax Payments"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74520
         TabIndex        =   114
         Top             =   3480
         Width           =   1455
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Total Depreciation"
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
         Height          =   585
         Left            =   -68760
         TabIndex        =   113
         Top             =   3960
         Width           =   1125
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -70920
         TabIndex        =   111
         Top             =   720
         Width           =   180
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -70920
         TabIndex        =   110
         Top             =   1200
         Width           =   180
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -70920
         TabIndex        =   109
         Top             =   1680
         Width           =   180
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -70920
         TabIndex        =   108
         Top             =   2160
         Width           =   180
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -70920
         TabIndex        =   107
         Top             =   2640
         Width           =   180
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -70920
         TabIndex        =   106
         Top             =   3120
         Width           =   180
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -70920
         TabIndex        =   105
         Top             =   3600
         Width           =   180
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -70920
         TabIndex        =   104
         Top             =   4080
         Width           =   180
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2640
         TabIndex        =   102
         Top             =   2160
         Width           =   180
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2640
         TabIndex        =   101
         Top             =   1725
         Width           =   180
      End
      Begin VB.Label lblRent 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2640
         TabIndex        =   100
         Top             =   820
         Width           =   180
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   2640
         TabIndex        =   99
         Top             =   1275
         Width           =   180
      End
      Begin VB.Label Label35 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   " Total Expenses"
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
         Left            =   -69000
         TabIndex        =   98
         Top             =   4320
         Width           =   1230
      End
      Begin VB.Label Label34 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   97
         Top             =   4320
         Width           =   180
      End
      Begin VB.Label Label33 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   96
         Top             =   3840
         Width           =   180
      End
      Begin VB.Label Label31 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   95
         Top             =   3000
         Width           =   180
      End
      Begin VB.Label Label30 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   94
         Top             =   2520
         Width           =   180
      End
      Begin VB.Label Label29 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   93
         Top             =   2040
         Width           =   180
      End
      Begin VB.Label Label28 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   92
         Top             =   1560
         Width           =   180
      End
      Begin VB.Label Label27 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   91
         Top             =   1080
         Width           =   180
      End
      Begin VB.Label Label26 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Rs"
         BeginProperty Font 
            Name            =   "Comic Sans MS"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -71160
         TabIndex        =   90
         Top             =   600
         Width           =   180
      End
      Begin VB.Shape Shape5 
         BackColor       =   &H80000018&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00000000&
         Height          =   4575
         Left            =   -75060
         Top             =   360
         Width           =   9135
      End
      Begin VB.Shape Shape4 
         BackColor       =   &H80000018&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H80000012&
         Height          =   4455
         Left            =   -75000
         Top             =   360
         Width           =   9135
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total Salaries"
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
         Left            =   -69120
         TabIndex        =   88
         Top             =   4500
         Width           =   1080
      End
      Begin VB.Shape Shape3 
         BackColor       =   &H80000018&
         BackStyle       =   1  'Opaque
         Height          =   4755
         Left            =   -75045
         Top             =   300
         Width           =   9135
      End
      Begin VB.Shape Shape7 
         BackColor       =   &H80000018&
         BackStyle       =   1  'Opaque
         Height          =   4695
         Left            =   15
         Shape           =   4  'Rounded Rectangle
         Top             =   360
         Width           =   8925
      End
      Begin VB.Shape Shape2 
         BackColor       =   &H80000018&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00000000&
         BorderStyle     =   0  'Transparent
         BorderWidth     =   2
         Height          =   5295
         Left            =   0
         Top             =   360
         Width           =   9135
      End
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00E0E0E0&
      BackStyle       =   1  'Opaque
      Height          =   495
      Left            =   240
      Shape           =   4  'Rounded Rectangle
      Top             =   5085
      Width           =   7380
   End
   Begin VB.Shape Shape6 
      BackColor       =   &H80000018&
      BackStyle       =   1  'Opaque
      Height          =   615
      Left            =   -120
      Top             =   5040
      Width           =   9135
   End
End
Attribute VB_Name = "frmExpenditure"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim chk As String
Dim sql, offSql, salSql, depSql, othSql As String

Dim mxRpt As String
Dim i As Integer, j As Integer




Private Sub chkAccountant_Click()
  If chkAccountant.Value = Checked Then
        txtAccountant.Visible = True
    Else
       txtAccountant.Visible = False
    End If
End Sub

Private Sub chkAdvIT_Click()
    If chkAdvIT.Value = Checked Then
        txtAdvIT.Visible = True
    Else
       txtAdvIT.Visible = False
    End If
End Sub

Private Sub chkAirCondition_Click()
    If chkAirCondition.Value = Checked Then
        txtAirCondition.Visible = True
    Else
       txtAirCondition.Visible = False
    End If
End Sub

Private Sub chkAssistants_Click()
    If chkAssistants.Value = Checked Then
        txtAssistants.Visible = True
    Else
       txtAssistants.Visible = False
    End If
End Sub

Private Sub chkATravelling_Click()
If chkATravelling.Value = Checked Then
    txtATravelling.Visible = True
Else
   txtATravelling.Visible = False
End If

End Sub

Private Sub chkAttendants_Click()
    If chkAttendants.Value = Checked Then
        txtAttendents.Visible = True
    Else
       txtAttendents.Visible = False
    End If
End Sub

Private Sub chkCarDriver_Click()
    If chkCarDriver.Value = Checked Then
        txtCarDriver.Visible = True
    Else
       txtCarDriver.Visible = False
    End If
End Sub

Private Sub chkCarMaint_Click()
    If chkCarMaint.Value = Checked Then
        txtCarMaint.Visible = True
    Else
       txtCarMaint.Visible = False
    End If
End Sub

Private Sub chkClerks_Click()
    If chkClerks.Value = Checked Then
        txtClerks.Visible = True
    Else
       txtClerks.Visible = False
    End If
End Sub

Private Sub chkCompProgrammer_Click()
    If chkCompProgrammer.Value = Checked Then
        txtCompProgrammer.Visible = True
    Else
       txtCompProgrammer.Visible = False
    End If
End Sub

Private Sub chkDonation_Click()
    If chkDonation.Value = Checked Then
        txtDonation.Visible = True
    Else
       txtDonation.Visible = False
    End If
End Sub

Private Sub chkEduDep_Click()
    If chkEduDep.Value = Checked Then
        txtEduDep.Visible = True
    Else
       txtEduDep.Visible = False
    End If
End Sub

Private Sub chkElectrical_Click()
    If chkElectrical.Value = Checked Then
        txtElectrical.Visible = True
    Else
       txtElectrical.Visible = False
    End If
End Sub

Private Sub chkElectricity_Click()
If chkElectricity.Value = Checked Then
    txtElectricity.Visible = True
Else
   txtElectricity.Visible = False
End If

End Sub

Private Sub chkEntertainment_Click()
    If chkEntertainment.Value = Checked Then
        txtEntertainment.Visible = True
    Else
       txtEntertainment.Visible = False
    End If

End Sub

Private Sub chkFurniture_Click()
    If chkFurniture.Value = Checked Then
        txtFurniture.Visible = True
    Else
       txtFurniture.Visible = False
    End If
End Sub

Private Sub chkGifts_Click()
    If chkGifts.Value = Checked Then
        txtGifts.Visible = True
    Else
       txtGifts.Visible = False
    End If
End Sub

Private Sub chkIntPaid_Click()
    If chkIntPaid.Value = Checked Then
        txtIntPaid.Visible = True
    Else
       txtIntPaid.Visible = False
    End If
End Sub

Private Sub chkLIPremium_Click()
    If chkLIPremium.Value = Checked Then
        txtLIPremium.Visible = True
    Else
       txtLIPremium.Visible = False
    End If
End Sub

Private Sub chkManager_Click()
    If chkManager.Value = Checked Then
        txtManager.Visible = True
    Else
       txtManager.Visible = False
    End If
End Sub

Private Sub chkMedExp_Click()
    If chkMedExp.Value = Checked Then
        txtMedExp.Visible = True
    Else
       txtMedExp.Visible = False
    End If
End Sub

Private Sub ChkMotorCar_Click()
    If ChkMotorCar.Value = Checked Then
        txtMotorCar.Visible = True
    Else
       txtMotorCar.Visible = False
    End If
End Sub

Private Sub chkMotorCycle_Click()
    If chkMotorCycle.Value = Checked Then
        txtMotorCycle.Visible = True
    Else
       txtMotorCycle.Visible = False
    End If
End Sub

Private Sub chkMunicipalTax_Click()
    If chkMunicipalTax.Value = Checked Then
        txtMuncipalTax.Visible = True
    Else
       txtMuncipalTax.Visible = False
    End If
End Sub

Private Sub chkOpt1_Click()
    If chkOpt1.Value = Checked Then
        txtOptName1.Visible = True
        txtOpt1Amt.Visible = True
    Else
        txtOptName1.Visible = False
        txtOpt1Amt.Visible = False
    End If
End Sub

Private Sub chkOpt2_Click()
    If chkOpt2.Value = Checked Then
        txtOptName2.Visible = True
        txtOpt2Amt.Visible = True
    Else
        txtOptName2.Visible = False
        txtOpt2Amt.Visible = False
    End If
End Sub

Private Sub chkOpt3_Click()
    If chkOpt3.Value = Checked Then
        txtOptName3.Visible = True
        txtOpt3Amt.Visible = True
    Else
        txtOptName3.Visible = False
        txtOpt3Amt.Visible = False
    End If
End Sub

Private Sub chkPaPsRe_Click()
    If chkPaPsRe.Value = Checked Then
        txtPaPsRec.Visible = True
    Else
       txtPaPsRec.Visible = False
    End If
End Sub

Private Sub chkPerJournals_Click()
    If chkPerJournals.Value = Checked Then
        txtPerJournals.Visible = True
    Else
       txtPerJournals.Visible = False
    End If

End Sub

Private Sub chkPhone_Click()
If chkPhone.Value = Checked Then
    txtPhone.Visible = True
Else
   txtPhone.Visible = False
End If
End Sub

Private Sub chkPostage_Click()
If chkPostage.Value = Checked Then
    txtPostage.Visible = True
Else
   txtPostage.Visible = False
End If
End Sub

Private Sub chkProfTax_Click()
      If chkProfTax.Value = Checked Then
        txtProfTax.Visible = True
    Else
       txtProfTax.Visible = False
    End If
End Sub

Private Sub chkPurLawBooks_Click()
If chkPurLawBooks.Value = Checked Then
    txtPurLawBooks.Visible = True
Else
   txtPurLawBooks.Visible = False
End If
End Sub

Private Sub chkRent_Click()
If chkRent.Value = Checked Then
    txtRent.Visible = True
Else
   txtRent.Visible = False
End If
End Sub

Private Sub chkRepayLoan_Click()
    If chkRepayLoan.Value = Checked Then
        txtRepayLoan.Visible = True
    Else
       txtRepayLoan.Visible = False
    End If
End Sub

Private Sub chkStationary_Click()
If chkStationary.Value = Checked Then
    txtStationery.Visible = True
Else
   txtStationery.Visible = False
End If
End Sub

Private Sub chkSubBarAssn_Click()
If chkSubBarAssn.Value = Checked Then
    txtSubBarAssn.Visible = True
Else
   txtSubBarAssn.Visible = False
End If
End Sub

Private Sub chkSubWelAssn_Click()
    If chkSubWelAssn.Value = Checked Then
        txtSubWelAssn.Visible = True
    Else
       txtSubWelAssn.Visible = False
    End If
End Sub

Private Sub chkTravelling_Click()
    If chkTravelling.Value = Checked Then
        txtTravelling.Visible = True
    Else
       txtTravelling.Visible = False
    End If

End Sub

Private Sub chkWatchWard_Click()
    If chkWatchWard.Value = Checked Then
        txtWatchWard.Visible = True
    Else
       txtWatchWard.Visible = False
    End If
End Sub

Private Sub chkXerox_Click()
If chkXerox.Value = Checked Then
    txtXerox.Visible = True
Else
   txtXerox.Visible = False
End If
End Sub

Private Sub cmbYear_GotFocus()
    year_Val
End Sub

Private Sub cmbYear_LostFocus()
If cmbYear.Text = "" Then
    MsgBox "Year not selected", vbInformation, "Invalid Entry"
    cmbYear.SetFocus
Else
    yearLVal
End If
End Sub
Private Sub yearLVal()
Dim lySql As String, lgMsg As String, yStat As Boolean
Set Vok = Nothing
lySql = "Select * from Office_Expenses where year='" & Trim(cmbYear.Text) & "'"
Vok.Open lySql, cN, adOpenKeyset

If Vok.RecordCount <> 0 Then
lgMsg = MsgBox("Year" & cmbYear.Text & " Already exists", vbYesNo, "Want to continue")
    If lgMsg = vbYes Then
      Call Exp_Values(cmbYear.Text)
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

Private Sub cmdAdd_Click()
    Call cAdd(frmExpenditure)
    Call ClearValues(frmExpenditure)
   
DataConnection
Set ilpRs = Nothing
Set ihpRs = Nothing
Set nRs = Nothing
Set Rs = Nothing
offSql = "Select * from Office_Expenses"
salSql = "Select * from Salaries"
depSql = "Select * from Depreciation_Det"
othSql = "Select * from Other_Expenses"
ilpRs.Open offSql, cN, adOpenKeyset, adLockOptimistic
ihpRs.Open salSql, cN, adOpenKeyset, adLockOptimistic
nRs.Open depSql, cN, adOpenKeyset, adLockOptimistic
Rs.Open othSql, cN, adOpenKeyset, adLockOptimistic
    ilpRs.AddNew
    ihpRs.AddNew
    nRs.AddNew
    Rs.AddNew
    f = True
    cmbYear.SetFocus
End Sub


Private Sub cmdcancel_Click()
    Call cRefresh(frmExpenditure)
    Call ClearValues(frmExpenditure)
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
        Call ClearValues(frmExpenditure)
        cmdAdd.SetFocus
       
End Sub

Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub cmdRegister_Click()
Set Ers = Nothing
        rSql = "Select Receipt_No  from Stud_Reg where Receipt_No='" & Trim(TxtRptno.Text) & "'"
    Ers.Open rSql, cN, adOpenKeyset, adLockOptimistic
    If Ers.RecordCount <> 0 Then
    MsgBox "Student with receipt no ->" & Trim(TxtRptno.Text) & "" & " already exists", vbInformation + vbOKOnly, "Invalid Entry"
        Exit Sub
    End If

   
    Set Ers = Nothing

            Reg
         RegValNo
With frmCrRegistration
    .Show
    
End With
    
Unload Me
    
End Sub

Private Sub cmdReport_Click()
If cmbYear.Text = "" Then Exit Sub
With ItEnvironment
    If .ItConnection.State = 0 Then
        .ItConnection.Open
        .Expenses Trim(cmbYear.Text)
        
        expensesRpt.Show 1
    ElseIf .ItConnection.State <> 0 Then
        .ItConnection.Close
        .ItConnection.Open
        .Expenses Trim(cmbYear.Text)
        expensesRpt.Show 1
    End If
End With

End Sub

Private Sub cmdsave_Click()
Call cSave(frmExpenditure)
'    If f = True And Trim(txtStName.Text) = "" Then
'            cmdAdd.Enabled = True
'        MsgBox "Invalid Entry", vbInformation + vbOKOnly, "Enter Values"
'            cmdsave.Enabled = False
'            cmdAdd.SetFocus
'                Exit Sub
'    End If


    If f = False Then
        Set ilpRs = Nothing
        Set ihpRs = Nothing
        Set nRs = Nothing
        Set Rs = Nothing
        offSql = "Select * from Office_Expenses where year='" & cmbYear.Text & "'"
        salSql = "Select * from Salaries where year='" & cmbYear.Text & "'"
        depSql = "Select * from Depreciation_Det where year='" & cmbYear.Text & "'"
        othSql = "Select * from Other_Expenses where year='" & cmbYear.Text & "'"
ilpRs.Open offSql, cN, adOpenKeyset, adLockOptimistic
ihpRs.Open salSql, cN, adOpenKeyset, adLockOptimistic
nRs.Open depSql, cN, adOpenKeyset, adLockOptimistic
Rs.Open othSql, cN, adOpenKeyset, adLockOptimistic

            
            'Office Expences
            
            ilpRs("Rent") = txtRent.Text
            ilpRs("Electricity") = txtElectricity.Text
            ilpRs("Telephone") = txtPhone.Text
            ilpRs("Postage_Telegram") = txtPostage.Text
            ilpRs("Stationery") = txtStationery.Text
            ilpRs("xerox") = txtXerox.Text
            ilpRs("Pur_Law_Books") = txtPurLawBooks.Text
            ilpRs("Subscr_Bar_Assn") = txtSubBarAssn.Text
            ilpRs("Subscr_Wel_Assn") = txtSubWelAssn.Text
            ilpRs("Per_Journals") = txtPerJournals.Text
            ilpRs("Travelling") = txtTravelling.Text
            ilpRs("Travelling_Abroad") = txtATravelling.Text
            ilpRs("Entertainment_Exp") = txtEntertainment.Text
            ilpRs("Gift_Employees") = txtGifts.Text
            ilpRs("Profession_Tax") = txtProfTax.Text
            ilpRs("Interest_Paid") = txtIntPaid.Text
            ilpRs("tot_Off") = txtTotoExp
            
            'Salaries
            ihpRs("PA_PS_REC") = txtPaPsRec.Text
            ihpRs("Manager") = txtManager.Text
            ihpRs("Accountant") = txtAccountant.Text
            ihpRs("Comp_Programmer") = txtCompProgrammer.Text
            ihpRs("Clerks") = txtClerks.Text
            ihpRs("Assistants") = txtAssistants.Text
            ihpRs("Attendants") = txtAttendents.Text
            ihpRs("Car_Drivers") = txtCarDriver.Text
            ihpRs("Watch_Ward") = txtWatchWard.Text
            ihpRs("Tot_Sal") = txtTotalSal.Text
            
            'Depreciation
            
            nRs("motor_car") = txtMotorCar.Text
            nRs("motor_cycle") = txtMotorCycle.Text
            nRs("furniture") = txtFurniture.Text
            nRs("electrical") = txtElectricity.Text
            nRs("air_condition") = txtAirCondition.Text
            nRs("opt_name1") = txtOptName1.Text
            nRs("opt_name1_amt") = txtOpt1Amt.Text
            nRs("opt_name2") = txtOptName2.Text
            nRs("opt_name2_Amt") = txtOpt2Amt.Text
            nRs("opt_name3") = txtOptName3.Text
            nRs("opt_name3_Amt") = txtOpt3Amt.Text
            nRs("Tot_Dep") = txtTotalDep.Text
            
            'Other Expenses
            
            Rs("Edu_Dependent") = txtEduDep.Text
            Rs("Med_Exp") = txtMedExp.Text
            Rs("Donation") = txtDonation.Text
            Rs("Life_Insu_Pre") = txtLIPremium.Text
            Rs("Loan_Payment") = txtRepayLoan.Text
            Rs("Car_Maint") = txtCarMaint.Text
            Rs("Advance_IT") = txtAdvIT.Text
            Rs("Muncipal_Tax") = txtMuncipalTax.Text
            Rs("Tot_Oth") = txtTotOther.Text
            
        Else
            'Office Expences
            ilpRs("Year") = cmbYear.Text
            ilpRs("Rent") = txtRent.Text
            ilpRs("Electricity") = txtElectricity.Text
            ilpRs("Telephone") = txtPhone.Text
            ilpRs("Postage_Telegram") = txtPostage.Text
            ilpRs("Stationery") = txtStationery.Text
            ilpRs("xerox") = txtXerox.Text
            ilpRs("Pur_Law_Books") = txtPurLawBooks.Text
            ilpRs("Subscr_Bar_Assn") = txtSubBarAssn.Text
            ilpRs("Subscr_Wel_Assn") = txtSubWelAssn.Text
            ilpRs("Per_Journals") = txtPerJournals.Text
            ilpRs("Travelling") = txtTravelling.Text
            ilpRs("Travelling_Abroad") = txtATravelling.Text
            ilpRs("Entertainment_Exp") = txtEntertainment.Text
            ilpRs("Gift_Employees") = txtGifts.Text
            ilpRs("Profession_Tax") = txtProfTax.Text
            ilpRs("Interest_Paid") = txtIntPaid.Text
            ilpRs("tot_Off") = txtTotoExp
            
            'Salaries
            ihpRs("Year") = cmbYear.Text
            ihpRs("PA_PS_Rec") = txtPaPsRec.Text
            ihpRs("Manager") = txtManager.Text
            ihpRs("Accountant") = txtAccountant.Text
            ihpRs("Comp_Programmer") = txtCompProgrammer.Text
            ihpRs("Clerks") = txtClerks.Text
            ihpRs("Assistants") = txtAssistants.Text
            ihpRs("Attendants") = txtAttendents.Text
            ihpRs("Car_Drivers") = txtCarDriver.Text
            ihpRs("Watch_Ward") = txtWatchWard.Text
            ihpRs("Tot_Sal") = txtTotalSal.Text
            
            'Depreciation
            
            nRs("Year") = cmbYear.Text
            nRs("motor_car") = txtMotorCar.Text
            nRs("motor_cycle") = txtMotorCycle.Text
            nRs("furniture") = txtFurniture.Text
            nRs("electrical") = txtElectricity.Text
            nRs("air_condition") = txtAirCondition.Text
            nRs("opt_name1") = txtOptName1.Text
            nRs("opt_name1_amt") = txtOpt1Amt.Text
            nRs("opt_name2") = txtOptName2.Text
            nRs("opt_name2_Amt") = txtOpt2Amt.Text
            nRs("opt_name3") = txtOptName3.Text
            nRs("opt_name3_Amt") = txtOpt3Amt
            nRs("Tot_Dep") = txtTotalDep.Text
            
       'Other Expenses
            Rs("Year") = cmbYear.Text
            Rs("Edu_Dependent") = txtEduDep.Text
            Rs("Med_Exp") = txtMedExp.Text
            Rs("Donation") = txtDonation.Text
            Rs("Life_Insu_Pre") = txtLIPremium.Text
            Rs("Loan_Payment") = txtRepayLoan.Text
            Rs("Car_Maint") = txtCarMaint.Text
            Rs("Advance_IT") = txtAdvIT.Text
            Rs("Muncipal_Tax") = txtMuncipalTax.Text
            Rs("Tot_Oth") = txtTotOther.Text
    End If
    Dim ss As String
    ss = "Office Expenses"
    speConfirm (ss)
If msg = vbYes Then
    ilpRs.Update
    
Else
    ilpRs.CancelUpdate
End If
    ss = "Salaries"
    speConfirm (ss)
If msg = vbYes Then
    ihpRs.Update
Else
    ihpRs.CancelUpdate
End If

    'ihpRs.Update
    ss = "Depreciation"
    speConfirm (ss)
If msg = vbYes Then
    nRs.Update
Else
    nRs.CancelUpdate
End If
    ss = "Depreciation"
    speConfirm (ss)
If msg = vbYes Then
    Rs.Update
Else
    Rs.CancelUpdate
End If
    
    Call cSave(frmExpenditure)
    If f = False Then Exit Sub
            
        
    
    
End Sub
Private Sub cmdview_Click()
Call cView(frmExpenditure)
    qTable = "Office_Expenses"
    cngForm = "frmExpenditure"
    
    frmLov.Show
End Sub

Private Sub Command1_Click()
    Call cRefresh(frmCrEnquiry)
End Sub

Private Sub dtHouse_DateClick(ByVal DateClicked As Date)
    mskDTHouse.Text = dtHouse.Value
    dtHouse.Visible = False
    
End Sub

Private Sub Form_Load()
ssTabExpenditure.Tab = 0
 nStr = "0123456789."
 DataConnection
Call Main_Name("Expenditure Details")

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

Private Sub mskDTHouse_Change()
    dtHouse.Visible = True
    dtHouse.Top = mskDTHouse.Top
    dtHouse.Left = mskDTHouse.Left
End Sub

Private Sub txtAccountant_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtAccountant_LostFocus()
    totSal
End Sub

Private Sub txtAdvIT_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtAdvIT_LostFocus()
totOther
End Sub

Private Sub txtAirCondition_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtAirCondition_LostFocus()
    totDepression
End Sub

Private Sub txtAssistants_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtAssistants_LostFocus()
    totSal
End Sub

Private Sub txtATravelling_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtATravelling_LostFocus()
    totOffice
End Sub

Private Sub txtAttendents_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtAttendents_LostFocus()
    totSal
End Sub

Private Sub txtCarDriver_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtCarDriver_LostFocus()
    totSal
End Sub

Private Sub txtCarMaint_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtCarMaint_LostFocus()
totOther
End Sub

Private Sub txtClerks_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtClerks_LostFocus()
    totSal
End Sub

Private Sub txtCompProgrammer_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtCompProgrammer_LostFocus()
    totSal
End Sub

Private Sub txtDonation_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtDonation_LostFocus()
totOther
End Sub

Private Sub txtEduDep_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtEduDep_LostFocus()
totOther
End Sub

Private Sub txtElectrical_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtElectrical_LostFocus()
    totDepression
End Sub

Private Sub txtElectricity_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtElectricity_LostFocus()
totOffice
End Sub

Private Sub txtEntertainment_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtEntertainment_LostFocus()
    totOffice
End Sub

Private Sub txtFurniture_keyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtFurniture_LostFocus()
    totDepression
End Sub

Private Sub txtGifts_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtGifts_LostFocus()
    totOffice
End Sub

Private Sub txtIntPaid_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtIntPaid_LostFocus()
    totOffice
End Sub

Private Sub txtLIPremium_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtLIPremium_LostFocus()
totOther
End Sub

Private Sub txtManager_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtManager_LostFocus()
    totSal
End Sub

Private Sub txtMedExp_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtMedExp_LostFocus()
totOther
End Sub

Private Sub txtMotorCar_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtMotorCar_LostFocus()
    totDepression
End Sub

Private Sub txtMotorCycle_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtMotorCycle_LostFocus()
    totDepression
End Sub

Private Sub txtMuncipalTax_LostFocus()
totOther
End Sub

Private Sub txtOpt1Amt_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtOpt1Amt_LostFocus()
    totDepression
End Sub

Private Sub txtOpt2Amt_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtOpt2Amt_LostFocus()
    totDepression
End Sub

Private Sub txtOpt3Amt_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtOpt3Amt_LostFocus()
    totDepression
End Sub

Private Sub txtOtherExpTot_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtPaPsRec_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtPaPsRec_LostFocus()
    totSal
End Sub

Private Sub txtPerJournals_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtPerJournals_LostFocus()
    totOffice
End Sub

Private Sub txtPhone_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtPhone_LostFocus()
totOffice
End Sub

Private Sub txtPostage_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtPostage_LostFocus()
totOffice
End Sub

Private Sub txtProfTax_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtProfTax_LostFocus()
    totOffice
End Sub

Private Sub txtPurLawBooks_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtPurLawBooks_LostFocus()
    totOffice
End Sub

Private Sub txtRent_KeyPress(KeyAscii As Integer)

If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If

End Sub

Private Sub txtRent_LostFocus()
totOffice

End Sub

Private Sub txtRepayLoan_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtRepayLoan_LostFocus()
totOther
End Sub

Private Sub txtStationery_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtStationery_LostFocus()
    totOffice
End Sub

Private Sub txtSubBarAssn_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtSubBarAssn_LostFocus()
    totOffice
End Sub

Private Sub txtSubWelAssn_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtSubWelAssn_LostFocus()
    totOffice
End Sub

Private Sub txtTotalDep_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtTotalSal_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtTotoExp_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtTravelling_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtTravelling_LostFocus()
    totOffice
End Sub

Private Sub txtWatchWard_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Private Sub txtWatchWard_LostFocus()
    totSal
End Sub

Private Sub txtXerox_KeyPress(KeyAscii As Integer)
If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
    KeyAscii = 0
    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
Else
    Exit Sub
End If
End Sub

Public Sub totOffice()
   ' tOff = Val(txtEduDep.Text) + Val(txtMedExp.Text) + Val(txtDonation.Text) + Val(txtLIPremium.Text) + Val(txtRepayLoan.Text) + Val(txtCarMaint.Text) + Val(txtAdvIT.Text) + Val(txtMuncipalTax.Text)
   tOff = Val(txtRent.Text) + Val(txtElectricity.Text) + Val(txtPhone.Text) + Val(txtPostage.Text) + Val(txtStationery.Text) + Val(txtXerox.Text) + Val(txtPurLawBooks.Text) + Val(txtSubBarAssn.Text) + Val(txtSubWelAssn.Text) + Val(txtPerJournals.Text) + Val(txtTravelling.Text) + Val(txtATravelling.Text) + Val(txtEntertainment.Text) + _
   Val(txtGifts.Text) + Val(txtProfTax.Text) + Val(txtIntPaid.Text)
   txtTotoExp.Caption = tOff
End Sub

Private Sub txtXerox_LostFocus()
    totOffice
End Sub

Public Sub totSal()
totSalary = Val(txtPaPsRec.Text) + Val(txtManager.Text) + _
Val(txtAccountant.Text) + Val(txtCompProgrammer.Text) + _
Val(txtClerks.Text) + Val(txtAssistants.Text) + _
Val(txtAttendents.Text) + Val(txtCarDriver.Text) + _
Val(txtWatchWard.Text)
    txtTotalSal.Text = totSalary
End Sub

Public Sub totDepression()
    totDep = Val(txtMotorCar.Text) + Val(txtMotorCycle.Text) + Val(txtFurniture.Text) + Val(txtElectrical.Text) + Val(txtAirCondition.Text) + Val(txtOpt1Amt.Text) + Val(txtOpt2Amt.Text) + Val(txtOpt3Amt.Text)
    txtTotalDep.Text = totDep
End Sub

Public Sub totOther()
totOthExp = Val(txtEduDep.Text) + Val(txtMedExp.Text) + Val(txtDonation.Text) + _
Val(txtLIPremium.Text) + Val(txtRepayLoan.Text) + Val(txtCarMaint.Text) + _
Val(txtAdvIT.Text) + Val(txtMuncipalTax.Text)
txtTotOther.Text = totOthExp
End Sub

Public Sub year_Val()

Dim yVal(30) As Integer, i As Integer
    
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
For i = 1 To 30
    cmbYear.AddItem yVal(i)
Next i

End Sub



