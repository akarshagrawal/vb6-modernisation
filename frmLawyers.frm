VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmLawyers 
   BackColor       =   &H00FFFF80&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Lawyers"
   ClientHeight    =   6150
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9075
   FillColor       =   &H80000014&
   Icon            =   "frmLawyers.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6150
   ScaleWidth      =   9075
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
      Left            =   5520
      TabIndex        =   47
      Top             =   5640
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
      Left            =   4320
      TabIndex        =   46
      Top             =   5640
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
      Left            =   3120
      TabIndex        =   45
      Top             =   5640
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
      Left            =   1920
      TabIndex        =   44
      Top             =   5640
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
      Left            =   6720
      TabIndex        =   48
      Top             =   5640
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
      Left            =   720
      TabIndex        =   0
      Top             =   5640
      Width           =   1095
   End
   Begin TabDlg.SSTab ssTabProf 
      Height          =   5415
      Left            =   0
      TabIndex        =   51
      Top             =   0
      Width           =   9135
      _ExtentX        =   16113
      _ExtentY        =   9551
      _Version        =   393216
      Tab             =   2
      TabHeight       =   520
      BackColor       =   16711680
      ForeColor       =   16711680
      MouseIcon       =   "frmLawyers.frx":0442
      TabCaption(0)   =   "Lawyers - 1"
      TabPicture(0)   =   "frmLawyers.frx":045E
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "fraForm1"
      Tab(0).Control(1)=   "fraListCases"
      Tab(0).Control(2)=   "Shape3"
      Tab(0).ControlCount=   3
      TabCaption(1)   =   "Lawyers - 2"
      TabPicture(1)   =   "frmLawyers.frx":047A
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "txtCrSupCourt"
      Tab(1).Control(1)=   "chkCrHighCourt"
      Tab(1).Control(2)=   "chkCrSupCourt"
      Tab(1).Control(3)=   "chkDistSessJudges"
      Tab(1).Control(4)=   "chkMegistrate"
      Tab(1).Control(5)=   "txtDistSessJudges"
      Tab(1).Control(6)=   "txtMegistrate"
      Tab(1).Control(7)=   "txtCrHighCourt"
      Tab(1).Control(8)=   "fraForm11"
      Tab(1).ControlCount=   9
      TabCaption(2)   =   "Lawyer - 3"
      TabPicture(2)   =   "frmLawyers.frx":0496
      Tab(2).ControlEnabled=   -1  'True
      Tab(2).Control(0)=   "Shape2"
      Tab(2).Control(0).Enabled=   0   'False
      Tab(2).Control(1)=   "lblLawyerHeading"
      Tab(2).Control(1).Enabled=   0   'False
      Tab(2).Control(2)=   "Line3"
      Tab(2).Control(2).Enabled=   0   'False
      Tab(2).Control(3)=   "flexCaseFee"
      Tab(2).Control(3).Enabled=   0   'False
      Tab(2).Control(4)=   "fraCFee"
      Tab(2).Control(4).Enabled=   0   'False
      Tab(2).ControlCount=   5
      Begin VB.Frame fraCFee 
         BackColor       =   &H80000018&
         BorderStyle     =   0  'None
         Caption         =   " "
         Height          =   2775
         Left            =   240
         TabIndex        =   83
         Top             =   1200
         Width           =   8775
         Begin VB.ComboBox cmbPType 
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
            Height          =   330
            ItemData        =   "frmLawyers.frx":04B2
            Left            =   7020
            List            =   "frmLawyers.frx":04BC
            TabIndex        =   84
            Text            =   " "
            Top             =   1680
            Width           =   1000
         End
         Begin MSMask.MaskEdBox mskCtDate 
            Height          =   255
            Left            =   6960
            TabIndex        =   89
            Top             =   600
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   450
            _Version        =   393216
            Appearance      =   0
            HideSelection   =   0   'False
            MaxLength       =   12
            Format          =   "dd-mmm-yy"
            Mask            =   "(##-##-####)"
            PromptChar      =   "_"
         End
         Begin VB.TextBox txtFee 
            Appearance      =   0  'Flat
            Height          =   255
            Left            =   7020
            TabIndex        =   87
            Text            =   " "
            Top             =   1200
            Width           =   1400
         End
         Begin VB.ComboBox cmbCYear 
            Appearance      =   0  'Flat
            BackColor       =   &H80000014&
            Height          =   315
            ItemData        =   "frmLawyers.frx":04CE
            Left            =   2040
            List            =   "frmLawyers.frx":04D8
            Style           =   1  'Simple Combo
            TabIndex        =   88
            Text            =   " "
            ToolTipText     =   "Year"
            Top             =   600
            Width           =   1575
         End
         Begin VB.ComboBox cmbCaseNo 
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
            Height          =   330
            ItemData        =   "frmLawyers.frx":04E8
            Left            =   2040
            List            =   "frmLawyers.frx":04EA
            TabIndex        =   85
            Text            =   " "
            Top             =   1080
            Width           =   2700
         End
         Begin VB.ComboBox cmbCourt 
            Appearance      =   0  'Flat
            Height          =   315
            ItemData        =   "frmLawyers.frx":04EC
            Left            =   2040
            List            =   "frmLawyers.frx":04F3
            TabIndex        =   86
            Text            =   " "
            Top             =   1560
            Width           =   2700
         End
         Begin VB.Shape Shape5 
            Height          =   2415
            Left            =   0
            Shape           =   4  'Rounded Rectangle
            Top             =   120
            Width           =   8775
         End
         Begin VB.Label Label26 
            AutoSize        =   -1  'True
            BackColor       =   &H00FF0000&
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
            TabIndex        =   95
            Top             =   600
            Width           =   375
         End
         Begin VB.Label Label27 
            AutoSize        =   -1  'True
            BackColor       =   &H00FF0000&
            BackStyle       =   0  'Transparent
            Caption         =   "Case No"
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
            TabIndex        =   94
            Top             =   1080
            Width           =   660
         End
         Begin VB.Label Label28 
            BackColor       =   &H00FF0000&
            BackStyle       =   0  'Transparent
            Caption         =   "Court in which the case came up"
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
            Left            =   360
            TabIndex        =   93
            Top             =   1560
            Width           =   1590
         End
         Begin VB.Label Label29 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FF0000&
            BackStyle       =   0  'Transparent
            Caption         =   "Date"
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
            Left            =   6270
            TabIndex        =   92
            Top             =   600
            Width           =   375
         End
         Begin VB.Label Label30 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FF0000&
            BackStyle       =   0  'Transparent
            Caption         =   "Fee Received"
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
            Left            =   5625
            TabIndex        =   91
            Top             =   1200
            Width           =   1020
         End
         Begin VB.Label Label31 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FF0000&
            BackStyle       =   0  'Transparent
            Caption         =   "Pay Mode"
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
            Left            =   5880
            TabIndex        =   90
            Top             =   1680
            Width           =   765
         End
      End
      Begin VB.Frame fraForm1 
         BackColor       =   &H80000018&
         Caption         =   " "
         ForeColor       =   &H00FF0000&
         Height          =   3855
         Left            =   -74880
         TabIndex        =   74
         Top             =   1440
         Width           =   8895
         Begin VB.CheckBox chkChList 
            BackColor       =   &H80000018&
            Caption         =   "Choice List"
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
            Left            =   600
            TabIndex        =   4
            ToolTipText     =   "Choice List"
            Top             =   480
            Width           =   1800
         End
         Begin VB.CheckBox chkNewsPaper 
            BackColor       =   &H80000018&
            Caption         =   "News Papers"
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
            Left            =   2520
            TabIndex        =   5
            ToolTipText     =   "News  Paper"
            Top             =   480
            Width           =   1680
         End
         Begin VB.CheckBox chkRecClients 
            BackColor       =   &H80000018&
            Caption         =   "Receipt from clients"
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
            Left            =   4320
            TabIndex        =   6
            ToolTipText     =   "Receipts from clients"
            Top             =   480
            Width           =   1920
         End
         Begin VB.CheckBox chkCourts 
            BackColor       =   &H80000018&
            Caption         =   "Courts"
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
            Left            =   6480
            TabIndex        =   7
            ToolTipText     =   "Courts"
            Top             =   480
            Width           =   1560
         End
         Begin VB.CheckBox chkMunsiff 
            BackColor       =   &H80000018&
            Caption         =   "Munsiff(s)"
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
            TabIndex        =   8
            ToolTipText     =   "Munsiff(s)"
            Top             =   1560
            Width           =   1800
         End
         Begin VB.CheckBox chkCivilJudges 
            BackColor       =   &H80000018&
            Caption         =   "Civil Judges"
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
            TabIndex        =   10
            ToolTipText     =   "Civil Judges"
            Top             =   1920
            Width           =   1800
         End
         Begin VB.CheckBox chkDistJudges 
            BackColor       =   &H80000018&
            Caption         =   "District Judges"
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
            TabIndex        =   12
            ToolTipText     =   "District Judges"
            Top             =   2280
            Width           =   1800
         End
         Begin VB.CheckBox chkHighCourt 
            BackColor       =   &H80000018&
            Caption         =   "High Court"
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
            TabIndex        =   14
            ToolTipText     =   "High Court"
            Top             =   2640
            Width           =   1800
         End
         Begin VB.CheckBox chkSupremeCourt 
            BackColor       =   &H80000018&
            Caption         =   "Supreme Court"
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
            TabIndex        =   16
            ToolTipText     =   "Supreme Court"
            Top             =   3000
            Width           =   1800
         End
         Begin VB.TextBox txtMunsiff 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   4080
            MaxLength       =   25
            TabIndex        =   9
            Text            =   " "
            ToolTipText     =   "Munsiff(s)"
            Top             =   1560
            Visible         =   0   'False
            Width           =   1200
         End
         Begin VB.TextBox txtCivilJudges 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   4080
            MaxLength       =   25
            TabIndex        =   11
            Text            =   " "
            ToolTipText     =   "Civil Judges"
            Top             =   1920
            Visible         =   0   'False
            Width           =   1200
         End
         Begin VB.TextBox txtDistJudges 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   4080
            MaxLength       =   25
            TabIndex        =   13
            Text            =   " "
            ToolTipText     =   "District Judges"
            Top             =   2280
            Visible         =   0   'False
            Width           =   1200
         End
         Begin VB.TextBox txtHighCourt 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   4080
            MaxLength       =   25
            TabIndex        =   15
            Text            =   " "
            ToolTipText     =   "High Court"
            Top             =   2640
            Visible         =   0   'False
            Width           =   1200
         End
         Begin VB.TextBox txtSupremeCourt 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   4080
            MaxLength       =   25
            TabIndex        =   17
            Text            =   " "
            ToolTipText     =   "Supreme Court"
            Top             =   3000
            Visible         =   0   'False
            Width           =   1200
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Have you maintained list of cases in which you appeared in the court"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   225
            Left            =   120
            TabIndex        =   81
            Top             =   120
            Visible         =   0   'False
            Width           =   4980
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Civil Practice at :"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   225
            Left            =   120
            TabIndex        =   80
            Top             =   1200
            Visible         =   0   'False
            Width           =   1230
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
            Left            =   3480
            TabIndex        =   79
            Top             =   1560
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
            Left            =   3480
            TabIndex        =   78
            Top             =   1920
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
            Left            =   3480
            TabIndex        =   77
            Top             =   2280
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
            Left            =   3480
            TabIndex        =   76
            Top             =   2640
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
            Left            =   3480
            TabIndex        =   75
            Top             =   3000
            Width           =   180
         End
         Begin VB.Line Line1 
            X1              =   0
            X2              =   80000
            Y1              =   960
            Y2              =   975
         End
      End
      Begin VB.Frame fraListCases 
         BackColor       =   &H80000018&
         Caption         =   " Have you maintained list of cases in which you appeared in the court"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   855
         Left            =   -74880
         TabIndex        =   72
         Top             =   600
         Width           =   8895
         Begin VB.OptionButton optListYes 
            BackColor       =   &H80000018&
            Caption         =   "Yes"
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
            Left            =   600
            TabIndex        =   2
            ToolTipText     =   "List -> Yes"
            Top             =   360
            Width           =   600
         End
         Begin VB.OptionButton optListNo 
            BackColor       =   &H80000018&
            Caption         =   "No"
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
            Left            =   2160
            TabIndex        =   3
            ToolTipText     =   "List -> No"
            Top             =   360
            Width           =   615
         End
         Begin VB.ComboBox cmbYear 
            Appearance      =   0  'Flat
            BackColor       =   &H80000014&
            Height          =   315
            ItemData        =   "frmLawyers.frx":0503
            Left            =   3960
            List            =   "frmLawyers.frx":050D
            TabIndex        =   1
            Text            =   " "
            ToolTipText     =   "Year"
            Top             =   360
            Width           =   1575
         End
         Begin VB.Label Label25 
            AutoSize        =   -1  'True
            BackColor       =   &H00FF0000&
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
            Left            =   3480
            TabIndex        =   73
            Top             =   360
            Width           =   375
         End
      End
      Begin VB.TextBox txtCrSupCourt 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -71040
         MaxLength       =   25
         TabIndex        =   25
         Text            =   " "
         ToolTipText     =   "Supreme Court"
         Top             =   1860
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.CheckBox chkCrHighCourt 
         BackColor       =   &H80000018&
         Caption         =   "High Court(s)"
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
         Left            =   -74400
         TabIndex        =   22
         ToolTipText     =   "High Court(s)"
         Top             =   1440
         Width           =   1800
      End
      Begin VB.CheckBox chkCrSupCourt 
         BackColor       =   &H80000018&
         Caption         =   "Supreme Court"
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
         Left            =   -74400
         TabIndex        =   24
         ToolTipText     =   "Supreme Court"
         Top             =   1740
         Width           =   1800
      End
      Begin VB.CheckBox chkDistSessJudges 
         BackColor       =   &H80000018&
         Caption         =   "Dist and Session Judges"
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
         Left            =   -74400
         TabIndex        =   20
         ToolTipText     =   "District & Session Judges"
         Top             =   1080
         Width           =   2280
      End
      Begin VB.CheckBox chkMegistrate 
         BackColor       =   &H80000018&
         Caption         =   "Megistrates"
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
         Left            =   -74400
         TabIndex        =   18
         ToolTipText     =   "Megistrate"
         Top             =   780
         Width           =   1800
      End
      Begin VB.TextBox txtDistSessJudges 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -71040
         MaxLength       =   25
         TabIndex        =   21
         Text            =   " "
         ToolTipText     =   "District & Session Judges"
         Top             =   1150
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtMegistrate 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -71040
         MaxLength       =   25
         TabIndex        =   19
         Text            =   " "
         ToolTipText     =   "Megistrate"
         Top             =   780
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.TextBox txtCrHighCourt 
         Appearance      =   0  'Flat
         Height          =   285
         Left            =   -71040
         MaxLength       =   25
         TabIndex        =   23
         Text            =   " "
         ToolTipText     =   "High Court(s)"
         Top             =   1500
         Visible         =   0   'False
         Width           =   1200
      End
      Begin VB.Frame fraForm11 
         BackColor       =   &H80000018&
         Caption         =   " "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   4950
         Left            =   -75000
         TabIndex        =   53
         Top             =   300
         Width           =   9135
         Begin VB.TextBox txtSTTribunal 
            Appearance      =   0  'Flat
            Height          =   255
            Left            =   3960
            MaxLength       =   25
            TabIndex        =   31
            Text            =   " "
            ToolTipText     =   "Sales Tax"
            Top             =   2760
            Visible         =   0   'False
            Width           =   1200
         End
         Begin VB.CheckBox chkSTTribunal 
            BackColor       =   &H80000018&
            Caption         =   "Sales Tax"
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
            Left            =   600
            TabIndex        =   30
            ToolTipText     =   "Sales Tax"
            Top             =   2760
            Width           =   2160
         End
         Begin VB.TextBox txtOptName1 
            Appearance      =   0  'Flat
            Height          =   255
            Left            =   1920
            MaxLength       =   25
            TabIndex        =   35
            Text            =   " "
            ToolTipText     =   " "
            Top             =   3840
            Visible         =   0   'False
            Width           =   1440
         End
         Begin VB.TextBox txtOptName3 
            Appearance      =   0  'Flat
            Height          =   255
            Left            =   1920
            MaxLength       =   25
            TabIndex        =   41
            Text            =   " "
            ToolTipText     =   " "
            Top             =   4440
            Visible         =   0   'False
            Width           =   1440
         End
         Begin VB.TextBox txtOptName2 
            Appearance      =   0  'Flat
            Height          =   255
            Left            =   1920
            MaxLength       =   25
            TabIndex        =   38
            Text            =   " "
            ToolTipText     =   " "
            Top             =   4125
            Visible         =   0   'False
            Width           =   1440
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
            Left            =   600
            TabIndex        =   37
            Top             =   4155
            Width           =   2160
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
            Left            =   600
            TabIndex        =   34
            Top             =   3825
            Width           =   1560
         End
         Begin VB.CheckBox chkAdmTribunal 
            BackColor       =   &H80000018&
            Caption         =   "Administration Tribunal"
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
            Left            =   600
            TabIndex        =   32
            ToolTipText     =   "Administrative Tribunals"
            Top             =   3195
            Width           =   2400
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
            Left            =   600
            TabIndex        =   40
            ToolTipText     =   " "
            Top             =   4440
            Width           =   2160
         End
         Begin VB.TextBox txtOpt3Amt 
            Appearance      =   0  'Flat
            Height          =   255
            Left            =   3960
            MaxLength       =   25
            TabIndex        =   42
            Text            =   " "
            ToolTipText     =   " "
            Top             =   4470
            Visible         =   0   'False
            Width           =   1200
         End
         Begin VB.TextBox txtOpt2Amt 
            Appearance      =   0  'Flat
            Height          =   255
            Left            =   3960
            MaxLength       =   25
            TabIndex        =   39
            Text            =   " "
            ToolTipText     =   " "
            Top             =   4155
            Visible         =   0   'False
            Width           =   1200
         End
         Begin VB.TextBox txtOpt1Amt 
            Appearance      =   0  'Flat
            Height          =   255
            Left            =   3960
            MaxLength       =   25
            TabIndex        =   36
            Text            =   " "
            ToolTipText     =   " "
            Top             =   3825
            Visible         =   0   'False
            Width           =   1200
         End
         Begin VB.CheckBox chkRentControl 
            BackColor       =   &H80000018&
            Caption         =   "Rent Control"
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
            Left            =   600
            TabIndex        =   49
            ToolTipText     =   "Rent Control"
            Top             =   3510
            Width           =   2160
         End
         Begin VB.TextBox txtRentControl 
            Appearance      =   0  'Flat
            Height          =   255
            Left            =   3960
            MaxLength       =   25
            TabIndex        =   50
            Text            =   " "
            ToolTipText     =   "Rent Control"
            Top             =   3510
            Visible         =   0   'False
            Width           =   1200
         End
         Begin VB.TextBox txtAdmTribunal 
            Appearance      =   0  'Flat
            Height          =   255
            Left            =   3960
            MaxLength       =   25
            TabIndex        =   33
            Text            =   " "
            ToolTipText     =   "Administrative Tribunals"
            Top             =   3120
            Visible         =   0   'False
            Width           =   1200
         End
         Begin VB.CheckBox chkITTribunal 
            BackColor       =   &H80000018&
            Caption         =   "Income Tax Tribunal"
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
            Left            =   600
            TabIndex        =   28
            ToolTipText     =   "Income Tax Tribunals"
            Top             =   2400
            Width           =   2160
         End
         Begin VB.TextBox txtITTribunal 
            Appearance      =   0  'Flat
            Height          =   255
            Left            =   3960
            MaxLength       =   25
            TabIndex        =   29
            Text            =   " "
            ToolTipText     =   "Income Tax Tribunals"
            Top             =   2385
            Visible         =   0   'False
            Width           =   1200
         End
         Begin VB.CheckBox chkLabTrib 
            BackColor       =   &H80000018&
            Caption         =   "Labour Tribunals"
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
            Left            =   600
            TabIndex        =   26
            ToolTipText     =   "Labour Tribunals"
            Top             =   2070
            Width           =   2160
         End
         Begin VB.TextBox txtLabTrib 
            Appearance      =   0  'Flat
            Height          =   255
            Left            =   3960
            MaxLength       =   25
            TabIndex        =   27
            Text            =   " "
            ToolTipText     =   "Labour Tribunals"
            Top             =   2040
            Visible         =   0   'False
            Width           =   1200
         End
         Begin VB.Label lblRs 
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
            Left            =   3480
            TabIndex        =   82
            Top             =   480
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
            Left            =   3480
            TabIndex        =   71
            Top             =   2775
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
            Left            =   3480
            TabIndex        =   70
            Top             =   1560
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
            Left            =   3480
            TabIndex        =   69
            Top             =   1200
            Width           =   180
         End
         Begin VB.Label Label10 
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
            Left            =   3480
            TabIndex        =   68
            Top             =   840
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
            Left            =   3480
            TabIndex        =   66
            Top             =   4470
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
            Left            =   3480
            TabIndex        =   65
            Top             =   4155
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
            Left            =   3480
            TabIndex        =   64
            Top             =   3825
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
            Left            =   3480
            TabIndex        =   63
            Top             =   3510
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
            Left            =   3480
            TabIndex        =   62
            Top             =   3195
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
            Left            =   3480
            TabIndex        =   61
            Top             =   2385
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
            Left            =   3480
            TabIndex        =   60
            Top             =   2070
            Width           =   180
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Specialized in : Tribunal"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   225
            Left            =   360
            TabIndex        =   59
            Top             =   1680
            Visible         =   0   'False
            Width           =   1740
         End
         Begin VB.Line Line2 
            X1              =   0
            X2              =   9120
            Y1              =   1920
            Y2              =   1920
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Criminal practice at :"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   9
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   225
            Left            =   360
            TabIndex        =   58
            Top             =   120
            Visible         =   0   'False
            Width           =   1500
         End
      End
      Begin MSHierarchicalFlexGridLib.MSHFlexGrid flexCaseFee 
         Bindings        =   "frmLawyers.frx":051D
         Height          =   2055
         Left            =   240
         TabIndex        =   43
         Top             =   3960
         Visible         =   0   'False
         Width           =   8775
         _ExtentX        =   15478
         _ExtentY        =   3625
         _Version        =   393216
         BackColor       =   -2147483624
         Cols            =   6
         RowHeightMin    =   330
         BackColorSel    =   -2147483634
         BackColorBkg    =   -2147483639
         AllowBigSelection=   0   'False
         ScrollBars      =   2
         Appearance      =   0
         FormatString    =   " Sno|Case Number |Court in which the case came up|Court Date  | Fee Received |Pay Mode"
         RowSizingMode   =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Times New Roman"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _NumberOfBands  =   1
         _Band(0).Cols   =   6
         _Band(0).GridLinesBand=   1
         _Band(0).TextStyleBand=   0
         _Band(0).TextStyleHeader=   0
      End
      Begin VB.Line Line3 
         X1              =   0
         X2              =   9120
         Y1              =   1080
         Y2              =   1080
      End
      Begin VB.Shape Shape3 
         BackColor       =   &H80000018&
         BackStyle       =   1  'Opaque
         Height          =   5055
         Left            =   -74980
         Top             =   360
         Width           =   9150
      End
      Begin VB.Label lblLawyerHeading 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "List of cases in which I append in the following court"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   2160
         TabIndex        =   67
         Top             =   600
         Width           =   4245
      End
      Begin VB.Shape Shape2 
         BackColor       =   &H80000018&
         BackStyle       =   1  'Opaque
         Height          =   5055
         Left            =   0
         Top             =   360
         Width           =   9135
      End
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
      Left            =   0
      TabIndex        =   57
      Top             =   0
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
      Left            =   3240
      TabIndex        =   56
      Top             =   2400
      Visible         =   0   'False
      Width           =   240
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
      Left            =   3480
      TabIndex        =   55
      Top             =   3960
      Visible         =   0   'False
      Width           =   240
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
      Left            =   3480
      TabIndex        =   54
      Top             =   3240
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00E0E0E0&
      BackStyle       =   1  'Opaque
      Height          =   540
      Left            =   600
      Shape           =   4  'Rounded Rectangle
      Top             =   5520
      Width           =   7380
   End
   Begin VB.Label lblfname 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Amount Received"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Index           =   10
      Left            =   0
      TabIndex        =   52
      Top             =   0
      Width           =   1440
   End
   Begin VB.Shape Shape4 
      BackColor       =   &H80000018&
      BackStyle       =   1  'Opaque
      Height          =   735
      Left            =   0
      Top             =   5400
      Width           =   9135
   End
   Begin VB.Menu Menu 
      Caption         =   "Menu"
      Visible         =   0   'False
      Begin VB.Menu Save 
         Caption         =   "&Save"
         Enabled         =   0   'False
      End
      Begin VB.Menu Save_Gap 
         Caption         =   "-"
      End
      Begin VB.Menu Delete 
         Caption         =   "Delete"
      End
   End
End
Attribute VB_Name = "frmLawyers"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
  
Option Explicit
Dim fdSql As String
Dim Qry As String
Dim cSt As Boolean
Dim ProfName, DiaryStat, debtPay, debtFee As String
Dim csRs As New ADODB.Recordset
Dim csSql As String
Dim i As Integer

Private Sub Check2_Click()

End Sub

Private Sub chkAdmTribunal_Click()
    If chkAdmTribunal.Value = Checked Then
        txtAdmTribunal.Visible = True
    Else
         txtAdmTribunal.Visible = False
    End If
End Sub

Private Sub chkCivilJudges_Click()
    If chkCivilJudges.Value = Checked Then
        txtCivilJudges.Visible = True
    Else
        txtCivilJudges.Visible = False
    End If
    
End Sub

Private Sub chkCrHighCourt_Click()
    If chkCrHighCourt.Value = Checked Then
         txtCrHighCourt.Visible = True
    Else
        txtCrHighCourt.Visible = False
    End If
End Sub

Private Sub chkCrSupCourt_Click()
    If chkCrSupCourt.Value = Checked Then
        txtCrSupCourt.Visible = True
    Else
        txtCrSupCourt.Visible = False
    End If
End Sub

Private Sub chkDistJudges_Click()
    If chkDistJudges.Value = Checked Then
        txtDistJudges.Visible = True
    Else
        txtDistJudges.Visible = False
    End If
    
End Sub

Private Sub chkDistSessJudges_Click()
    If chkDistSessJudges.Value Then
        txtDistSessJudges.Visible = True
    Else
        txtDistSessJudges.Visible = False
    End If
End Sub

Private Sub chkHighCourt_Click()
    If chkHighCourt.Value = Checked Then
        txtHighCourt.Visible = True
    Else
        txtHighCourt.Visible = False
    End If
End Sub

Private Sub chkITTribunal_Click()
    If chkITTribunal.Value = Checked Then
        txtITTribunal.Visible = True
    Else
        txtITTribunal.Visible = False
    End If
    
End Sub

Private Sub chkLabTrib_Click()
  If chkLabTrib.Value = Checked Then
          txtLabTrib.Visible = True
    Else
            txtLabTrib.Visible = False
            
    End If
End Sub

Private Sub chkMegistrate_Click()
    If chkMegistrate.Value = Checked Then
        txtMegistrate.Visible = True
    Else
        txtMegistrate.Visible = False
    End If
End Sub

Private Sub chkMunsiff_Click()
    If chkMunsiff.Value = Checked Then
        txtMunsiff.Visible = True
    Else
        txtMunsiff.Visible = False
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
If chkOpt1.Value = Checked Then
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

Private Sub chkRentControl_Click()
    If chkRentControl.Value = Checked Then
        txtRentControl.Visible = True
    Else
        txtRentControl.Visible = False
    End If
End Sub

Private Sub chkSTTrbunal_Click()
    If chkSTTrbunal.Value = Checked Then
        txtSTTribunal.Visible = True
        
    Else
        txtSTTribunal.Visible = False
    End If
End Sub

Private Sub chkSTTribunal_Click()
    If chkSTTribunal.Value = Checked Then
        txtSTTribunal.Visible = True
    Else
        txtSTTribunal.Visible = False
    End If
    
End Sub

Private Sub chkSupremeCourt_Click()
    If chkSupremeCourt.Value = Checked Then
        txtSupremeCourt.Visible = True
    Else
        txtSupremeCourt.Visible = False
    End If
End Sub

Private Sub chkTrMunsiff_Click()

End Sub

Private Sub cmbCaseNo_Change()
'    With flexCaseFee
'        .TextMatrix(.Row, 1) = cmbCaseNo.Text
'    End With
    
End Sub

Private Sub cmbCaseNo_GotFocus()
    cno
End Sub

Private Sub cmbCaseNo_LostFocus()
'Set csSql = Nothing
'csSql = "Select * from  Case_Incourt_Det where Case_No = " & cmbCaseNo.Text
'csRs.Open csSql, cN, adOpenKeyset
    
'        With flexCaseFee
'            .TextMatrix(.Row, 1) = cmbCaseNo.Text
'            cmbCaseNo.Visible = False
'           cmbCourt.Visible = True
'           cmbCourt.SetFocus
'           cStat = False
'        End With
 '       If csRs.RecordCount <> 0 Then
            
        
        
     '   End If
End Sub

Private Sub cmbCourt_GotFocus()
'    If cStat = False Then
'        cRno = flexCaseFee.Row
        qTable = "Court"
        cngForm = "frmCtName"
        frmLov.Show
'    Else
'        cmbCourt_LostFocus
'        Exit Sub
'    End If
End Sub

Private Sub cmbCourt_LostFocus()
If cStat = True Then
'    cmbCourt.Visible = False
'    With flexCaseFee
'    .Row = .Row
'        mskCtDate.Visible = True
'        mskCtDate.SetFocus
'    End With
Else
    Exit Sub
End If
End Sub

Private Sub cmbPType_Change()
'    With flexCaseFee
'        .TextMatrix(.Row, 5) = cmbPType.Text
'    End With
    
    
End Sub

Private Sub cmbPType_KeyPress(KeyAscii As Integer)
'With flexCaseFee
'If KeyAscii = 13 Then
'    .TextMatrix(.Row, 5) = cmbPType.Text
'    cmbPType.Visible = False
'    .Rows = .Rows + 1
'    .Row = .Row + 1
'    .Col = 1
'    cmbCaseNo.Visible = True
'    cmbCaseNo.SetFocus
'End If
'End With
End Sub

Private Sub cmbPType_LostFocus()
'    flexCaseFee.TextMatrix(flexCaseFee.Row, 5) = cmbPType.Text
'    cmbPType.Visible = False
'    cmbCourt.Visible = False
'    mskCtDate.Visible = False
'    txtFee.Visible = False
'    cmbCourt.Text = ""
'    cmbPType.Text = ""
'    mskCtDate.Text = "(__-__-____)"
'    flexCaseFee.Row = flexCaseFee.Row
'    flexCaseFee.Col = 1
'    flexCaseFee_RowColChange
    
    
End Sub

Private Sub cmbYear_Change()
    cmbCYear.Text = cmbYear.Text
End Sub

Private Sub cmbYear_LostFocus()
    cmbCYear.Text = cmbYear.Text
End Sub

Private Sub cmdAdd_Click()
    Call cAdd(frmLawyers)
    Call ClearValues(frmLawyers)
    
    Set Rs = Nothing
    Qry = "select * from Lawyer_Case_Det"
    'DataConnection
    Rs.Open Qry, cN, adOpenKeyset, adLockOptimistic
    Rs.AddNew
    f = True
End Sub

Private Sub cmdcancel_Click()
    Call cRefresh(frmLawyers)
    Call ClearValues(frmLawyers)
    flexCaseFee.Visible = False
    flexCaseFee.Clear
    flexCaseFee.FormatString = "Sno|Case Number |Court in which the case came up|Court Date  | Fee Received |Pay Mode"
    flexCaseFee.Top = 3000
    fraCFee.Top = 1200
    fraCFee.Visible = True
End Sub

Private Sub cmddel_Click()
On Error Resume Next
    Dim fdMsg As String
    If Trim(txtecode.Text) = "" Then
            cmdAdd.Enabled = False
    MsgBox "Invalid Entry", vbInformation + vbOKOnly, "Invalid Selection"
            cmdsave.Enabled = False
            cmdview.Enabled = True
            cmddel.Enabled = False
            cmdview.SetFocus
                Exit Sub
    End If
    
fdMsg = MsgBox("Delete Faculty - -" & Trim(txtecode.Text), vbQuestion + vbYesNo, "Deletinf faculty->" & Trim(txtecode.Text))
    If fdMsg = vbYes Then
        fdSql = "delete from faculty_mast where F_Code='" & Trim(txtecode.Text) & "'"
        cN.Execute fdSql
        cmdview.Enabled = True
        cmdsave.Enabled = False
        cmdAdd.Enabled = True
        cmddel.Enabled = False
        Call ClearValues(frmfaculty)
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
    facultyrRpt.Show 1
End Sub
Private Sub vAdd(frm As String)
Select Case frm
Case "frmfaculty"
    frmfaculty.cmdAdd.Enabled = True
    frmfaculty.cmdAdd.SetFocus
        Exit Sub
End Select

End Sub
Private Sub cmdsave_Click()

Call cSave(frmLawyers)
'If f = True And Trim(txtename.Text) = "" Then
'    cmdAdd.Enabled = True
'    MsgBox "Invalid Entry", vbInformation + vbOKOnly, "Enter Values"
'    cmdsave.Enabled = False
'    cmdAdd.SetFocus
'        Exit Sub
'End If
    
If f = False Then
    Set Rs = Nothing
    Qry = "select * from Lawyer_Case_Det where year = '" & cmbYear.Text & "'"
    Rs.Open Qry, cN, adOpenKeyset, adLockOptimistic

    Rs("Case_List_Stat") = IIf(optListYes.Value = True, "Yes", "No")
    Rs("Cause_List_Stat") = IIf(chkChList.Value = Checked, "Yes", "No")
    Rs("News_Paper_Stat") = IIf(chkNewsPaper.Value = Checked, "Yes", "No")
    Rs("Rec_Client_Stat") = IIf(chkRecClients.Value = Checked, "Yes", "No")
    Rs("Court_Stat") = IIf(chkCourts.Value = Checked, "Yes", "No")
    Rs("Civ_Munsiff_Amt") = IIf(chkMunsiff.Value = Checked, txtMunsiff.Text, "")
    Rs("Civ_CivJudges_Amt") = IIf(chkCivilJudges.Value = Checked, txtCivilJudges.Text, "")
    Rs("Civ_DistJudges_Amt") = IIf(chkDistJudges.Value = Checked, txtDistJudges.Text, "")
    Rs("Civ_HighCourt_Amt") = IIf(chkHighCourt.Value = Checked, txtHighCourt.Text, "")
    Rs("Civ_SupCourt_Amt") = IIf(chkSupremeCourt.Value = Checked, txtSupremeCourt.Text, "")
    Rs("Crp_Megistrates_Amt") = IIf(chkMegistrate.Value = Checked, txtMegistrate.Text, "")
    Rs("Crp_DistSessJudge_Amt") = IIf(chkDistSessJudges.Value = Checked, txtDistSessJudges.Text, "")
    Rs("Crp_HighCourt_Amt") = IIf(chkCrHighCourt.Value = Checked, txtCrHighCourt.Text, "")
    Rs("Crp_SupCourt_Amt") = IIf(chkCrSupCourt.Value = Checked, txtCrSupCourt.Text, "")
    Rs("Spe_Lab_Trib_Amt") = IIf(chkLabTrib.Value = Checked, txtLabTrib.Text, "")
    Rs("Spe_IT_Trib_Amt") = IIf(chkITTribunal.Value = Checked, txtITTribunal.Text, "")
    Rs("Spe_ST_Trib_Amt") = IIf(chkSTTribunal.Value = Checked, txtSTTribunal.Text, "")
    Rs("Spe_Adm_Trib_Amt") = IIf(chkAdmTribunal.Value = Checked, txtAdmTribunal.Text, "")
    Rs("Spe_RentCont_Trib_Amt") = IIf(chkRentControl.Value = Checked, txtRentControl.Text, "")
    Rs("Spe_Opt_Name1") = IIf(chkOpt1.Value = Checked, txtOptName1.Text, "")
    Rs("Spe_Opt1_Amt") = IIf(chkOpt1.Value = Checked, txtOpt1Amt.Text, "")
    Rs("Spe_Opt_Name2") = IIf(chkOpt2.Value = Checked, txtOptName2.Text, "")
    Rs("Spe_Opt2_Amt") = IIf(chkOpt2.Value = Checked, txtOpt2Amt.Text, "")
    Rs("Spe_Opt_Name3") = IIf(chkOpt3.Value = Checked, txtOptName3.Text, "")
    Rs("Spe_Opt3_Amt") = IIf(chkOpt3.Value = Checked, txtOpt3Amt, "")

Else
    Rs("year") = cmbYear.Text
    Rs("Case_List_Stat") = IIf(optListYes.Value = True, "Yes", "No")
    Rs("Cause_List_Stat") = IIf(chkChList.Value = Checked, "Yes", "No")
    Rs("News_Paper_Stat") = IIf(chkNewsPaper.Value = Checked, "Yes", "No")
    Rs("Rec_Client_Stat") = IIf(chkRecClients.Value = Checked, "Yes", "No")
    Rs("Court_Stat") = IIf(chkCourts.Value = Checked, "Yes", "No")
    Rs("Civ_Munsiff_Amt") = IIf(chkMunsiff.Value = Checked, txtMunsiff.Text, "")
    Rs("Civ_CivJudges_Amt") = IIf(chkCivilJudges.Value = Checked, txtCivilJudges.Text, "")
    Rs("Civ_DistJudges_Amt") = IIf(chkDistJudges.Value = Checked, txtDistJudges.Text, "")
    Rs("Civ_HighCourt_Amt") = IIf(chkHighCourt.Value = Checked, txtHighCourt.Text, "")
    Rs("Civ_SupCourt_Amt") = IIf(chkSupremeCourt.Value = Checked, txtSupremeCourt.Text, "")
    Rs("Crp_Megistrates_Amt") = IIf(chkMegistrate.Value = Checked, txtMegistrate.Text, "")
    Rs("Crp_DistSessJudge_Amt") = IIf(chkDistSessJudges.Value = Checked, txtDistSessJudges.Text, "")
    Rs("Crp_HighCourt_Amt") = IIf(chkCrHighCourt.Value = Checked, txtCrHighCourt.Text, "")
    Rs("Crp_SupCourt_Amt") = IIf(chkCrSupCourt.Value = Checked, txtCrSupCourt.Text, "")
    Rs("Spe_Lab_Trib_Amt") = IIf(chkLabTrib.Value = Checked, txtLabTrib.Text, "")
    Rs("Spe_IT_Trib_Amt") = IIf(chkITTribunal.Value = Checked, txtITTribunal.Text, "")
    Rs("Spe_ST_Trib _Amt") = IIf(chkSTTribunal.Value = Checked, txtSTTribunal.Text, "")
    Rs("Spe_Adm_Trib_Amt") = IIf(chkAdmTribunal.Value = Checked, txtAdmTribunal.Text, "")
    Rs("Spe_RentCont_Trib_Amt") = IIf(chkRentControl.Value = Checked, txtRentControl.Text, "")
    Rs("Spe_Opt_Name1") = IIf(chkOpt1.Value = Checked, txtOptName1.Text, "")
    Rs("Spe_Opt1_Amt") = IIf(chkOpt1.Value = Checked, txtOpt1Amt.Text, "")
    Rs("Spe_Opt_Name2") = IIf(chkOpt2.Value = Checked, txtOptName2.Text, "")
    Rs("Spe_Opt2_Amt") = IIf(chkOpt2.Value = Checked, txtOpt2Amt.Text, "")
    Rs("Spe_Opt_Name3") = IIf(chkOpt3.Value = Checked, txtOptName3.Text, "")
    Rs("Spe_Opt3_Amt") = IIf(chkOpt3.Value = Checked, txtOpt3Amt, "")


    End If




Confirm
If msg = vbYes Then

    Rs.Update
    cmdAdd.Enabled = True
Else
    Rs.CancelUpdate
End If
caseCourt
End Sub
Private Sub caseCourt()
Dim cIc As Integer
Dim cSql1 As String
Set cRs = Nothing
    cSQl = "Select * from Case_Incourt_Det"
    cRs.Open cSQl, cN, adOpenKeyset, adLockOptimistic
With flexCaseFee
If f = True Then
    
        cRs.AddNew
        cRs("Year") = cmbYear.Text
        cRs("Case_No") = cmbCaseNo.Text
        cRs("Court_Cs_Name") = cmbCourt.Text
        cRs("cDate") = mskCtDate.Text
        cRs("Fee_Rec") = txtFee.Text
        cRs("Pay_Type") = cmbPType.Text
        Confirm
            If msg = vbYes Then
                cRs.Update
            Else
                cRs.CancelUpdate
            End If
    
ElseIf f = False Then
    For cIc = 1 To .Rows - 1
        Set cRs = Nothing

    cSQl = "Update Case_Incourt_Det  set Pay_Type  = '" & .TextMatrix(cIc, 5) & "' where case_No= '" & .TextMatrix(cIc, 1) & "' and Court_Cs_Name = '" & .TextMatrix(cIc, 2) & "' and cDate= '" & Trim(.TextMatrix(cIc, 3)) & "' and case_no ='" & .TextMatrix(cIc, 1) & "'"
    cSql1 = "Update Case_Incourt_Det  set Fee_Rec = " & Val(.TextMatrix(cIc, 4)) & " where case_No= '" & .TextMatrix(cIc, 1) & "' and Court_Cs_Name = '" & .TextMatrix(cIc, 2) & "' and cDate= '" & Trim(.TextMatrix(cIc, 3)) & "' and case_no ='" & .TextMatrix(cIc, 1) & "'"
    
        Confirm
            If msg = vbYes Then
                cN.Execute cSQl
                cN.Execute cSql1
            Else
                Exit Sub
            End If
  Next cIc
End If
End With


End Sub
Private Sub cmdview_Click()
    Call cView(frmLawyers)
    qTable = "Lawyer_Case_Det"
    cngForm = "frmLawyers"
    frmLov.Show
End Sub

Private Sub Check1_Click()

End Sub

Private Sub cheExpCl_Click()
   
End Sub

Private Sub chkAnsScripts_Click()
    If chkAnsScripts.Value = Checked Then
        txtAnsScriptsAmt.Visible = True
    ElseIf chkAnsScripts.Value = Unchecked Then
        txtAnsScriptsAmt.Visible = False
    End If
End Sub

Private Sub chkAutonomous_Click()
    If chkAutonomous.Value = Checked Then
         txtAutAmt.Visible = True
    ElseIf chkAutonomous.Value = Unchecked Then
            txtAutAmt.Visible = False
    End If
End Sub

Private Sub chkClerkFee_Click()
    If chkClerkFee.Value = Checked Then
        txtClrFee.Visible = True
    ElseIf chkClerkFee.Value = Unchecked Then
        txtClrFee.Visible = False
    End If
End Sub

Private Sub chkCommisioner_Click()
    If chkCommisioner.Value = Checked Then
        txtCommisioner.Visible = True
    ElseIf chkCommisioner.Value = Unchecked Then
        txtCommisioner.Visible = False
    End If

End Sub

Private Sub chkCorp_Click()
    If chkCorp.Value = Checked Then
        txtCorp.Visible = True
    ElseIf chkCorp.Value = Unchecked Then
        txtCorp.Visible = False
    End If
End Sub

Private Sub chkDebenture_Click()
    If chkDebenture.Value = Checked Then
        txtDebenture.Visible = True
    ElseIf chkDebenture.Value = Unchecked Then
        txtDebenture.Visible = False
   End If

End Sub

Private Sub chkDepBank_Click()
    If chkDepBank.Value = Checked Then
        txtDepBankAmt.Visible = True
    ElseIf chkDepBank.Value = Unchecked Then
        txtDepBankAmt.Visible = False
    End If
End Sub

Private Sub chkExpCl_Click()
     If chkExpCl.Value = Checked Then
        txtClExp.Visible = True
    ElseIf chkExpCl.Value = Unchecked Then
        txtClExp.Visible = False
    End If
End Sub

Private Sub chkFloatCompany_Click()
    If chkFloatCompany.Value = Checked Then
        txtFloatCompany.Visible = True
        
    ElseIf chkFloatCompany.Value = Unchecked Then
        txtFloatCompany.Visible = False
        
    End If
End Sub

Private Sub chkFreshEqty_Click()
    If chkFreshEqty.Value = Checked Then
        txtFreshEqty.Visible = True
    ElseIf chkFreshEqty.Value = Unchecked Then
        txtFreshEqty.Visible = False
   End If

End Sub

Private Sub chkLiquidator_Click()
    If chkLiquidator.Value = Checked Then
        txtLiquidator.Visible = True
    ElseIf chkLiquidator.Value = Unchecked Then
        txtLiquidator.Visible = False
    End If
End Sub

Private Sub chkNegCompany_Click()
    If chkNegCompany.Value = Checked Then
        txtNegCompany.Visible = True
    ElseIf chkNegCompany.Value = Unchecked Then
        txtNegCompany.Visible = False
   End If
End Sub

Private Sub chkOtherRet_Click()
    If chkOtherRet.Value = Checked Then
        txtOretName.Visible = True
        txtOtherAmt.Visible = True
    ElseIf chkOtherRet.Value = Unchecked Then
        txtOretName.Visible = False
        txtOtherAmt.Visible = False
    End If
End Sub

Private Sub chkPartLect_Click()
    If chkPartLect.Value = Checked Then
        txtPartLectAmt.Visible = True
    ElseIf chkPartLect.Value = Unchecked Then
        txtPartLectAmt.Visible = False
    End If
End Sub

Private Sub chkRealEstate_Click()
    If chkRealEstate.Value = Checked Then
        txtRealEstateAmt.Visible = True
    ElseIf chkRealEstate.Value = Unchecked Then
        txtRealEstateAmt.Visible = False
    End If
End Sub

Private Sub chkReceiver_Click()
    If chkReceiver.Value = Checked Then
        txtReceiver.Visible = True
    ElseIf chkReceiver.Value = Unchecked Then
        txtReceiver.Visible = False
    End If
End Sub

Private Sub chkSelfFee_Click()
    If chkSelfFee.Value = Checked Then
        txtSelfFee.Visible = True
    ElseIf chkSelfFee.Value = Unchecked Then
        txtSelfFee.Visible = False
    End If
End Sub

Private Sub chkSrAdvocateFee_Click()
    If chkSrAdvocateFee.Value = Checked Then
        txtSrAdvFee.Visible = True
    ElseIf chkSrAdvocateFee.Value = Unchecked Then
        txtSrAdvFee.Visible = False
    End If
End Sub

Private Sub chkTrustBoard_Click()
   If chkTrustBoard.Value = Checked Then
        txtTBoard.Visible = True
    ElseIf chkTrustBoard.Value = Unchecked Then
        txtTBoard.Visible = False
    End If
End Sub

Private Sub chkUnderwriting_Click()
       If chkUnderwriting.Value = Checked Then
        txtUnderwriting.Visible = True
    ElseIf chkUnderwriting.Value = Unchecked Then
        txtUnderwriting.Visible = False
    End If
End Sub

Private Sub Combo1_Change()

End Sub

Private Sub Delete_Click()
    clAll
    With flexCaseFee
        .RemoveItem .Row
        cmbPType.Visible = False
        cmbCaseNo.Visible = False
    End With
    cRno = cRno - 1
End Sub

Private Sub flexCaseFee_KeyPress(KeyAscii As Integer)
On Error Resume Next
    With flexCaseFee
        If KeyAscii = vbKeyBack Then
                .Text = Left(.TextMatrix(.Row, .Col), (Len(.TextMatrix(.Row, .Col)) - 1))
        ElseIf KeyAscii = 13 Then
                '.Rows = .Rows + 1
                '.Row = .Row + 1
                .TextMatrix(.Row, 0) = .Row
'            If .Rows > 11 Then
'                 cmbPType.Top = .Top + (11 * 330)
'                 cmbCaseNo.Top = .Top + (11 * 330)
'                 mskCtDate.Top = .Top + (11 * 330)
'                 txtFee.Top = .Top + (11 * 330)
'                 cmbCourt.Top = .Top + (11 * 330)
'
'                GoTo 15
'            End If
'                cmbCaseNo.Top = .Top + Val(.Row) * 330
'                cmbCourt.Top = .Top + Val(.Row) * 330
'                mskCtDate.Top = .Top + Val(.Row) * 330
'                txtFee.Top = .Top + Val(.Row) * 330
'                cmbPType.Top = .Top + Val(.Row) * 330
'15
'                cmbPType.Visible = True
'                cmbCaseNo.Visible = True
'                mskCtDate.Visible = True
'                txtFee.Visible = True
'                cmbCourt.Visible = True
'                cmbCaseNo.SetFocus
                

                .Col = 1

       
          Else
            
            .Text = .Text & Chr(KeyAscii)
        End If
    End With
If Err Then
    MsgBox Err.Description
End If
End Sub

Private Sub flexCaseFee_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
'If Button = 2 Then
'    frmLawyers.PopupMenu Menu
'End If
End Sub
Private Sub clAll()
        cmbCaseNo.Visible = False
        cmbCourt.Visible = False
        mskCtDate.Visible = False
        txtFee.Visible = False
        cmbPType.Visible = False
End Sub

Private Sub flexCaseFee_RowColChange()
On Error Resume Next
        Dim bVal As String
        Dim ic As Integer
    With flexCaseFee
    .Row = .Row
      
'    If .Col = 1 Then
'        cmbCaseNo.Visible = True
'        cmbCourt.Visible = False
'        mskCtDate.Visible = False
'        txtFee.Visible = False
'        cmbPType.Visible = False
'    ElseIf .Col = 2 Then
'        cmbCaseNo.Visible = False
'        cmbCourt.Visible = True
'        mskCtDate.Visible = False
'        txtFee.Visible = False
'        cmbPType.Visible = False
'
'    ElseIf .Col = 3 Then
'        cmbCaseNo.Visible = False
'        cmbCourt.Visible = False
'        mskCtDate.Visible = True
'        txtFee.Visible = False
'        cmbPType.Visible = False
'        mskCtDate.SetFocus
'    ElseIf .Col = 4 Then
'        cmbCaseNo.Visible = False
'        cmbCourt.Visible = False
'        mskCtDate.Visible = False
'        txtFee.Visible = True
'        cmbPType.Visible = False
'        txtFee.SetFocus
'    ElseIf .Col = 6 Then
'        cmbCaseNo.Visible = False
'        cmbCourt.Visible = False
'        mskCtDate.Visible = False
'        txtFee.Visible = False
'        cmbPType.Visible = True
'        cmbPType.SetFocus
'    ElseIf .Col = 1 Then
'        cmbCaseNo.Visible = True
'        cmbCaseNo.SetFocus
'    End If
'
'        .TextMatrix(1, 0) = 1
'        .TextMatrix(.Row, 0) = .Row
'        If .Row > 11 Then
'                 cmbCaseNo.Top = .Top + (11 * 330)
'                 cmbCourt.Top = .Top + (11 * 330)
'                 mskCtDate.Top = .Top + (11 * 330)
'                 txtFee.Top = .Top + (11 * 330)
'                 cmbPType.Top = .Top + (11 * 330)
'                GoTo 25
'            End If
'        cmbPType.Visible = True
'        cmbCaseNo.Visible = True
'                cmbCaseNo.Top = Val(flexCaseFee.Row) * 330 + 850
'                cmbCourt.Top = Val(flexCaseFee.Row) * 330 + 850
'                mskCtDate.Top = Val(flexCaseFee.Row) * 330 + 850
'                txtFee.Top = Val(flexCaseFee.Row) * 330 + 850
'                cmbPType.Top = Val(flexCaseFee.Row) * 330 + 850
'
'25
'
'
   End With

End Sub

Private Sub flexCaseFee_SelChange()
Dim rowNo As Integer
    rowNo = Val(flexCaseFee.Row)
With cmbPType
    If flexCaseFee.Col = 5 Then
        'cmbPType.Visible = True
        'cmbPType.Left = flexCaseFee.CellLeft
       ' cmbPType.SetFocus
     Else
        'cmbPType.Visible = False
        Exit Sub
    End If
End With
End Sub

Private Sub Form_Load()
    nStr = "0123456789."
    DataConnection
    flexCaseFee.TextMatrix(1, 0) = 1
    ssTabProf.Tab = 0
    Call Main_Name("Lawyers Details")

End Sub
Private Sub cno()
If cSt = True Then GoTo 33

Set csRs = Nothing
csSql = "Select * from Case_Master"
csRs.Open csSql, cN, adOpenKeyset, adLockOptimistic
If csRs.RecordCount <> 0 Then
    For i = 1 To csRs.RecordCount
        cmbCaseNo.AddItem csRs("case_no")
    Next
    cSt = True
End If
33

End Sub
Private Sub txtename_LostFocus()
    txtename.Text = StrConv(txtename.Text, vbProperCase)
End Sub

Private Sub Frame1_DragDrop(Source As Control, X As Single, Y As Single)

End Sub

Private Sub optAmNo_Click()
    If optAmNo.Value = True Then
        fraFeeDisp.Visible = False
    End If
End Sub

Private Sub optAmYes_Click()
    If optAmYes.Value = True Then
        fraFeeDisp.Visible = True
    End If
    
End Sub

Private Sub optAsstNo_Click()
    If optAsstNo.Value = True Then
        lblAsst.Visible = False
        txtDepAsstAmt.Visible = False
        fraDepAsset.Visible = False
    End If

End Sub

Private Sub optAsstYes_Click()
    If optAsstYes.Value = True Then
        lblAsst.Visible = True
        txtDepAsstAmt.Visible = True
        fraDepAsset.Visible = True
    End If
End Sub

Private Sub optIntNo_Click()
    If optIntNo.Value = True Then
        txtIntDebAmt.Visible = False
        fraIntdeb.Visible = False
    End If
End Sub

Private Sub optIntYes_Click()
    If optIntYes.Value = True Then
        txtIntDebAmt.Visible = True
        fraIntdeb.Visible = True
    End If
End Sub


Private Sub mskCtDate_LostFocus()
Dim dS As String
'If mskCtDate.Text = "(__-__-____)" Then GoTo 44
'    flexCaseFee.TextMatrix(flexCaseFee.Row, 3) = Mid(mskCtDate.Text, 2, Len(Trim(mskCtDate.Text)) - 2)
'44
'    flexCaseFee.Row = cRno
'    flexCaseFee.Col = 4
'    mskCtDate.Visible = False
'    txtFee.Visible = True
'    txtFee.SetFocus
End Sub

Private Sub txtFee_KeyPress(KeyAscii As Integer)
'If InStr(nStr, Chr(KeyAscii)) = 0 And Not KeyAscii = vbKeyBack Then
'    KeyAscii = 0
'    MsgBox "Enter Numeric Values", vbInformation, "Invalid Entry"
'Else
'    Exit Sub
'End If
End Sub

Private Sub txtFee_LostFocus()
'If txtFee.Text <> "" Then
'    flexCaseFee.TextMatrix(flexCaseFee.Row, 4) = txtFee.Text
'    flexCaseFee.Row = cRno
'    txtFee.Visible = False
'    txtFee.Text = ""
'    cmbPType.Visible = True
'    cmbPType.SetFocus
'End If
End Sub

