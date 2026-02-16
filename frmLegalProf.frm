VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmLegalProf 
   BackColor       =   &H00FFFF80&
   BorderStyle     =   1  'Fixed Single
   Caption         =   " Legal Profession"
   ClientHeight    =   6000
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   8970
   FillColor       =   &H80000014&
   Icon            =   "frmLegalProf.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6000
   ScaleWidth      =   8970
   StartUpPosition =   1  'CenterOwner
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
      Left            =   7800
      Picture         =   "frmLegalProf.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   135
      ToolTipText     =   "Student Fee  Report"
      Top             =   5280
      Width           =   975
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
      TabIndex        =   38
      Top             =   5400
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
      TabIndex        =   37
      Top             =   5400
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
      TabIndex        =   36
      Top             =   5400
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
      TabIndex        =   35
      Top             =   5400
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
      TabIndex        =   34
      Top             =   5400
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
      TabIndex        =   33
      Top             =   5400
      Width           =   1095
   End
   Begin TabDlg.SSTab ssTabProf 
      Height          =   5175
      Left            =   -120
      TabIndex        =   0
      Top             =   0
      Width           =   9135
      _ExtentX        =   16113
      _ExtentY        =   9128
      _Version        =   393216
      TabHeight       =   520
      BackColor       =   -2147483624
      ForeColor       =   16711680
      MouseIcon       =   "frmLegalProf.frx":0884
      TabCaption(0)   =   "Professional Details -   1"
      TabPicture(0)   =   "frmLegalProf.frx":08A0
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Shape2"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "fraInv"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "fraRec"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "fraRetainer"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "fraDiary"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "fraPro"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "cmbYear"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).ControlCount=   8
      TabCaption(1)   =   "Professional Details - 2"
      TabPicture(1)   =   "frmLegalProf.frx":0CF2
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Shape4"
      Tab(1).Control(1)=   "fraRem"
      Tab(1).Control(2)=   "fraDebtAbove"
      Tab(1).Control(3)=   "fraPayHeads"
      Tab(1).Control(4)=   "fraFeeDisp"
      Tab(1).Control(5)=   "fraFee"
      Tab(1).ControlCount=   6
      TabCaption(2)   =   "Professional Details - 3"
      TabPicture(2)   =   "frmLegalProf.frx":1144
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Shape5"
      Tab(2).Control(1)=   "fraMaintBooks"
      Tab(2).Control(2)=   "fraAppointed"
      Tab(2).Control(3)=   "fraAstsUsedProf"
      Tab(2).Control(4)=   "fraDepAsset"
      Tab(2).Control(5)=   "fraIntdeb"
      Tab(2).Control(6)=   "fraIntAc"
      Tab(2).ControlCount=   7
      Begin VB.ComboBox cmbYear 
         Height          =   315
         ItemData        =   "frmLegalProf.frx":1596
         Left            =   1320
         List            =   "frmLegalProf.frx":15C1
         TabIndex        =   137
         Text            =   " "
         ToolTipText     =   "Year"
         Top             =   480
         Width           =   1575
      End
      Begin VB.Frame fraIntAc 
         BackColor       =   &H80000018&
         BorderStyle     =   0  'None
         Caption         =   "Have you debited interest account ?"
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
         Height          =   615
         Left            =   -74760
         TabIndex        =   95
         Top             =   360
         Width           =   8775
         Begin VB.OptionButton optIntYes 
            BackColor       =   &H80000018&
            Caption         =   "&Yes"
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
            TabIndex        =   98
            Top             =   240
            Width           =   1215
         End
         Begin VB.OptionButton optIntNo 
            BackColor       =   &H80000018&
            Caption         =   "&No"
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
            Left            =   2280
            TabIndex        =   97
            Top             =   240
            Width           =   1215
         End
         Begin VB.TextBox txtIntDebAmt 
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   6120
            TabIndex        =   96
            Text            =   " "
            ToolTipText     =   " "
            Top             =   270
            Visible         =   0   'False
            Width           =   1680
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
            Index           =   7
            Left            =   6240
            TabIndex        =   142
            Top             =   0
            Width           =   1440
         End
         Begin VB.Label Label30 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Have you debited interest account ?"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   0
            TabIndex        =   127
            Top             =   0
            Width           =   2775
         End
         Begin VB.Label lblIntDebAmt 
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
            Left            =   5760
            TabIndex        =   112
            Top             =   240
            Visible         =   0   'False
            Width           =   180
         End
      End
      Begin VB.Frame fraIntdeb 
         BackColor       =   &H80000018&
         BorderStyle     =   0  'None
         Caption         =   "The loan taken for which ""Interest"" is debited related to profession ?"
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
         Height          =   735
         Left            =   -74760
         TabIndex        =   92
         Top             =   960
         Visible         =   0   'False
         Width           =   8775
         Begin VB.OptionButton optIntPNo 
            BackColor       =   &H80000018&
            Caption         =   "&No"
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
            Left            =   2280
            TabIndex        =   94
            Top             =   240
            Width           =   1215
         End
         Begin VB.OptionButton optIntPYes 
            BackColor       =   &H80000018&
            Caption         =   "&Yes"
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
            TabIndex        =   93
            Top             =   240
            Width           =   1215
         End
         Begin VB.Label Label31 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "The loan taken for which ""Interest"" is debited related to profession ?"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   0
            TabIndex        =   128
            Top             =   0
            Width           =   5370
         End
      End
      Begin VB.Frame fraDepAsset 
         BackColor       =   &H80000018&
         BorderStyle     =   0  'None
         Caption         =   "Have you claimed depreciation on assets"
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
         Height          =   735
         Left            =   -74760
         TabIndex        =   88
         Top             =   1695
         Width           =   8775
         Begin VB.OptionButton optAsstNo 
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
            Left            =   2280
            TabIndex        =   91
            Top             =   240
            Width           =   615
         End
         Begin VB.OptionButton optAsstYes 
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
            Left            =   360
            TabIndex        =   90
            Top             =   240
            Width           =   600
         End
         Begin VB.TextBox txtDepAsstAmt 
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   6240
            TabIndex        =   89
            Text            =   " "
            ToolTipText     =   " "
            Top             =   240
            Visible         =   0   'False
            Width           =   1680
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
            Index           =   6
            Left            =   6360
            TabIndex        =   141
            Top             =   0
            Width           =   1440
         End
         Begin VB.Label Label32 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Have you claimed depreciation on assets"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   0
            TabIndex        =   129
            Top             =   0
            Width           =   3150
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
            Left            =   5880
            TabIndex        =   111
            Top             =   240
            Width           =   180
         End
      End
      Begin VB.Frame fraAstsUsedProf 
         BackColor       =   &H80000018&
         BorderStyle     =   0  'None
         Caption         =   "Whether the above assets are used for professional activity ?"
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
         Height          =   735
         Left            =   -74760
         TabIndex        =   85
         Top             =   2400
         Visible         =   0   'False
         Width           =   8775
         Begin VB.OptionButton optAsstPYes 
            BackColor       =   &H80000018&
            Caption         =   "&Yes"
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
            TabIndex        =   87
            Top             =   240
            Width           =   1215
         End
         Begin VB.OptionButton optAsstPNo 
            BackColor       =   &H80000018&
            Caption         =   "&No"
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
            Left            =   2280
            TabIndex        =   86
            Top             =   240
            Width           =   1215
         End
         Begin VB.Label Label33 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Whether the above assets are used for professional activity ?"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   0
            TabIndex        =   130
            Top             =   0
            Width           =   4725
         End
      End
      Begin VB.Frame fraAppointed 
         BackColor       =   &H80000018&
         BorderStyle     =   0  'None
         Caption         =   "Have you been appinted as "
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
         Height          =   1215
         Left            =   -74760
         TabIndex        =   77
         Top             =   3120
         Width           =   8775
         Begin VB.TextBox txtLiquidator 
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   2400
            TabIndex        =   83
            Text            =   " "
            ToolTipText     =   " "
            Top             =   480
            Visible         =   0   'False
            Width           =   1680
         End
         Begin VB.TextBox txtReceiver 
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   2400
            TabIndex        =   82
            Text            =   " "
            ToolTipText     =   " "
            Top             =   840
            Visible         =   0   'False
            Width           =   1680
         End
         Begin VB.CheckBox chkCommisioner 
            BackColor       =   &H80000018&
            Caption         =   "Commissioner"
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
            TabIndex        =   81
            Top             =   480
            Width           =   1695
         End
         Begin VB.CheckBox chkReceiver 
            BackColor       =   &H80000018&
            Caption         =   "Receiver"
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
            Left            =   360
            TabIndex        =   80
            Top             =   840
            Width           =   1575
         End
         Begin VB.CheckBox chkLiquidator 
            BackColor       =   &H80000018&
            Caption         =   "Liquidator"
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
            Left            =   360
            TabIndex        =   79
            Top             =   480
            Width           =   1575
         End
         Begin VB.TextBox txtCommisioner 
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   6360
            TabIndex        =   78
            Text            =   " "
            ToolTipText     =   " "
            Top             =   480
            Visible         =   0   'False
            Width           =   1680
         End
         Begin VB.Label Label34 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Have you been appinted as "
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   0
            TabIndex        =   131
            Top             =   0
            Width           =   2115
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
            Index           =   2
            Left            =   6480
            TabIndex        =   116
            Top             =   240
            Width           =   1440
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
            Left            =   6000
            TabIndex        =   115
            Top             =   480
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
            Left            =   2040
            TabIndex        =   114
            Top             =   840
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
            Left            =   2040
            TabIndex        =   113
            Top             =   480
            Width           =   180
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
            Index           =   3
            Left            =   2520
            TabIndex        =   84
            Top             =   240
            Width           =   1440
         End
      End
      Begin VB.Frame fraMaintBooks 
         BackColor       =   &H80000018&
         BorderStyle     =   0  'None
         Caption         =   "Are you maintaining "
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
         Left            =   -74760
         TabIndex        =   72
         Top             =   4305
         Width           =   8775
         Begin VB.CheckBox chkJournals 
            BackColor       =   &H80000018&
            Caption         =   "Journals"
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
            Left            =   4440
            TabIndex        =   76
            Top             =   560
            Width           =   1815
         End
         Begin VB.CheckBox chkClientLedger 
            BackColor       =   &H80000018&
            Caption         =   "ClientLedger"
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
            Height          =   330
            Left            =   360
            TabIndex        =   75
            Top             =   560
            Width           =   2295
         End
         Begin VB.CheckBox chkCashBook 
            BackColor       =   &H80000018&
            Caption         =   "Cash Book"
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
            Left            =   360
            TabIndex        =   74
            Top             =   240
            Width           =   1500
         End
         Begin VB.CheckBox chkBillRegister 
            BackColor       =   &H80000018&
            Caption         =   "Bill Register"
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
            Left            =   4440
            TabIndex        =   73
            Top             =   240
            Width           =   1815
         End
         Begin VB.Label Label35 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Are you maintaining "
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   0
            TabIndex        =   132
            Top             =   0
            Width           =   1680
         End
      End
      Begin VB.Frame fraFee 
         BackColor       =   &H80000018&
         BorderStyle     =   0  'None
         Caption         =   " Have you received any advance from the clients"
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
         Height          =   750
         Left            =   -74760
         TabIndex        =   69
         Top             =   360
         Width           =   8775
         Begin VB.OptionButton optAmYes 
            BackColor       =   &H80000018&
            Caption         =   "&Yes"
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
            TabIndex        =   71
            ToolTipText     =   " Advance ->Yes"
            Top             =   360
            Width           =   1215
         End
         Begin VB.OptionButton optAmNo 
            BackColor       =   &H80000018&
            Caption         =   "&No"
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
            Left            =   2280
            TabIndex        =   70
            ToolTipText     =   " Advance ->No"
            Top             =   360
            Width           =   1215
         End
         Begin VB.Label Label29 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Have you received any advance from the clients"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   0
            TabIndex        =   126
            Top             =   120
            Width           =   3690
         End
      End
      Begin VB.Frame fraFeeDisp 
         BackColor       =   &H80000018&
         BorderStyle     =   0  'None
         Height          =   1095
         Left            =   -74760
         TabIndex        =   58
         Top             =   1035
         Visible         =   0   'False
         Width           =   8655
         Begin VB.CheckBox chkExpCl 
            BackColor       =   &H80000018&
            Caption         =   "Expenses on behalf of Client"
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
            Left            =   4440
            TabIndex        =   66
            ToolTipText     =   "Expenses on behalf of client"
            Top             =   680
            Width           =   2400
         End
         Begin VB.TextBox txtClExp 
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   7320
            TabIndex        =   65
            Text            =   " "
            ToolTipText     =   "Expenses on behalf of client"
            Top             =   795
            Visible         =   0   'False
            Width           =   1200
         End
         Begin VB.CheckBox chkClerkFee 
            BackColor       =   &H80000018&
            Caption         =   "Clerkage and other charges"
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
            Left            =   4440
            TabIndex        =   64
            ToolTipText     =   "Clerical & Other Charges"
            Top             =   440
            Width           =   2520
         End
         Begin VB.TextBox txtClrFee 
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   7320
            TabIndex        =   63
            Text            =   " "
            ToolTipText     =   "Clerical & Other Charges"
            Top             =   440
            Visible         =   0   'False
            Width           =   1200
         End
         Begin VB.CheckBox chkSelfFee 
            BackColor       =   &H80000018&
            Caption         =   "Fee(Self)"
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
            Left            =   120
            TabIndex        =   62
            ToolTipText     =   "Fee(Self)"
            Top             =   675
            Value           =   2  'Grayed
            Width           =   1800
         End
         Begin VB.TextBox txtSelfFee 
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   2280
            TabIndex        =   61
            Text            =   " "
            ToolTipText     =   "Fee(Self)"
            Top             =   795
            Visible         =   0   'False
            Width           =   1200
         End
         Begin VB.CheckBox chkSrAdvocateFee 
            BackColor       =   &H80000018&
            Caption         =   "Senior Advocate"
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
            Left            =   120
            TabIndex        =   60
            ToolTipText     =   "Senior Advocate"
            Top             =   440
            Width           =   1680
         End
         Begin VB.TextBox txtSrAdvFee 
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   2280
            TabIndex        =   59
            Text            =   " "
            ToolTipText     =   "Senior Advocate"
            Top             =   440
            Visible         =   0   'False
            Width           =   1200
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
            Left            =   7080
            TabIndex        =   110
            Top             =   720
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
            Left            =   7080
            TabIndex        =   109
            Top             =   480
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
            Left            =   2040
            TabIndex        =   108
            Top             =   720
            Width           =   180
         End
         Begin VB.Label Label3 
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
            Left            =   2040
            TabIndex        =   107
            Top             =   480
            Width           =   180
         End
         Begin VB.Label lblfname 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Amount "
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
            Index           =   14
            Left            =   7320
            TabIndex        =   68
            Top             =   120
            Width           =   705
         End
         Begin VB.Label lblfname 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Amount "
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
            Index           =   13
            Left            =   2520
            TabIndex        =   67
            Top             =   120
            Width           =   705
         End
      End
      Begin VB.Frame fraPayHeads 
         BackColor       =   &H80000018&
         BorderStyle     =   0  'None
         Caption         =   "Have you paid the amount to the respective heads and accounts"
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
         Height          =   615
         Left            =   -74760
         TabIndex        =   55
         Top             =   3000
         Width           =   8775
         Begin VB.OptionButton optPHeadYes 
            BackColor       =   &H80000018&
            Caption         =   "&Yes"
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
            TabIndex        =   57
            ToolTipText     =   "Paid to Heads ->Yes"
            Top             =   360
            Width           =   1215
         End
         Begin VB.OptionButton optPHeadNo 
            BackColor       =   &H80000018&
            Caption         =   "&No"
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
            Left            =   2280
            TabIndex        =   56
            ToolTipText     =   "Paid to Heads ->No"
            Top             =   360
            Width           =   1215
         End
         Begin VB.Label Label27 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Have you paid the amount to the respective heads and accounts"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   0
            TabIndex        =   124
            Top             =   0
            Width           =   4905
         End
      End
      Begin VB.Frame fraDebtAbove 
         BackColor       =   &H80000018&
         BorderStyle     =   0  'None
         Caption         =   "Are you showing yourselfa as 'Debitor' for the above advance amount ?"
         BeginProperty Font 
            Name            =   "Trebuchet MS"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   -74760
         TabIndex        =   52
         Top             =   2325
         Width           =   8775
         Begin VB.OptionButton optDebAYes 
            BackColor       =   &H80000018&
            Caption         =   "&Yes"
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
            TabIndex        =   54
            ToolTipText     =   "Debt Above ->Yes"
            Top             =   360
            Width           =   1215
         End
         Begin VB.OptionButton optDebANo 
            BackColor       =   &H80000018&
            Caption         =   "&No"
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
            Left            =   2280
            TabIndex        =   53
            ToolTipText     =   "Debt Above ->No"
            Top             =   360
            Width           =   1215
         End
         Begin VB.Label Label26 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Are you showing yourselfa as 'Debitor' for the above advance amount ?"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   0
            TabIndex        =   123
            Top             =   0
            Width           =   5505
         End
      End
      Begin VB.Frame fraRem 
         BackColor       =   &H80000018&
         BorderStyle     =   0  'None
         Caption         =   "Have you received any remuneration for "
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
         Height          =   1455
         Left            =   -74760
         TabIndex        =   39
         Top             =   3600
         Width           =   8775
         Begin VB.TextBox txtFreshEqty 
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   7440
            TabIndex        =   49
            Text            =   " "
            ToolTipText     =   "Fresh Equity Share"
            Top             =   840
            Visible         =   0   'False
            Width           =   1200
         End
         Begin VB.TextBox txtDebenture 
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   7440
            TabIndex        =   48
            Text            =   " "
            ToolTipText     =   "Debenture Loan"
            Top             =   480
            Visible         =   0   'False
            Width           =   1200
         End
         Begin VB.TextBox txtNegCompany 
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   3000
            TabIndex        =   47
            Text            =   " "
            ToolTipText     =   "Negotiating Sale of interest from one group to other"
            Top             =   960
            Visible         =   0   'False
            Width           =   1200
         End
         Begin VB.TextBox txtFloatCompany 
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   3000
            TabIndex        =   46
            Text            =   " "
            ToolTipText     =   "Floating of a new company"
            Top             =   480
            Visible         =   0   'False
            Width           =   1200
         End
         Begin VB.CheckBox chkDebenture 
            BackColor       =   &H80000018&
            Caption         =   "Debenture Loan"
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
            Left            =   4560
            TabIndex        =   45
            ToolTipText     =   "Debenture Loan"
            Top             =   480
            Width           =   1815
         End
         Begin VB.CheckBox chkNegCompany 
            BackColor       =   &H80000018&
            Caption         =   "Negotiating sale of interest from one group to other"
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
            Height          =   615
            Left            =   120
            TabIndex        =   44
            ToolTipText     =   "Negotiating Sale of interest from one group to other"
            Top             =   840
            Width           =   2535
         End
         Begin VB.CheckBox chkFloatCompany 
            BackColor       =   &H80000018&
            Caption         =   "Floating of a new company"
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
            Left            =   120
            TabIndex        =   43
            ToolTipText     =   "Floating of a new company"
            Top             =   480
            Width           =   2415
         End
         Begin VB.CheckBox chkFreshEqty 
            BackColor       =   &H80000018&
            Caption         =   "Fresh Equity Share"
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
            Left            =   4560
            TabIndex        =   42
            ToolTipText     =   "Fresh Equity Share"
            Top             =   840
            Width           =   1815
         End
         Begin VB.TextBox txtUnderwriting 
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   7440
            TabIndex        =   41
            Text            =   " "
            ToolTipText     =   "Underwriting"
            Top             =   1200
            Visible         =   0   'False
            Width           =   1200
         End
         Begin VB.CheckBox chkUnderwriting 
            BackColor       =   &H80000018&
            Caption         =   "Underwriting"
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
            Left            =   4560
            TabIndex        =   40
            ToolTipText     =   "Underwriting"
            Top             =   1200
            Width           =   1695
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
            Left            =   2640
            TabIndex        =   134
            Top             =   960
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
            Left            =   2640
            TabIndex        =   133
            Top             =   480
            Width           =   180
         End
         Begin VB.Label Label28 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Have you received any remuneration for "
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   0
            TabIndex        =   125
            Top             =   0
            Width           =   3195
         End
         Begin VB.Label Label25 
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
            Left            =   7200
            TabIndex        =   122
            Top             =   1200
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
            Left            =   7200
            TabIndex        =   121
            Top             =   840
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
            Left            =   7200
            TabIndex        =   120
            Top             =   480
            Width           =   180
         End
         Begin VB.Label lblfname 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Amount "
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
            Index           =   0
            Left            =   7680
            TabIndex        =   51
            Top             =   160
            Width           =   705
         End
         Begin VB.Label lblfname 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Amount "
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
            Index           =   1
            Left            =   3240
            TabIndex        =   50
            Top             =   165
            Width           =   705
         End
      End
      Begin VB.Frame fraPro 
         BackColor       =   &H80000018&
         BorderStyle     =   0  'None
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
         Height          =   1095
         Left            =   360
         TabIndex        =   27
         Top             =   720
         Width           =   5295
         Begin VB.OptionButton optLawyer 
            BackColor       =   &H80000018&
            Caption         =   "Lawyer / Councel"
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
            Left            =   0
            TabIndex        =   32
            ToolTipText     =   "Lawyer/Council"
            Top             =   480
            Width           =   1815
         End
         Begin VB.OptionButton optSolicitor 
            BackColor       =   &H80000018&
            Caption         =   "Solicitor"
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
            Left            =   0
            TabIndex        =   31
            ToolTipText     =   "Solicitor"
            Top             =   840
            Width           =   1815
         End
         Begin VB.OptionButton optAdvocateRec 
            BackColor       =   &H80000018&
            Caption         =   "Advocate on record"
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
            Left            =   2040
            TabIndex        =   30
            ToolTipText     =   "Advocate on record"
            Top             =   360
            Width           =   1815
         End
         Begin VB.OptionButton optAdvocate 
            BackColor       =   &H80000018&
            Caption         =   "Advocate other than Sr Advocate"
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
            Left            =   2040
            TabIndex        =   29
            ToolTipText     =   "Advocate other than Sr Advocate"
            Top             =   600
            Width           =   2895
         End
         Begin VB.OptionButton optSrAdvocate 
            BackColor       =   &H80000018&
            Caption         =   "Senior Advocate"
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
            Left            =   2040
            TabIndex        =   28
            ToolTipText     =   "Senior Advocate"
            Top             =   840
            Width           =   2895
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Are You"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   0
            TabIndex        =   136
            Top             =   120
            Width           =   645
         End
      End
      Begin VB.Frame fraDiary 
         BackColor       =   &H80000018&
         Caption         =   "Do you maintain diary ?"
         ForeColor       =   &H00000000&
         Height          =   855
         Left            =   6000
         TabIndex        =   24
         Top             =   840
         Width           =   2055
         Begin VB.OptionButton optYes 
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
            Left            =   120
            TabIndex        =   26
            Top             =   480
            Width           =   600
         End
         Begin VB.OptionButton optNo 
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
            Left            =   1080
            TabIndex        =   25
            Top             =   480
            Width           =   615
         End
      End
      Begin VB.Frame fraRetainer 
         BackColor       =   &H80000018&
         BorderStyle     =   0  'None
         Caption         =   "Are you a retainer to the following"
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
         Height          =   1215
         Left            =   360
         TabIndex        =   14
         Top             =   1815
         Width           =   8655
         Begin VB.CheckBox chkCorp 
            BackColor       =   &H80000018&
            Caption         =   "Corporate Sector"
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
            TabIndex        =   23
            ToolTipText     =   "Corporate Sector"
            Top             =   480
            Width           =   2175
         End
         Begin VB.CheckBox chkAutonomous 
            BackColor       =   &H80000018&
            Caption         =   "Autonomous Institution"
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
            TabIndex        =   22
            ToolTipText     =   "Autonomous Institution"
            Top             =   840
            Width           =   2295
         End
         Begin VB.CheckBox chkTrustBoard 
            BackColor       =   &H80000018&
            Caption         =   "Trust Board"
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
            TabIndex        =   21
            ToolTipText     =   "Trust Board"
            Top             =   480
            Width           =   2055
         End
         Begin VB.CheckBox chkOtherRet 
            BackColor       =   &H80000018&
            Caption         =   "Other"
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
            TabIndex        =   20
            ToolTipText     =   "Other retainer"
            Top             =   840
            Width           =   855
         End
         Begin VB.TextBox txtOretName 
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   5220
            TabIndex        =   19
            Text            =   " "
            ToolTipText     =   " Retainer Name"
            Top             =   840
            Visible         =   0   'False
            Width           =   1600
         End
         Begin VB.TextBox txtCorp 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   2760
            TabIndex        =   18
            Text            =   " "
            ToolTipText     =   "Corporate Sector"
            Top             =   480
            Visible         =   0   'False
            Width           =   1250
         End
         Begin VB.TextBox txtAutAmt 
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   2760
            TabIndex        =   17
            Text            =   " "
            ToolTipText     =   "Autonomous Institution"
            Top             =   840
            Visible         =   0   'False
            Width           =   1250
         End
         Begin VB.TextBox txtTBoard 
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   7200
            TabIndex        =   16
            Text            =   " "
            ToolTipText     =   " Trust Board"
            Top             =   480
            Visible         =   0   'False
            Width           =   1245
         End
         Begin VB.TextBox txtOtherAmt 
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   7200
            TabIndex        =   15
            Text            =   " "
            ToolTipText     =   "Other  Retainer"
            Top             =   840
            Visible         =   0   'False
            Width           =   1250
         End
         Begin VB.Label lblfname 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Amount "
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
            Index           =   5
            Left            =   7320
            TabIndex        =   140
            Top             =   120
            Width           =   705
         End
         Begin VB.Label lblfname 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Amount "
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
            Index           =   4
            Left            =   3000
            TabIndex        =   139
            Top             =   120
            Width           =   705
         End
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Are you a retainer to the following"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   0
            TabIndex        =   117
            Top             =   0
            Width           =   2715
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
            Left            =   6960
            TabIndex        =   102
            Top             =   840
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
            Left            =   6960
            TabIndex        =   101
            Top             =   480
            Width           =   180
         End
         Begin VB.Label Label7 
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
            Left            =   2520
            TabIndex        =   100
            Top             =   840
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
            Left            =   2520
            TabIndex        =   99
            Top             =   480
            Width           =   180
         End
      End
      Begin VB.Frame fraRec 
         BackColor       =   &H80000018&
         BorderStyle     =   0  'None
         Caption         =   "Are you a receipt of remuneration as "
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
         Left            =   360
         TabIndex        =   9
         Top             =   3015
         Width           =   8655
         Begin VB.CheckBox chkPartLect 
            BackColor       =   &H80000018&
            Caption         =   "Part Time Lecturer ?"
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
            Left            =   120
            TabIndex        =   13
            ToolTipText     =   "Part Time Lecturer"
            Top             =   600
            Width           =   1935
         End
         Begin VB.TextBox txtPartLectAmt 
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   2760
            TabIndex        =   12
            Text            =   " "
            ToolTipText     =   "Part Time Lecturer"
            Top             =   600
            Visible         =   0   'False
            Width           =   1250
         End
         Begin VB.CheckBox chkAnsScripts 
            BackColor       =   &H80000018&
            Caption         =   "Value of answer scripts ?"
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
            Left            =   4440
            TabIndex        =   11
            ToolTipText     =   "Value of answer scripts"
            Top             =   480
            Width           =   2295
         End
         Begin VB.TextBox txtAnsScriptsAmt 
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   7200
            TabIndex        =   10
            Text            =   " "
            ToolTipText     =   "Value of answer scripts"
            Top             =   600
            Visible         =   0   'False
            Width           =   1250
         End
         Begin VB.Label Label21 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Are you a receipt of remuneration as "
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   0
            TabIndex        =   118
            Top             =   0
            Width           =   2925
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
            Left            =   2520
            TabIndex        =   104
            Top             =   600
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
            Left            =   6960
            TabIndex        =   103
            Top             =   600
            Width           =   180
         End
      End
      Begin VB.Frame fraInv 
         BackColor       =   &H80000018&
         BorderStyle     =   0  'None
         Caption         =   "Have you Purchased or Invested in "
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
         Height          =   1095
         Left            =   360
         TabIndex        =   4
         Top             =   4005
         Width           =   8655
         Begin VB.TextBox txtRealEstateAmt 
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   2760
            TabIndex        =   8
            Text            =   " "
            ToolTipText     =   "Real Estate"
            Top             =   720
            Visible         =   0   'False
            Width           =   1250
         End
         Begin VB.CheckBox chkRealEstate 
            BackColor       =   &H80000018&
            Caption         =   "Real Estate ?"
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
            Left            =   120
            TabIndex        =   7
            ToolTipText     =   "Real Estate"
            Top             =   720
            Width           =   1815
         End
         Begin VB.TextBox txtDepBankAmt 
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   7200
            TabIndex        =   6
            Text            =   " "
            ToolTipText     =   "Deposit in Bank"
            Top             =   720
            Visible         =   0   'False
            Width           =   1250
         End
         Begin VB.CheckBox chkDepBank 
            BackColor       =   &H80000018&
            Caption         =   "Deposits in Bank ?"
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
            Left            =   4440
            TabIndex        =   5
            ToolTipText     =   "Deposit in Bank"
            Top             =   720
            Width           =   1815
         End
         Begin VB.Label Label22 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Have you Purchased or Invested in "
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   0
            TabIndex        =   119
            Top             =   0
            Width           =   2730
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
            Left            =   6960
            TabIndex        =   106
            Top             =   720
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
            Left            =   2520
            TabIndex        =   105
            Top             =   720
            Width           =   180
         End
      End
      Begin VB.Label Label2 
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
         Left            =   480
         TabIndex        =   138
         Top             =   480
         Width           =   375
      End
      Begin VB.Shape Shape5 
         BackColor       =   &H80000018&
         BackStyle       =   1  'Opaque
         Height          =   4815
         Left            =   -74880
         Top             =   360
         Width           =   9015
      End
      Begin VB.Shape Shape4 
         BackColor       =   &H80000018&
         BackStyle       =   1  'Opaque
         Height          =   4815
         Left            =   -74880
         Top             =   360
         Width           =   9015
      End
      Begin VB.Shape Shape2 
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00000000&
         FillColor       =   &H80000018&
         FillStyle       =   0  'Solid
         Height          =   4815
         Left            =   120
         Top             =   360
         Width           =   9015
      End
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00E0E0E0&
      BackStyle       =   1  'Opaque
      Height          =   540
      Left            =   240
      Shape           =   4  'Rounded Rectangle
      Top             =   5280
      Width           =   7380
   End
   Begin VB.Shape Shape3 
      BackColor       =   &H80000018&
      BackStyle       =   1  'Opaque
      Height          =   855
      Left            =   0
      Top             =   5160
      Width           =   9015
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
      Index           =   16
      Left            =   2040
      TabIndex        =   3
      Top             =   1200
      Width           =   1440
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
      Index           =   15
      Left            =   6360
      TabIndex        =   2
      Top             =   1200
      Width           =   1440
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
      TabIndex        =   1
      Top             =   0
      Width           =   1440
   End
End
Attribute VB_Name = "frmLegalProf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Dim fdSql As String
Dim Qry As String
Dim ProfName, DiaryStat, debtPay, debtFee As String

Private Sub cmbYear_GotFocus()
    year_Val
End Sub

Private Sub cmbYear_LostFocus()
If Trim(cmbYear.Text) <> "" Then
    yearLVal
    optLawyer.SetFocus
Else
    Exit Sub
End If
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
Dim lySql As String, lgMsg As String, yStat As Boolean
Set nRs = Nothing
lySql = "Select * from prof_Act_det where year='" & Trim(cmbYear.Text) & "'"
nRs.Open lySql, cN, adOpenKeyset

If nRs.RecordCount <> 0 Then
lgMsg = MsgBox("Record already exists", vbYesNo, "Do you want to update the values")
    If lgMsg = vbYes Then
      Call Leg_Values(cmbYear.Text)
    ElseIf lgMsg = vbNo Then
        cmbYear.Text = ""
        cmbYear.SetFocus
    End If
Else
    Exit Sub
End If
End Sub
Private Sub cmdAdd_Click()
    Call cAdd(frmLegalProf)
    Call ClearValues(frmLegalProf)
    
    Set Rs = Nothing
    Qry = "select * from prof_Act_Det"
    DataConnection
    Rs.Open Qry, cN, adOpenKeyset, adLockOptimistic
    Rs.AddNew
    f = True
End Sub

Private Sub cmdcancel_Click()
    Call cRefresh(frmLegalProf)
    Call ClearValues(frmLegalProf)
End Sub

Private Sub cmddel_Click()
On Error Resume Next
'    Dim fdMsg As String
'    If Trim(cmbYear.Text) = "" Then
'            cmdAdd.Enabled = False
'    MsgBox "Invalid Entry", vbInformation + vbOKOnly, "Invalid Selection"
'            cmdsave.Enabled = False
'            cmdview.Enabled = True
'            cmddel.Enabled = False
'            cmdview.SetFocus
'                Exit Sub
'    End If
'
''fdMsg = MsgBox("Delete Faculty - -" & Trim(txtecode.Text), vbQuestion + vbYesNo, "Deletinf faculty->" & Trim(txtecode.Text))
'    If fdMsg = vbYes Then
' '       fdSql = "delete from faculty_mast where F_Code='" & Trim(txtecode.Text) & "'"
'  '      cN.Execute fdSql
'        cmdview.Enabled = True
'        cmdsave.Enabled = False
'        cmdAdd.Enabled = True
'        cmddel.Enabled = False
'        Call ClearValues(frmLegalProf)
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
On Error Resume Next
If cmbYear.Text <> "" Then
    With ItEnvironment
        If .ItConnection.State = 0 Then
            .ItConnection.Open
            .Leg_Prof_Grouping Trim(cmbYear.Text)
            Leg_ProgRpt.Show 1
        ElseIf .ItConnection.State <> 0 Then
            .ItConnection.Close
            .ItConnection.Open
            .Leg_Prof_Grouping Trim(cmbYear.Text)
            Leg_ProgRpt.Show 1
        End If
    End With
Else
            cQry = "Leg_Prof"
             frmInvQry.lblHead.Caption = "Year"
             iDt = False
             frmInvQry.Show
End If

If Err Then
    MsgBox Err.Description
End If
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

If f = True And Trim(cmbYear.Text) = "" Then
    cmdAdd.Enabled = True
    MsgBox "Year Not Entered", vbInformation + vbOKOnly, "Invalid Entry"
    cmdsave.Enabled = False
    cmdAdd.SetFocus
        Exit Sub
End If

If optLawyer.Value = True Then
    ProfName = "Lawyer"
ElseIf optSolicitor.Value = True Then
    ProfName = "Solicitor"
ElseIf optAdvocateRec.Value = True Then
    ProfName = "Advocate on record"
ElseIf optSrAdvocate.Value = True Then
    ProfName = "Senior Advocate"
End If
If optYes.Value = True Then
    DiaryStat = "Yes"
ElseIf optNo.Value = True Then
    DiaryStat = "No"
End If
If optAmYes.Value = True Then
    debtPay = "Yes"
ElseIf optAmNo.Value = True Then
    debtPay = "No"
End If
If optDebAYes.Value = True Then
    debtFee = "Yes"
ElseIf optDebANo.Value = True Then
    debtFee = "No"
End If
Call cSave(frmLegalProf)

    
If f = False Then
    Set Rs = Nothing
    Qry = "select * from prof_Act_Det where year='" & cmbYear.Text & "'"
    Rs.Open Qry, cN, adOpenKeyset, adLockOptimistic
    Rs("Prof_Name") = ProfName
    Rs("Diary_stat") = DiaryStat
    Rs("Corp_Sect_Amt") = txtCorp.Text
    Rs("aut_inst_amt") = CDbl(txtAutAmt.Text)
    Rs("trust_board_amt") = txtTBoard.Text
    Rs("other_ret_name") = txtOretName.Text
    Rs("other_ret_amt") = txtOtherAmt.Text
    Rs("rem_part_lect_amt") = txtPartLectAmt.Text
    Rs("rem_ans_scripts_amt") = txtAnsScriptsAmt.Text
    Rs("inv_realestate_amt") = txtRealEstateAmt.Text
    Rs("dep_bank_amt") = txtDepBankAmt.Text
    Rs("fee_sr_adv") = txtSrAdvFee.Text
    Rs("fee_self") = txtSelfFee.Text
    Rs("fee_clerks") = txtClrFee.Text
    Rs("exp_onbe_cl") = txtClExp.Text
    Rs("debt_above_stat") = debtPay
    Rs("paid_resp_heads") = IIf(optPHeadYes.Value = True, "Yes", "No")
    Rs("float_cmpy_fee") = txtFloatCompany.Text
    Rs("nego_cmpy_fee") = txtNegCompany.Text
    Rs("debenture_loan") = txtDebenture.Text
    Rs("fresh_eqty_stock_amt") = txtFreshEqty.Text
    Rs("underwriting_amt") = txtUnderwriting.Text
    Rs("deb_int_amt") = IIf(optYes.Value = True, txtIntDebAmt.Text, "")
    Rs("loan_int_deb_stat") = IIf(optIntPYes.Value = True, "Yes", "No")
    If Rs("loan_int_deb_stat") = "Yes" Then
            Rs("dep_asset_amt") = txtDepAsstAmt.Text
    End If

    Rs("Asst_Prof_Act_stat") = IIf(optAsstPYes.Value = True, "Yes", "No")
    Rs("liq_amt") = txtLiquidator.Text
    Rs("Receive_Amt") = txtReceiver.Text
    Rs("commisioner_amt") = txtCommisioner.Text
    Rs("cash_book_stat") = IIf(chkClientLedger.Value = 1, "Yes", "No")
    Rs("client_ledger_stat") = IIf(chkClientLedger.Value = Checked, "Yes", "No")
    Rs("Bills_reg_stat") = IIf(chkBillRegister.Value = Checked, "Yes", "No")
    Rs("Journals_Stat") = IIf(chkJournals.Value = Checked, "Yes", "No")


Else
    Rs("year") = cmbYear.Text
    Rs("Prof_Name") = ProfName
    Rs("Diary_stat") = DiaryStat
    Rs("Corp_Sect_Amt") = txtCorp.Text
    Rs("aut_inst_amt") = CDbl(txtAutAmt.Text)
    Rs("trust_board_amt") = txtTBoard.Text
    Rs("other_ret_name") = txtOretName.Text
    Rs("other_ret_amt") = txtOtherAmt.Text
    Rs("rem_part_lect_amt") = txtPartLectAmt.Text
    Rs("rem_ans_scripts_amt") = txtAnsScriptsAmt.Text
    Rs("inv_realestate_amt") = txtRealEstateAmt.Text
    Rs("dep_bank_amt") = txtDepBankAmt.Text
    Rs("fee_sr_adv") = txtSrAdvFee.Text
    Rs("fee_self") = txtSelfFee.Text
    Rs("fee_clerks") = txtClrFee.Text
    Rs("exp_onbe_cl") = txtClExp.Text
    Rs("debt_above_stat") = debtPay
    Rs("paid_resp_heads") = IIf(optPHeadYes.Value = True, "Yes", "No")
    Rs("float_cmpy_fee") = txtFloatCompany.Text
    Rs("nego_cmpy_fee") = txtNegCompany.Text
    Rs("debenture_loan") = txtDebenture.Text
    Rs("fresh_eqty_stock_amt") = txtFreshEqty.Text
    Rs("underwriting_amt") = txtUnderwriting.Text
    Rs("deb_int_amt") = IIf(optYes.Value = True, txtIntDebAmt.Text, "")
    Rs("loan_int_deb_stat") = IIf(optIntPYes.Value = True, "Yes", "No")
    If Rs("loan_int_deb_stat") = "Yes" Then
            Rs("dep_asset_amt") = txtDepAsstAmt.Text
    End If

    Rs("Asst_Prof_Act_stat") = IIf(optAsstPYes.Value = True, "Yes", "No")
    Rs("liq_amt") = txtLiquidator.Text
    Rs("Receive_Amt") = txtReceiver.Text
    Rs("commisioner_amt") = txtCommisioner.Text
    Rs("cash_book_stat") = IIf(chkClientLedger.Value = 1, "Yes", "No")
    Rs("client_ledger_stat") = IIf(chkClientLedger.Value = Checked, "Yes", "No")
    Rs("Bills_reg_stat") = IIf(chkBillRegister.Value = Checked, "Yes", "No")
    Rs("Journals_Stat") = IIf(chkJournals.Value = Checked, "Yes", "No")

    
End If
Confirm
If msg = vbYes Then
    Rs.Update
    
Else
    Rs.CancelUpdate
End If
End Sub

Private Sub cmdview_Click()
    Call cView(frmLegalProf)
    qTable = "Prof_Act_Det"
    cngForm = "frmLegalProf"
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

Private Sub Command1_Click()
cmbYear.AddItem "2000"
End Sub

Private Sub Command2_Click()

End Sub

Private Sub Form_Load()
    ssTabProf.Tab = 0
nStr = "0123456789."
DataConnection
    Call Main_Name("Legal Profession")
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
    ElseIf optAmYes.Value = False Then
        fraFeeDisp.Visible = False
    End If
    
End Sub

Private Sub optAsstNo_Click()
    If optAsstNo.Value = True Then
       ' lblAsst.Visible = False
        txtDepAsstAmt.Visible = False
        fraAstsUsedProf.Visible = False
    End If

End Sub

Private Sub optAsstYes_Click()
    If optAsstYes.Value = True Then
       ' lblAsst.Visible = True
        txtDepAsstAmt.Visible = True
        fraAstsUsedProf.Visible = True
    End If
End Sub

Private Sub optDebANo_Click()
    If optDebANo.Value = True Then
        fraPayHeads.Visible = True
    ElseIf optDebANo.Value = False Then
        fraPayHeads.Visible = False
    End If
    
End Sub

Private Sub optDebAYes_Click()
    If optDebAYes.Value = True Then
        fraPayHeads.Visible = False
    ElseIf optDebAYes.Value = False Then
        fraPayHeads.Visible = True
    End If
End Sub

Private Sub optIntNo_Click()
    If optIntNo.Value = True Then
        txtIntDebAmt.Visible = False
        lblIntDebAmt.Visible = False
        fraIntdeb.Visible = False
    End If
End Sub

Private Sub optIntYes_Click()
    If optIntYes.Value = True Then
        lblIntDebAmt.Visible = True
        txtIntDebAmt.Visible = True
        fraIntdeb.Visible = True
    End If
End Sub


