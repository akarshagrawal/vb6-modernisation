VERSION 5.00
Begin VB.Form frmPersonal 
   BackColor       =   &H80000018&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Personal Details"
   ClientHeight    =   5130
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8910
   Icon            =   "frmPersonal.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5130
   ScaleWidth      =   8910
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
      Height          =   465
      Left            =   8040
      Picture         =   "frmPersonal.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   43
      Top             =   4560
      Width           =   735
   End
   Begin VB.TextBox txtDOB 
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
      Left            =   2160
      MaxLength       =   25
      TabIndex        =   4
      Text            =   " "
      ToolTipText     =   "Date Of Birth"
      Top             =   1560
      Width           =   1920
   End
   Begin VB.TextBox txtStreet 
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   2160
      MaxLength       =   100
      ScrollBars      =   2  'Vertical
      TabIndex        =   13
      Text            =   " "
      ToolTipText     =   "Address->Pincode"
      Top             =   3840
      Width           =   1920
   End
   Begin VB.ComboBox cmbState 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   345
      ItemData        =   "frmPersonal.frx":0884
      Left            =   2160
      List            =   "frmPersonal.frx":08D0
      TabIndex        =   12
      Text            =   "Andhra Pradesh"
      ToolTipText     =   "Address->State"
      Top             =   3360
      Width           =   1935
   End
   Begin VB.TextBox txtCity 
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   2160
      MaxLength       =   100
      ScrollBars      =   2  'Vertical
      TabIndex        =   11
      Text            =   " "
      ToolTipText     =   "Address->District"
      Top             =   3000
      Width           =   1920
   End
   Begin VB.TextBox txtPincode 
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   6600
      MaxLength       =   100
      ScrollBars      =   2  'Vertical
      TabIndex        =   14
      Text            =   " "
      ToolTipText     =   "Address->Pincode"
      Top             =   2520
      Width           =   1800
   End
   Begin VB.TextBox txtDol 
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   6600
      MaxLength       =   100
      ScrollBars      =   2  'Vertical
      TabIndex        =   8
      Text            =   " "
      ToolTipText     =   "Date Of Joining"
      Top             =   1200
      Width           =   1800
   End
   Begin VB.TextBox txtPanNo 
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   6600
      MaxLength       =   100
      ScrollBars      =   2  'Vertical
      TabIndex        =   9
      Text            =   " "
      ToolTipText     =   "PAN No"
      Top             =   1560
      Width           =   1800
   End
   Begin VB.TextBox txtDoj 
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   6600
      MaxLength       =   100
      ScrollBars      =   2  'Vertical
      TabIndex        =   7
      Text            =   " "
      ToolTipText     =   "Date Of Joining"
      Top             =   840
      Width           =   1800
   End
   Begin VB.ComboBox cmbOccupation 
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
      Height          =   330
      ItemData        =   "frmPersonal.frx":09CF
      Left            =   6600
      List            =   "frmPersonal.frx":09D1
      TabIndex        =   6
      Text            =   " Hyderabad"
      ToolTipText     =   "Occupation"
      Top             =   360
      Width           =   1815
   End
   Begin VB.TextBox txtLname 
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
      Left            =   2160
      MaxLength       =   25
      TabIndex        =   3
      Text            =   " "
      ToolTipText     =   "Last Name"
      Top             =   1200
      Width           =   1920
   End
   Begin VB.TextBox txtFatherName 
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   2160
      MaxLength       =   100
      ScrollBars      =   2  'Vertical
      TabIndex        =   5
      Text            =   " "
      ToolTipText     =   "Father's Name"
      Top             =   1920
      Width           =   1920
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   6600
      MaxLength       =   100
      ScrollBars      =   2  'Vertical
      TabIndex        =   18
      Text            =   " "
      ToolTipText     =   "Address->Email No"
      Top             =   3960
      Width           =   1800
   End
   Begin VB.TextBox txtCell 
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   6600
      MaxLength       =   100
      ScrollBars      =   2  'Vertical
      TabIndex        =   17
      Text            =   " "
      ToolTipText     =   "Address->Cell No"
      Top             =   3600
      Width           =   1785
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   6600
      MaxLength       =   100
      ScrollBars      =   2  'Vertical
      TabIndex        =   16
      Text            =   " "
      ToolTipText     =   "Address->FAX No"
      Top             =   3240
      Width           =   1800
   End
   Begin VB.TextBox txtFName 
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
      Left            =   2160
      TabIndex        =   1
      Text            =   " "
      ToolTipText     =   "First Name"
      Top             =   360
      Width           =   1920
   End
   Begin VB.TextBox txtHno 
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
      ForeColor       =   &H00000000&
      Height          =   405
      Left            =   2160
      MaxLength       =   100
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   10
      Text            =   "frmPersonal.frx":09D3
      ToolTipText     =   "Address - -> Hno"
      Top             =   2520
      Width           =   1920
   End
   Begin VB.TextBox txtMName 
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
      Left            =   2160
      MaxLength       =   25
      TabIndex        =   2
      Text            =   " "
      ToolTipText     =   "Middle Name"
      Top             =   765
      Width           =   1920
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
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   6600
      MaxLength       =   100
      ScrollBars      =   2  'Vertical
      TabIndex        =   15
      Text            =   " "
      ToolTipText     =   "Address->Contact No"
      Top             =   2880
      Width           =   1800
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
      TabIndex        =   0
      Top             =   4680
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
      TabIndex        =   23
      Top             =   4680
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
      TabIndex        =   19
      Top             =   4680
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
      TabIndex        =   20
      Top             =   4680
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
      TabIndex        =   21
      Top             =   4680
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
      Left            =   5400
      TabIndex        =   22
      Top             =   4680
      Width           =   1095
   End
   Begin VB.PictureBox DateTime1 
      Height          =   585
      Left            =   6240
      ScaleHeight     =   525
      ScaleWidth      =   1590
      TabIndex        =   24
      Top             =   -840
      Width           =   1650
   End
   Begin VB.Label lblStudent 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Street"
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
      Index           =   15
      Left            =   720
      TabIndex        =   42
      Top             =   3840
      Width           =   480
   End
   Begin VB.Label lblStudent 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Pincode"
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
      Index           =   14
      Left            =   5610
      TabIndex        =   41
      Top             =   2520
      Width           =   615
   End
   Begin VB.Label lblStudent 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Date Of Joining"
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
      Index           =   13
      Left            =   4980
      TabIndex        =   40
      Top             =   1200
      Width           =   1260
   End
   Begin VB.Label lblStudent 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Date Of Joining"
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
      Index           =   12
      Left            =   4980
      TabIndex        =   39
      Top             =   840
      Width           =   1260
   End
   Begin VB.Label lblStudent 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "E-Mail Id"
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
      Index           =   11
      Left            =   5520
      TabIndex        =   38
      Top             =   3960
      Width           =   705
   End
   Begin VB.Label lblStudent 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cell No"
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
      Index           =   10
      Left            =   5625
      TabIndex        =   37
      Top             =   3600
      Width           =   600
   End
   Begin VB.Label lblStudent 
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
      Index           =   8
      Left            =   5700
      TabIndex        =   36
      Top             =   3240
      Width           =   525
   End
   Begin VB.Label lblStudent 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Father's Name"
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
      Index           =   9
      Left            =   720
      TabIndex        =   35
      Top             =   1920
      Width           =   1125
   End
   Begin VB.Label lblStudent 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Date Of Birth"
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
      Index           =   7
      Left            =   720
      TabIndex        =   34
      Top             =   1560
      Width           =   1080
   End
   Begin VB.Label lblStudent 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "PAN No"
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
      Index           =   20
      Left            =   5640
      TabIndex        =   33
      Top             =   1560
      Width           =   600
   End
   Begin VB.Label lblfname 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "First Name"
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
      Index           =   18
      Left            =   720
      TabIndex        =   32
      Top             =   360
      Width           =   855
   End
   Begin VB.Label lblStudent 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Last Name"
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
      Index           =   4
      Left            =   720
      TabIndex        =   31
      Top             =   1200
      Width           =   825
   End
   Begin VB.Label lblStudent 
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
      Index           =   3
      Left            =   720
      TabIndex        =   30
      Top             =   2640
      Width           =   615
   End
   Begin VB.Label lblStudent 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Occupation"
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
      Index           =   2
      Left            =   5340
      TabIndex        =   29
      Top             =   360
      Width           =   900
   End
   Begin VB.Label lblStudent 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Middle Name"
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
      Index           =   0
      Left            =   720
      TabIndex        =   28
      Top             =   840
      Width           =   1035
   End
   Begin VB.Label lblStudent 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "City/District"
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
      Index           =   1
      Left            =   720
      TabIndex        =   27
      Top             =   3000
      Width           =   975
   End
   Begin VB.Label lblStudent 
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
      Index           =   5
      Left            =   5475
      TabIndex        =   26
      Top             =   2880
      Width           =   750
   End
   Begin VB.Label lblStudent 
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
      Index           =   6
      Left            =   720
      TabIndex        =   25
      Top             =   3360
      Width           =   405
   End
   Begin VB.Shape Shape3 
      BackColor       =   &H80000018&
      BackStyle       =   1  'Opaque
      Height          =   2175
      Left            =   240
      Shape           =   4  'Rounded Rectangle
      Top             =   120
      Width           =   8535
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H80000018&
      BackStyle       =   1  'Opaque
      Height          =   540
      Left            =   480
      Shape           =   4  'Rounded Rectangle
      Top             =   4560
      Width           =   7380
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H80000018&
      BackStyle       =   1  'Opaque
      Height          =   2055
      Left            =   240
      Shape           =   4  'Rounded Rectangle
      Top             =   2400
      Width           =   8535
   End
End
Attribute VB_Name = "frmPersonal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim chk As String
Dim enqSql As String
Dim enqSql1 As String

Dim dSql As String
Dim rSql As String
Dim mxRpt As String
Dim i As Integer
Dim j As Integer


Private Sub cmdAdd_Click()
    Call cAdd(frmPersonal)
    Call ClearValues(frmPersonal)
   'nt = False
   Call DataConnection
Set Rs = Nothing
enqSql = "Select * from personal_det"
Rs.Open enqSql, cN, adOpenKeyset, adLockOptimistic
    
    Rs.AddNew
    f = True
        
   ' txtStName.SetFocus
  '  mskEnqDate.Text = Date
End Sub


Private Sub cmdcancel_Click()
    Call cRefresh(frmPersonal)
    Call ClearValues(frmPersonal)
End Sub



Private Sub cmddel_Click()
'    If Trim(TxtRptno.Text) = "" Then
'
'            cmdAdd.Enabled = False
'        MsgBox "Invalid Entry", vbInformation + vbOKOnly, "Invalid Selection"
'            cmdview.Enabled = True
'            cmddel.Enabled = False
'            cmdview.SetFocus
'                Exit Sub
'    End If
'dSql = "Delete from course_enquiry where Receipt_No='" & Trim(TxtRptno.Text) & "'"
' msgDel
'        If dmsg = vbYes Then
'               cN.Execute dSql
'                cmdAdd.Enabled = True
'
'        Else
'            cmdsave.Enabled = False
'            cmddel.Enabled = False
'            cmdview.Enabled = True
'           Exit Sub
'        End If
        cmdsave.Enabled = False
        cmddel.Enabled = False
        cmdview.Enabled = True
        Call ClearValues(frmPersonal)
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

Private Sub Reg()
    rgInv = True
    With frmCrRegistration
             '.cmdAdd.Enabled = True
             .cmdAdd.Enabled = False
             .txtReceipt.Text = TxtRptno.Text
             .mskRegDate.Text = Date
            .txtStName.Text = txtStName.Text
            .txtEducation.Text = txtEducation.Text
            .txtCourse.Text = cmbCourse.Text
            .chkGE.Value = chkPreGE.Value
            .cmbKHow.Text = cmbKHow.Text
            .txtAddress.Text = txtAddress.Text
            .txtDist.Text = txtCity.Text
            .cmbState.Text = cmbState.Text
            .txtPhone.Text = txtPhone.Text
            .chkTfl.Value = chkToefl.Value
            If chkToefl.Value = 1 Then
                .cmbTTime.Text = cmbTflTime.Text
                .txtTflBatch.Enabled = True
            ElseIf chkToefl.Value = 0 Then
                .cmbTTime.Text = ""
                .txtTflBatch.Enabled = False
            End If
            
            
            .chkbcgre.Value = chkGre.Value
            If chkGre.Value = 1 Then
                .cmbGrTime.Text = cmbGrTime.Text
                .txtGreBatch.Enabled = True
            ElseIf chkGre.Value = 0 Then
                .cmbGrTime.Text = ""
                .txtGreBatch.Enabled = False
            End If
            
             
            .chkBcGmat.Value = chkGmat.Value
            If chkGmat.Value = 1 Then
                .cmbGmTime.Text = cmbGmTime.Text
                .txtGmatBatch.Enabled = True
            ElseIf chkGmat.Value = 0 Then
                .cmbGmTime.Text = ""
                .txtGmatBatch.Enabled = False
            
            End If
            .chkBcSat.Value = chkSat.Value
            If chkSat.Value = 1 Then
                .cmbSaTime.Text = cmbSTime.Text
                .txtSatBatch.Enabled = True
            ElseIf chkSat.Value = 0 Then
                .cmbSaTime.Text = ""
                .txtSatBatch.Enabled = False
                
            End If
            .txtRemrks.Text = txtRemarks.Text
            RegValNo
            .txtRegno.Text = RgNo
           
    End With
    
        
End Sub

Private Sub cmdReport_Click()
If txtFName.Text = " " Then
MsgBox "Field not selected", vbInformation, "Invalid Entry"
Exit Sub
End If
    PersonalRpt.Show
End Sub

Private Sub cmdsave_Click()
Call cSave(frmPersonal)
    If f = True And Trim(txtFName.Text) = "" Then
            cmdAdd.Enabled = True
        MsgBox "Invalid Entry", vbInformation + vbOKOnly, "Enter Values"
            cmdsave.Enabled = False
            cmdAdd.SetFocus
                Exit Sub
    End If

    If f = False Then
            
            Rs("F_Name") = txtFName.Text
            Rs("M_Name") = txtMName.Text
            Rs("L_Name") = txtLname.Text
            Rs("Dob") = txtDOB.Text
            Rs("Father_Name") = txtFatherName.Text
            Rs("Occupation") = cmbOccupation.Text
            Rs("Doj") = txtDoj.Text
            Rs("Dol") = txtDol.Text
            Rs("PAN") = txtPanNo.Text
            Rs("Hno") = txtHno.Text
            Rs("Street") = txtStreet.Text
            Rs("City") = txtCity.Text
            Rs("State") = cmbState.Text
            Rs("Pincode") = txtPincode.Text
            Rs("PhoneNo") = txtPhone.Text
            Rs("FaxNo") = txtFax.Text
            Rs("cell") = txtCell.Text
            Rs("email") = txtEmail.Text
            
        Else
            Rs("F_Name") = txtFName.Text
            Rs("M_Name") = txtMName.Text
            Rs("L_Name") = txtLname.Text
            Rs("Dob") = txtDOB.Text
            Rs("Father_Name") = txtFatherName.Text
            Rs("Occupation") = cmbOccupation.Text
            Rs("Doj") = txtDoj.Text
            Rs("PAN") = txtPanNo.Text
            Rs("Hno") = txtHno.Text
            Rs("Street") = txtStreet.Text
            Rs("City") = txtCity.Text
            Rs("State") = cmbState.Text
            Rs("Pincode") = txtPincode.Text
            Rs("PhoneNo") = txtPhone.Text
            Rs("FaxNo") = txtFax.Text
            Rs("cellno") = txtCell.Text
            Rs("email") = txtEmail.Text
       
    End If
Confirm
If msg = vbYes Then
    Rs.Update
        
Else
    Rs.CancelUpdate
End If
    Call cSave(frmPersonal)
        
    
    
End Sub
Private Sub Mx_Receipt()
    mxRpt = "update curr_receipt set max_rpt=" & Trim(TxtRptno.Text)
    cN.Execute mxRpt
End Sub
Private Sub cmdview_Click()
Call cView(frmPersonal)
    qTable = "Personal_det"
    cngForm = "frmPersonal"
    frmLov.Show
End Sub

Private Sub Command1_Click()
    Call cRefresh(frmCrEnquiry)
End Sub

Private Sub monEnqDate_DateClick(ByVal DateClicked As Date)
     mskEnqDate.Text = monEnqDate.Value
     monEnqDate.Visible = False
     cmbCenter.SetFocus
End Sub

Private Sub mskEnqDate_GotFocus()
    monEnqDate.Visible = True
End Sub

    


Private Sub Form_Load()
nStr = "0123456789."
End Sub

Private Sub txtFatherName_LostFocus()
    txtFatherName.Text = StrConv(txtFatherName.Text, vbProperCase)
End Sub

Private Sub txtFName_LostFocus()
    txtFName.Text = StrConv(txtFName.Text, vbProperCase)
End Sub

Private Sub txtLname_LostFocus()
    txtLname.Text = StrConv(txtLname.Text, vbProperCase)
End Sub

Private Sub txtMName_LostFocus()
    txtMName.Text = StrConv(txtMName.Text, vbProperCase)
End Sub

