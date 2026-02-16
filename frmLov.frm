VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmLov 
   BackColor       =   &H80000018&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   " List of View"
   ClientHeight    =   6075
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3945
   Icon            =   "frmLov.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6075
   ScaleWidth      =   3945
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtIdentity 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   2880
      TabIndex        =   2
      Top             =   120
      Width           =   495
   End
   Begin VB.TextBox txtName 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   1320
      TabIndex        =   1
      Top             =   120
      Width           =   495
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&Cancel"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1680
      TabIndex        =   4
      Top             =   5400
      Width           =   855
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "&Ok"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   600
      TabIndex        =   3
      Top             =   5400
      Width           =   735
   End
   Begin MSComctlLib.ListView Lov 
      Height          =   4575
      Left            =   120
      TabIndex        =   0
      Top             =   480
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   8070
      View            =   3
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      FullRowSelect   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   16777215
      BorderStyle     =   1
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   0
   End
   Begin VB.Label lblIdentity 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Identity No"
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
      Left            =   1920
      TabIndex        =   6
      Top             =   120
      Width           =   870
   End
   Begin VB.Label lblName 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Name Like %"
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
      Left            =   240
      TabIndex        =   5
      Top             =   120
      Width           =   1050
   End
End
Attribute VB_Name = "frmLov"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim i As Integer
Dim j As String
Dim fc As Integer
Dim ln As Integer
Dim rC As Integer
Dim fSql As String
Dim lSql As String
Dim lQ As String

Private Sub cmdcancel_Click()
     Unload Me
End Sub

Private Sub cmdOk_Click()
    Select Case cngForm
        Case "frmPersonal"
            PerAssign
            frmPersonal.Show
            Unload Me
            Call cLView(frmPersonal)
            f = False
        Case "frmInvProperty"
                invLandAssign
                 Unload Me
                 Call cLView(frmInvProperty)
        Case "frmLegalProf"
                legalAssign
                 Unload Me
                 Call cLView(frmLegalProf)
        Case "frmExpenditure"
                expAssign
                 Unload Me
                 Call cLView(frmExpenditure)
        Case "frmCaseDetails"
                caseAssign
                Call cLView(frmCaseDetails)
        Case "frmLawyers"
                LawAssign
                Unload Me
                Call cLView(frmLawyers)
        Case "frmSolicitor"
                SolAssign
                Unload Me
                Call cLView(frmSolicitor)
        Case "frmCourt"
                CourtAssign
                Unload Me
        Case "frmCtName"
                CtNameAssign
                Unload Me
        Case "frmPerLaywer"
                LawIDAssign
                Unload Me
        Case "frmBankMast"
                BankMAssign
                Unload Me
        Case "frmBankAccount"
                BankAccAssign
                Unload Me
        Case "frmBankTrans"
                BankTransAssign
                Unload Me
    End Select
End Sub
Private Sub eqAssign()
        If sCode = "" Then
            MsgBox " Receipt Not Selected", vbInformation + vbOKOnly, "Invalid Selection"
            frmCrEnquiry.cmddel.Enabled = False
            Exit Sub
        End If
Set Vok = Nothing
VStr = "select * from" + " " + qTable + " " + "where Receipt_No=" + sCode '+ " '"
Vok.Open VStr, cN, adOpenKeyset, adLockOptimistic
    With frmCrEnquiry
        .TxtRptno = Vok("Receipt_No")
        .mskEnqDate.Text = Vok("enqDate")
        .txtStName = Vok("St_Name")
        .cmbCenter = IIf(IsNull(Vok("Center")), "-", Vok("Center"))
        .txtEducation = IIf(IsNull(Vok("Stu_Edu")), "-", Vok("Stu_Edu"))
        .cmbCourse = IIf(IsNull(Vok("Course_Opt")), "-", Vok("Course_Opt"))
        .chkPreGE = IIf(Vok("Glb_Edu_Pref") = 1, 1, 0)
        .cmbKHow = IIf(IsNull(Vok("Know_How")), "-", Vok("Know_How"))
        .txtAddress = IIf(IsNull(Vok("Address")), "-", Vok("Address"))
        .txtCity.Text = IIf(IsNull(Vok("Dist_City")), "-", Vok("Dist_City"))
        .cmbState.Text = IIf(IsNull(Vok("State")), "-", Vok("State"))
        .txtPhone.Text = IIf(IsNull(Vok("Phone")), "-", Vok("Phone"))
        .chkToefl.Value = IIf(Vok("W_toefl") = "Y", 1, 0)
        .cmbTflTime = IIf(IsNull(Vok("tfl_pref_TIME")), "-", Vok("tfl_pref_time"))
        
        .chkGre = IIf(Vok("W_Gre") = "Y", 1, 0)
        .cmbGrTime = IIf(IsNull(Vok("Gre_Pref_Time")), "-", Vok("Gre_Pref_Time"))
        
        .chkGmat.Value = IIf(Vok("W_Gmat") = "Y", 1, 0)
        .cmbGmTime = IIf(IsNull(Vok("Gmat_pref_time")), "-", Vok("Gmat_pref_time"))
        
        .chkSat = IIf(Vok("w_sat") = "Y", 1, 0)
        .cmbSTime = IIf(IsNull(Vok("Sat_pref_time")), "-", Vok("Sat_pref_time"))
        .txtCounsellor.Text = IIf(IsNull(Vok("Counsellor")), "-", Vok("Counsellor"))
        .txtRemarks = IIf(IsNull(Vok("Remarks")), "-", Vok("Remarks"))
        
    End With
       f = False
End Sub
Private Sub LovFcHead()
    lblName.Caption = "Subject Like %"
    lblIdentity.Visible = False
    txtIdentity.Visible = False
        fc = vRs.Fields.Count
        rC = vRs.RecordCount
   
   With Lov
        For i = 1 To fc
            .ColumnHeaders.Add i
        Next i
        For i = 1 To fc
        .ColumnHeaders(i).Text = vRs(i - 1).Name
        Next i
               
        
        For i = 1 To rC
        .ListItems.Add i
        .ListItems(i).Text = vRs(0)
        .ListItems(i).SubItems(1) = vRs(1)
        vRs.MoveNext
        Next i
   
End With
End Sub
Private Sub lovFcqHead()
    lblName.Caption = "Faculty Code"
    lblIdentity.Visible = False
    txtIdentity.Visible = False
        fc = vRs.Fields.Count
        rC = vRs.RecordCount
   
   With Lov
        For i = 1 To fc
            .ColumnHeaders.Add i
        Next i
        For i = 1 To fc
        .ColumnHeaders(i).Text = vRs(i - 1).Name
        Next i
               
        
        For i = 1 To rC
        .ListItems.Add i
        .ListItems(i).Text = vRs(0)
        .ListItems(i).SubItems(1) = vRs(1)
        vRs.MoveNext
        Next i
   
End With
End Sub
Private Sub lovInvProp()
        lblName.Caption = "Faculty Code"
    lblIdentity.Visible = False
    txtIdentity.Visible = False
        fc = vRs.Fields.Count
        rC = vRs.RecordCount
   
    With Lov
        For i = 1 To fc
            .ColumnHeaders.Add i
        Next i
        For i = 1 To fc
        .ColumnHeaders(i).Text = vRs(i - 1).Name
        Next i
               
        
        For i = 1 To rC
        .ListItems.Add i
        .ListItems(i).Text = vRs(0)
        .ListItems(i).SubItems(1) = vRs(1)
        vRs.MoveNext
        Next i
    End With
End Sub
Private Sub lovSolHead()
fc = vRs.Fields.Count
        rC = vRs.RecordCount
   
   With Lov
        For i = 1 To fc
            .ColumnHeaders.Add i
        Next i
        For i = 1 To fc
        .ColumnHeaders(i).Text = vRs(i - 1).Name
        Next i
               
        
        For i = 1 To rC
        .ListItems.Add i
        .ListItems(i).Text = vRs(0)
        .ListItems(i).SubItems(1) = vRs(1)
        vRs.MoveNext
        Next i
    End With


End Sub
Private Sub lovHeadLawyers()
fc = vRs.Fields.Count
        rC = vRs.RecordCount
   
   With Lov
        For i = 1 To fc
            .ColumnHeaders.Add i
        Next i
        For i = 1 To fc
        .ColumnHeaders(i).Text = vRs(i - 1).Name
        Next i
               
        
        For i = 1 To rC
        .ListItems.Add i
        .ListItems(i).Text = vRs(0)
        .ListItems(i).SubItems(1) = vRs(1)
        vRs.MoveNext
        Next i
    End With

End Sub
Private Sub BankAccHead()
    fc = vRs.Fields.Count
        rC = vRs.RecordCount
   
   With Lov
        For i = 1 To fc
            .ColumnHeaders.Add i
        Next i
        For i = 1 To fc
        .ColumnHeaders(i).Text = vRs(i - 1).Name
        Next i
               
        
        For i = 1 To rC
        .ListItems.Add i
        .ListItems(i).Text = vRs(0)
        .ListItems(i).SubItems(1) = vRs(1)
        .ListItems(i).SubItems(2) = vRs(2)
        .ListItems(i).SubItems(3) = vRs(3)
        vRs.MoveNext
        Next i
    End With

End Sub
Private Sub BankMastHead()
    fc = vRs.Fields.Count
        rC = vRs.RecordCount
   
   With Lov
        For i = 1 To fc
            .ColumnHeaders.Add i
        Next i
        For i = 1 To fc
        .ColumnHeaders(i).Text = vRs(i - 1).Name
        Next i
               
        
        For i = 1 To rC
        .ListItems.Add i
        .ListItems(i).Text = vRs(0)
        .ListItems(i).SubItems(1) = vRs(1)
        .ListItems(i).SubItems(2) = vRs(2)
        .ListItems(i).SubItems(3) = vRs(3)
        vRs.MoveNext
        Next i
    End With

End Sub
Private Sub LawyerHead()
fc = vRs.Fields.Count
        rC = vRs.RecordCount
   
   With Lov
        For i = 1 To fc
            .ColumnHeaders.Add i
        Next i
        For i = 1 To fc
        .ColumnHeaders(i).Text = vRs(i - 1).Name
        Next i
               
        
        For i = 1 To rC
        .ListItems.Add i
        .ListItems(i).Text = vRs(0)
        .ListItems(i).SubItems(1) = vRs(1)
        vRs.MoveNext
        Next i
    End With

End Sub
Private Sub CourtHead()
fc = vRs.Fields.Count
        rC = vRs.RecordCount
   
   With Lov
        For i = 1 To fc
            .ColumnHeaders.Add i
        Next i
        For i = 1 To fc
        .ColumnHeaders(i).Text = vRs(i - 1).Name
        Next i
               
        
        For i = 1 To rC
        .ListItems.Add i
        .ListItems(i).Text = vRs(0)
        .ListItems(i).SubItems(1) = vRs(1)
        vRs.MoveNext
        Next i
    End With

End Sub
Private Sub lovCaseHead()
fc = vRs.Fields.Count
        rC = vRs.RecordCount
   
   With Lov
        For i = 1 To fc
            .ColumnHeaders.Add i
        Next i
        For i = 1 To fc
        .ColumnHeaders(i).Text = vRs(i - 1).Name
        Next i
               
        
        For i = 1 To rC
        .ListItems.Add i
        .ListItems(i).Text = vRs(0)
        .ListItems(i).SubItems(1) = vRs(1)
        vRs.MoveNext
        Next i
    End With
End Sub
Private Sub lovExpHead()
fc = vRs.Fields.Count
        rC = vRs.RecordCount
   
   With Lov
        For i = 1 To fc
            .ColumnHeaders.Add i
        Next i
        For i = 1 To fc
        .ColumnHeaders(i).Text = vRs(i - 1).Name
        Next i
               
        
        For i = 1 To rC
        .ListItems.Add i
        .ListItems(i).Text = vRs(0)
        .ListItems(i).SubItems(1) = vRs(1)
        vRs.MoveNext
        Next i
   
End With

End Sub
Private Sub lovLegProfHead()
    fc = vRs.Fields.Count
        rC = vRs.RecordCount
   
   With Lov
        For i = 1 To fc
            .ColumnHeaders.Add i
        Next i
        For i = 1 To fc
        .ColumnHeaders(i).Text = vRs(i - 1).Name
        Next i
               
        
        For i = 1 To rC
        .ListItems.Add i
        .ListItems(i).Text = vRs(0)
        .ListItems(i).SubItems(1) = vRs(1)
        vRs.MoveNext
        Next i
   
End With
End Sub
Private Sub likeFac()
    lblName.Caption = " Subject Like %"
    lblIdentity.Visible = False
    txtIdentity.Visible = False
    Set vRs = Nothing
    lSql = "select * from faculty_mast where f_code like '" & "%" & Trim(txtName.Text) & "%" & "'"
    vRs.Open lSql, cN, adOpenKeyset, adLockOptimistic
        fc = vRs.Fields.Count
        rC = vRs.RecordCount
    Lov.Refresh
   With Lov
        For i = 1 To fc
            .ColumnHeaders.Add i
        Next i
        For i = 1 To fc
        .ColumnHeaders(i).Text = vRs(i - 1).Name
        Next i
               
        Lov.ListItems.Clear
        
        For i = 1 To rC
        .ListItems.Add i
        .ListItems(i).Text = vRs(0)
        .ListItems(i).SubItems(1) = vRs(1)
        vRs.MoveNext
        Next i
   
End With
End Sub
Private Sub lovCnthead()
       lblName.Visible = False
       txtName.Visible = False
       lblIdentity.Visible = False
       txtIdentity.Visible = False
        fc = vRs.Fields.Count
        rC = vRs.RecordCount
        
   With Lov
        For i = 1 To fc
            .ColumnHeaders.Add i
        Next i
        For i = 1 To fc
        .ColumnHeaders(i).Text = vRs(i - 1).Name
        Next i
              
        
        For i = 1 To rC
        .ListItems.Add i
        .ListItems(i).Text = vRs(0)
        .ListItems(i).SubItems(1) = vRs(1)
        vRs.MoveNext
        Next i
    End With
End Sub
Private Sub lovPerHead()
    
        fc = vRs.Fields.Count
        rC = vRs.RecordCount
    
   With Lov
        For i = 1 To 3
            .ColumnHeaders.Add i
        Next i
        
        
        .ColumnHeaders(1).Text = "First Name"
        .ColumnHeaders(2).Text = "Middle Name"
        .ColumnHeaders(3).Text = "Last Name"
        
               
        vRs.MoveFirst
        For i = 1 To rC
       
        .ListItems.Add i
        
        
        .ListItems(i).Text = vRs("f_name")
        .ListItems(i).SubItems(1) = vRs("M_name")
        .ListItems(i).SubItems(2) = vRs("L_name")

        vRs.MoveNext
        Next i
   
End With

End Sub
Private Sub lovBthHead()
lblName.Caption = "Batch Like %"
txtName.Left = txtName.Left + 200
lblIdentity.Visible = False
txtIdentity.Visible = False
        fc = vRs.Fields.Count
        rC = vRs.RecordCount
   
   With Lov
        For i = 1 To fc
            .ColumnHeaders.Add i
        Next i
        For i = 1 To fc
        .ColumnHeaders(i).Text = vRs(i - 1).Name
        Next i
               
        
    For i = 1 To rC
        .ListItems.Add i
        .ListItems(i).Text = vRs(0)
        .ListItems(i).SubItems(1) = vRs(1)
        .ListItems(i).SubItems(2) = vRs(2)
        .ListItems(i).SubItems(3) = vRs(3)
        '.ListItems(i).SubItems(4) = vRs(4)
        .ListItems(i).SubItems(5) = vRs(5)
            vRs.MoveNext
        Next i
    End With
End Sub
Private Sub LovCrBthHead()
    lblName.Visible = False
    txtName.Visible = False
    lblIdentity.Visible = False
    txtIdentity.Visible = False
        fc = vRs.Fields.Count
        rC = vRs.RecordCount
   
   With Lov
        For i = 1 To fc
            .ColumnHeaders.Add i
        Next i
        For i = 1 To fc
        .ColumnHeaders(i).Text = vRs(i - 1).Name
        Next i
               
        
    For i = 1 To rC
        .ListItems.Add i
        .ListItems(i).Text = vRs("B_Code")
        .ListItems(i).SubItems(1) = vRs("Fac1")
        .ListItems(i).SubItems(2) = vRs("Fac2")
        .ListItems(i).SubItems(3) = vRs("C_Code")
        .ListItems(i).SubItems(4) = vRs("C_Fee")
        .ListItems(i).SubItems(5) = vRs("Dost")
        .ListItems(i).SubItems(6) = vRs("Doed")
        .ListItems(i).SubItems(7) = vRs("Btime")
        .ListItems(i).SubItems(8) = vRs("RoomNo")
        .ListItems(i).SubItems(9) = vRs("Remarks")
            vRs.MoveNext
        Next i
    End With
               ' Dost         Doed         Btime      RoomNo Remarks
End Sub
Private Sub lovRgHead()
fc = vRs.Fields.Count
rC = vRs.RecordCount
   With Lov
        For i = 1 To fc
            .ColumnHeaders.Add i
        Next i
        For i = 1 To fc
        .ColumnHeaders(i).Text = vRs(i - 1).Name
        Next i
               
        
        For i = 1 To rC
        .ListItems.Add i
        .ListItems(i).Text = vRs("Reg_No")
        .ListItems(i).SubItems(1) = IIf(IsNull(vRs(1)), "", vRs("Reg_Date"))
        vRs.MoveNext
        Next i
   
End With
End Sub
Private Sub LovCrHead()
    lblName.Caption = "Course Code"
    lblIdentity.Visible = False
    txtIdentity.Visible = False
    fc = vRs.Fields.Count
    rC = vRs.RecordCount
   With Lov
        For i = 1 To fc
            .ColumnHeaders.Add i
        Next i
        For i = 1 To fc
        .ColumnHeaders(i).Text = vRs(i - 1).Name
        Next i
               
        
        For i = 1 To rC
        .ListItems.Add i
        .ListItems(i).Text = vRs(0)
        .ListItems(i).SubItems(1) = vRs(1)
        vRs.MoveNext
        Next i
   
End With

End Sub

Private Sub Form_Load()
        sCode = ""
        Lov.ListItems.Clear
        DataConnection
        Set vRs = Nothing
            
                VStr = "Select * from " + qTable
            
        
        
        If qTable = "Slot_Det" Then
            VStr = "select s.reg_no,s.c_code,s.slot_No,s.sdate,s.stime,st.s_name from slot_det s,stud_reg st where s.reg_no = st.reg_no"
        End If
        
        vRs.Open VStr, cN, adOpenKeyset, adLockOptimistic
    
        Select Case cngForm
            Case "frmPersonal"
                  frmLov.Caption = "Personal Details"
                  lovPerHead
                  lblIdentity.Visible = False
                  txtIdentity.Visible = False
                  lblName.Caption = "Year"

            Case "frmQuery"
                  
                  
            Case "frmLegalProf"
                    lovLegProfHead
                    frmLov.Caption = "List of Legal Profession Details"
                  lblIdentity.Visible = False
                  txtIdentity.Visible = False
                  lblName.Caption = "Year"
                
            Case "frmInvProperty"
                    frmLov.Caption = "List of Investments"
                   lovInvProp
                  lblIdentity.Visible = False
                  txtIdentity.Visible = False
                  lblName.Caption = "Year"
                    
            Case "frmExpenditure"
                frmLov.Caption = "List of Expenditure"
                lovExpHead
                  lblIdentity.Visible = False
                  txtIdentity.Visible = False
                lblName.Caption = "Year"
                    
                  
            Case "frmCaseDetails"
                    frmLov.Caption = "List of Cases"
                    lovCaseHead
                  lblIdentity.Visible = False
                  txtIdentity.Visible = False
                  lblName.Caption = "Year"
                
            Case "frmLawyers"
                    frmLov.Caption = "List of Lawyers"
                    lovHeadLawyers
                  lblIdentity.Visible = False
                  txtIdentity.Visible = False
                  lblName.Caption = "Year"
                  
            Case "frmSolicitor"
            frmLov.Caption = "List of Solicitors"
                    lovSolHead
                  lblIdentity.Visible = False
                  txtIdentity.Visible = False
                  lblName.Caption = "Year"
                  
            Case "frmCourt"
                    lblIdentity.Visible = False
                    txtIdentity.Visible = False
                    lblName.Visible = False
                    txtName.Visible = False
                    frmLov.Caption = "List of Courts"
                  CourtHead
            Case "frmCtName"
                    CourtHead
                    lblIdentity.Visible = False
                    txtIdentity.Visible = False
                    lblName.Visible = False
                    txtName.Visible = False
                    
                  
            Case "frmPerLaywer"
                    LawyerHead
                    lblIdentity.Visible = False
                    txtIdentity.Visible = False
                    lblName.Visible = False
                    txtName.Visible = False
                    
                    
            Case "frmBankTrans"
                    BankMastHead
                    lblIdentity.Visible = False
                    txtIdentity.Visible = False
                    lblName.Caption = "Account No"
                    
                 
            Case "frmBankMast"
                    BankMastHead
                    lblIdentity.Visible = False
                    txtIdentity.Visible = False
                    lblName.Visible = False
                    txtName.Visible = False
                    
                  
            Case "frmBankAccount"
                    BankAccHead
                    lblIdentity.Visible = False
                    txtIdentity.Visible = False
                    lblName.Caption = "Bank Code"
                    
                
        End Select

End Sub
Private Sub sltsHead()
        lblName.Caption = "Center Name %"
        lblName.Left = lblName.Left - 120
        
        lblIdentity.Visible = False
        txtIdentity.Visible = False
        fc = vRs.Fields.Count
        rC = vRs.RecordCount
   
   With Lov
        For i = 1 To fc
            .ColumnHeaders.Add i
        Next i
        For i = 1 To fc
            .ColumnHeaders(i).Text = StrConv(vRs(i - 1).Name, vbProperCase)
        Next i
               
        
        For i = 1 To rC
            .ListItems.Add i
            .ListItems(i).Text = vRs("C_Code")
            .ListItems(i).SubItems(1) = vRs("Slot_No")
                vRs.MoveNext
        Next i
   
End With

End Sub

Private Sub Lov_ItemClick(ByVal Item As MSComctlLib.ListItem)
     If Item.Selected = True Then
                sCode = Item.Text
     ElseIf Item.Selected = False Then
                MsgBox "No Record Selected"
     End If
     
End Sub
Private Sub slAssign()
Dim sInt As Integer
Dim srec As Integer
    If sCode = "" Then
MsgBox " Faculty Not Selected", vbInformation + vbOKOnly, "Invalid Selection"
Exit Sub
End If
Set Vok = Nothing
VStr = "select * from slot_Det where Reg_No='" + sCode + " '"
Vok.Open VStr, cN, adOpenKeyset
If Vok.RecordCount <> 0 Then
    Vok.MoveLast
    sInt = Vok.RecordCount
    Vok.MoveFirst
            With frmStudSlot
            .msfSlot.Rows = sInt + 1
            .txtRegno = Vok("Reg_No")
            
         For srec = 1 To sInt
                .msfSlot.TextMatrix(srec, 0) = srec
                .msfSlot.TextMatrix(srec, 1) = Vok("tname")
                .msfSlot.TextMatrix(srec, 2) = Vok("SDate")
                .msfSlot.TextMatrix(srec, 3) = Vok("C_Code")
                .msfSlot.TextMatrix(srec, 4) = Vok("Slot_No")
                .msfSlot.TextMatrix(srec, 5) = Vok("STime")
                .cmbCName.Visible = False
                Vok.MoveNext
            
        Next srec
              Set Vok = Nothing
                VStr = "select * from Stud_Reg where Reg_No='" + sCode + " '"
                Vok.Open VStr, cN, adOpenKeyset
                If Vok.RecordCount = 0 Then Exit Sub
                .lblStname.Caption = Vok("S_Name")
                .lblStAdd.Caption = IIf(IsNull(Vok("S_Addr")), "-", Vok("S_Addr"))
                .lblStContact.Caption = Vok("Phone")
              
            End With
    ElseIf Vok.RecordCount = 0 Then
            MsgBox "Slot Not Alloted to -->" & sCode, vbInformation + vbOKOnly, "Empty Values"
        Exit Sub
    End If
        
End Sub
Private Sub PerAssign()
If sCode = "" Then
MsgBox " Name Not Selected", vbInformation + vbOKOnly, "Invalid Selection"
    frmPersonal.cmddel.Enabled = False
Exit Sub
End If
Set Vok = Nothing
VStr = "select * from" + " " + qTable + " " + "where F_Name='" + sCode + " '"
Vok.Open VStr, cN, adOpenKeyset
    With frmPersonal
        .txtFName.Text = Vok("F_name")
        .txtMName.Text = Vok("M_name")
        .txtLName.Text = Vok("L_name")
        .txtDOB.Text = Vok("Dob")
        .cmbOccupation.Text = Vok("occupation")
        .txtDoj.Text = Vok("Doj")
        .txtFatherName.Text = Vok("Father_Name")
        .txtPanNo.Text = Vok("PAN")
        .txtDol.Text = IIf(IsNull(Vok("dol")), "-", Vok("dol"))
        .txtHno.Text = Vok("hno")
        .txtStreet.Text = Vok("street")
        .txtCity.Text = Vok("city")
        .cmbState.Text = Vok("state")
        .txtPincode.Text = Vok("pincode")
        .txtPhone.Text = Vok("phoneno")
        .txtFax.Text = Vok("faxno")
        .txtCell.Text = Vok("cellno")
        .txtEmail.Text = Vok("email")
        
    End With
  

End Sub
Private Sub invLandAssign()
    If sCode = "" Then
MsgBox " Name Not Selected", vbInformation + vbOKOnly, "Invalid Selection"
    frmPersonal.cmddel.Enabled = False
Exit Sub
End If
Call Inv_Values(sCode)
'        With frmInvProperty
'            .cmbYear.Text = Vok("Year")
'
'        If Vok("Agr_Land_stat") <> "" Then
'            .chkLandType.Value = Checked
'        Else
'            .chkLandType.Value = Unchecked
'        End If
'
'        If Vok("date_of_acq") <> "" Then
'            .mskDtAcq.Text = Vok("Date_Of_Acq")
'        Else
'            .mskDtAcq.Text = "__-__-____"
'        End If
'
'        If Vok("cost") <> "" Then
'            .txtCostPurchased.Text = Vok("cost")
'        Else
'            .txtCostPurchased.Text = ""
'        End If
'
'
'        If Vok("Inv_Imp_Land_Cost") <> "" Then
'            .txtImpAmt.Text = Vok("Inv_Imp_Land_Cost")
'        Else
'            .txtCostPurchased.Text = ""
'        End If
'
'        If Vok("Ab_Debt_Ac_Stat") <> "" Then
'
'            .txtImpAmt.Text = Vok("Ab_Debt_Ac_Stat")
'        Else
'            .txtImpAmt.Text = ""
'        End If
'        .txtTotLPCost.Text = Val(Vok("Inv_Imp_Land_Cost")) + Val(Vok("cost"))
'
'
'         If Vok("Ab_Debt_Ac_Stat") = "Yes" Then
'            .chkCDAcBook.Value = Checked
'         Else
'            .chkCDAcBook.Value = Unchecked
'         End If
'
'        If Vok("Ab_Debt_Ac_Stat") <> "" Then
'
'            .txtImpAmt.Text = Vok("Inv_Imp_Land_Cost")
'        Else
'            .txtImpAmt.Text = ""
'        End If
'
'        If Vok("Mort_Stat") <> "" Then
'            .chkMortgageStat.Value = Checked
'        End If
'
'        If Vok("Mort_Det") <> "" Then
'            .txtMortDet.Text = Vok("Mort_Det")
'        Else
'            .txtMortDet.Text = ""
'        End If
'
'        If Vok("Mort_Amt") <> "" Then
'            .txtMortAmt.Text = Vok("Mort_Amt")
'        Else
'            .txtMortAmt.Text = ""
'        End If
'        .txtTotLPCost.Text = IIf(Vok("TotLandCost") <> "", Vok("TotLandCost"), "")
'
'    Set Vok = Nothing
'
'    VStr = "select * from Inv_Building_Prop " + "where Year='" + sCode + " '"
'    Vok.Open VStr, cN, adOpenKeyset
'
'        .mskDTHouse.Text = Vok("Date_of_Acq")
'        .txtPurHCost.Text = Vok("Pur_Cost")
'        If Vok("Add_Const_Cost") <> "" Then
'            .chkConst.Value = Checked
'            .txtConst.Text = Vok("Add_Const_Cost")
'        Else
'            .chkConst.Value = Unchecked
'            .txtConst.Text = ""
'        End If
'        If Vok("Add_Reconst_Cost") <> "" Then
'            .chkRConst.Value = Checked
'            .txtReconst.Text = Vok("Add_Reconst_Cost")
'        Else
'            .chkRConst.Value = Unchecked
'            .txtReconst.Text = ""
'        End If
'        If Vok("Add_Renovation_Cost") <> "" Then
'            .chkRenovation.Value = Checked
'            .txtRenovation.Text = Vok("Add_Renovation_Cost")
'        Else
'            .chkRenovation.Value = Unchecked
'            .txtRenovation.Text = ""
'        End If
'        If Vok("Add_Alteration_Cost") <> "" Then
'            .chkAlteration.Value = Checked
'            .txtAlteration.Text = Vok("Add_Alteration_Cost")
'        Else
'            .chkAlteration.Value = Unchecked
'            .txtAlteration.Text = ""
'        End If
'        If Vok("Add_Maj_repCost") <> "" Then
'            .chkMajorRepairs.Value = Checked
'            .txtMajRepair.Text = Vok("Add_Maj_repCost")
'        Else
'        End If
'        .txtTotCost.Text = Vok("Total_Add_Cost")
'
'        If Vok("Upto_inc_Stat") = "Yes" Then
'            .chkDebExpIncur.Value = Checked
'        Else
'            .chkDebExpIncur.Value = Unchecked
'        End If
'
'        If Vok("Cost_Debt_Stat") = "Yes" Then
'            .chkCnotDebAC.Value = Checked
'        Else
'            .chkCnotDebAC.Value = Unchecked
'        End If
'
'        If Vok("Mort_Stat") = "Yes" Then
'            .chkHMortgaged.Value = Checked
'        Else
'            .chkHMortgaged.Value = Unchecked
'        End If
'
'        If Vok("Mort_Amt") <> "" Then
'            .txtMortHAmt.Text = Vok("Mort_Amt")
'        Else
'            .txtMortHAmt.Text = ""
'        End If
'        .txtTotCost.Text = IIf(Vok("TotBldgCost") <> "", Vok("TotBldgCost"), "")
'        Set Vok = Nothing
'
'        VStr = "select * from Inv_Move_Prop " + "where Year='" + sCode + " '"
'        Vok.Open VStr, cN, adOpenKeyset
'
'        If Vok("Govt_Sec_St_Amt") <> "" Then
'            .chkGovtSecState.Value = Checked
'            .txtGovtSecSt.Text = Vok("Govt_Sec_St_Amt")
'        Else
'            .chkGovtSecState.Value = Unchecked
'            .txtGovtSecSt.Text = ""
'        End If
'        If Vok("Govt_Sec_Cen_Amt") <> "" Then
'            .chkGovtSecCen.Value = Checked
'            .txtGovtSecCen.Text = Vok("Govt_Sec_Cen_Amt")
'        Else
'            .chkGovtSecCen.Value = Unchecked
'            .txtGovtSecCen.Text = ""
'        End If
'
'        If Vok("Loan_Lcl_Auth_Amt") <> "" Then
'            .chkLoanLocalAuth.Value = Checked
'            .txtLoanLocalAuth.Text = Vok("Loan_Lcl_Auth_Amt")
'        Else
'            .chkLoanLocalAuth.Value = Unchecked
'            .txtLoanLocalAuth.Text = ""
'        End If
'
'        If Vok("Po_Cash_Cert_Amt") <> "" Then
'            .chkPOCashCert.Value = Checked
'            .txtPOCashCert.Text = Vok("Po_Cash_Cert_Amt")
'        Else
'            .chkPOCashCert.Value = Unchecked
'            .txtPOCashCert.Text = ""
'        End If
'
'        If Vok("NSC_Amt") <> "" Then
'            .chkNSC.Value = Checked
'            .txtNSC.Text = Vok("NSC_Amt")
'        Else
'            .chkNSC.Value = Unchecked
'            .txtNSC.Text = ""
'        End If
'
'        If Vok("Po_SB_AC_Amt") <> "" Then
'            .chkPOSBAC.Value = Checked
'            .txtPOSBAC.Text = Vok("Po_SB_AC_Amt")
'         Else
'            .chkPOSBAC.Value = Unchecked
'            .txtPOSBAC.Text = ""
'        End If
'
'        If Vok("Tresury_Bill_Amt") <> "" Then
'            .chkTrBill.Value = Checked
'            .txtTRBill.Text = Vok("Tresury_Bill_Amt")
'        Else
'            .chkTrBill.Value = Unchecked
'            .txtTRBill.Text = ""
'        End If
'
'        If Vok("Prize_Bond_Amt") <> "" Then
'            .chkPrizeBonds.Value = Checked
'            .txtPrizeBonds.Text = Vok("Prize_Bond_Amt")
'        Else
'            .chkPrizeBonds.Value = Unchecked
'            .txtPrizeBonds.Text = ""
'        End If
'
'        If Vok("Bearer_Bond_Amt") <> "" Then
'            .chkBearerBonds.Value = Checked
'            .txtBearerBonds.Text = Vok("Bearer_Bond_Amt")
'        Else
'            .chkBearerBonds.Value = Unchecked
'            .txtBearerBonds.Text = ""
'        End If
'
'        If Vok("Deb_Cmpy_Amt") <> "" Then
'            .chkDebCom.Value = Checked
'            .txtDebCmpy.Text = Vok("Deb_Cmpy_Amt")
'        Else
'            .chkDebCom.Value = Unchecked
'            .txtDebCmpy.Text = ""
'        End If
'
'        If Vok("SB_AC_Bank_Amt") <> "" Then
'            .chkSBACBanks.Value = Checked
'            .txtSBACBanks.Text = Vok("SB_AC_Bank_Amt")
'        Else
'            .chkSBACBanks.Value = Unchecked
'            .txtSBACBanks.Text = ""
'        End If
'
'        If Vok("Dep_Cmpy_Amt") <> "" Then
'            .chkDepCmpy.Value = Checked
'            .txtDepCmpy.Text = Vok("Dep_Cmpy_Amt")
'        Else
'            .chkDepCmpy.Value = Unchecked
'            .txtDepCmpy.Text = ""
'        End If
'
'        If Vok("Dep_Firms_Amt") <> "" Then
'            .chkDepFirms.Value = Checked
'            .txtDepFirm.Text = Vok("Dep_Firms_Amt")
'        Else
'            .chkDepFirms.Value = Unchecked
'            .txtDepFirm.Text = ""
'        End If
'
'        If Vok("Dep_Fam_Amt") <> "" Then
'            .chkDepFam.Value = Checked
'            .txtDepFam.Text = Vok("Dep_Fam_Amt")
'        Else
'            .chkDepFam.Value = Unchecked
'            .txtDepFam.Text = ""
'        End If
'
'        If Vok("Dep_Indv_Amt") <> "" Then
'            .chkDepIndv.Value = Checked
'            .txtDepIndv.Text = Vok("Dep_Indv_Amt")
'        Else
'            .chkDepIndv.Value = Unchecked
'            .txtDepIndv.Text = ""
'        End If
'
'        If Vok("Dep_Contract_Amt") <> "" Then
'            .chkContracts.Value = Checked
'            .txtDepContracts.Text = Vok("Dep_Contract_Amt")
'        Else
'            .chkContracts.Value = Unchecked
'            .txtDepContracts.Text = ""
'        End If
'
'        If Vok("Dep_Lease_Amt") <> "" Then
'            .chkLeases.Value = Checked
'            .txtDepLeases.Text = Vok("Dep_Lease_Amt")
'        Else
'            .chkLeases.Value = Unchecked
'            .txtDepLeases.Text = ""
'        End If
'
'        If Vok("Dep_Agencies_Amt") <> "" Then
'            .chkAgencies.Value = Checked
'            .txtDepAgencies.Text = Vok("Dep_Agencies_Amt")
'        Else
'            .chkAgencies.Value = Unchecked
'            .txtDepAgencies.Text = ""
'        End If
'
'        If Vok("Joint_Stock_SAmt") <> "" Then
'            .chkShareJSCmpy.Value = Checked
'            .txtShaJSCmpy.Text = Vok("Joint_Stock_SAmt")
'        Else
'            .chkShareJSCmpy.Value = Unchecked
'            .txtShaJSCmpy.Text = ""
'        End If
'
'        If Vok("Advances_Amt") <> "" Then
'            .chkAdvances.Value = Checked
'            .txtAdvances.Text = Vok("Advances_Amt")
'        Else
'            .chkAdvances.Value = Unchecked
'            .txtAdvances.Text = ""
'        End If
'
'        If Vok("Loan_Sec_Amt") <> "" Then
'            .chkLoanSec.Value = Checked
'            .txtLoanSec.Text = Vok("Loan_Sec_Amt")
'        Else
'            .chkLoanSec.Value = Unchecked
'            .txtLoanSec.Text = ""
'        End If
'
'        If Vok("Aggr_PTaxins_Amt") <> "" Then
'            .chkAggtPaidTaxIns.Value = Checked
'            .txtAggrPaidTax.Text = Vok("Aggr_PTaxins_Amt")
'        Else
'            .chkAggtPaidTaxIns.Value = Unchecked
'            .txtAggrPaidTax.Text = ""
'        End If
'
'        If Vok("Bullion_Amt") <> "" Then
'            .chkBullion.Value = Checked
'            .txtBullion.Text = Vok("Bullion_Amt")
'        Else
'            .chkBullion.Value = Unchecked
'            .txtBullion.Text = ""
'        End If
'
'        If Vok("Ornaments_Amt") <> "" Then
'            .chkOrnaments.Value = Checked
'            .txtOrnaments.Text = Vok("Ornaments_Amt")
'        Else
'            .chkOrnaments.Value = Unchecked
'            .txtOrnaments.Text = ""
'        End If
'
'        If Vok("Jewellery_Amt") <> "" Then
'            .chkJewellery.Value = Checked
'            .txtJewellery.Text = Vok("Jewellery_Amt")
'        Else
'            .chkJewellery.Value = Unchecked
'            .txtJewellery.Text = ""
'        End If
'
'        If Vok("Cash_Onhand_Amt") <> "" Then
'            .chkCashOnHand.Value = Checked
'            .txtCashOnHand.Text = Vok("Cash_Onhand_Amt")
'        Else
'            .chkCashOnHand.Value = Unchecked
'            .txtCashOnHand.Text = ""
'        End If
'
'        If Vok("Cash_BankLocker_Amt") <> "" Then
'            .chkBankLocker.Value = Checked
'            .txtCashBankLocker.Text = Vok("Cash_BankLocker_Amt")
'        Else
'            .chkBankLocker.Value = Unchecked
'            .txtCashBankLocker.Text = ""
'        End If
'
'        .txtTotMov.Text = IIf(Vok("TotMoveCost") <> "", Vok("TotMoveCost"), "")
'        .txtTotMov2.Text = IIf(Vok("TotMoveCost") <> "", Vok("TotMoveCost"), "")
'    End With

End Sub
Private Sub CtNameAssign()
Dim fInt As Integer
If sCode = "" Then
MsgBox " Field Not Selected", vbInformation + vbOKOnly, "Invalid Selection"
    
Exit Sub
End If
Set Vok = Nothing
DataConnection
VStr = "select * from Court where C_Code = '" & sCode & "'"
Vok.Open VStr, cN, adOpenKeyset
    With frmLawyers
         .flexCaseFee.TextMatrix(.flexCaseFee.Row, 2) = Vok("C_Code")
        
         .flexCaseFee.Row = cRno
        .flexCaseFee.Col = 3
        cStat = True
        .mskCtDate.Visible = True
        .mskCtDate.SetFocus
        '.cmbCourt.SetFocus
        
    End With

End Sub
Private Sub CourtAssign()
Dim fInt As Integer
If sCode = "" Then
MsgBox " Field Not Selected", vbInformation + vbOKOnly, "Invalid Selection"
    frmCaseDetails.cmddel.Enabled = False
Exit Sub
End If
Set Vok = Nothing
DataConnection
VStr = "select * from Court where C_Code = '" & sCode & "'"
Vok.Open VStr, cN, adOpenKeyset
    With frmCourt
        .txtCCode.Text = Vok("C_Code")
        .cmbTypeofCase.Text = Vok("TypeOfCase")
        .txtDescription.Text = Vok("C_Desc")
        .txtAddr.Text = Vok("Addr")
        .txtCity.Text = Vok("City")
        .cmbState.Text = Vok("State")
    End With
End Sub
Private Sub BankTransAssign()
Dim fInt As Integer
If sCode = "" Then
MsgBox " Field Not Selected", vbInformation + vbOKOnly, "Invalid Selection"
    frmBankTrans.cmddel.Enabled = False
Exit Sub
End If
Set Vok = Nothing

VStr = "select * from Bank_Transaction where Bank_Code ='" & sCode & "'"
Vok.Open VStr, cN, adOpenKeyset, adLockOptimistic
If Vok("Bank_Code") <> "" Then
    With frmBankTrans
                .cmbBank.Text = Vok("Bank_Code")
                .cmbAccount.Text = Vok("Account_No")
                DispVal (Vok("Account_No"))
                .mskbDate.Mask = "##-##-####"
                .mskbDate.Text = Vok("Bal_on_Date")
                If Vok("SB_Stat") = "Yes" Then
                    .chkSBAc.Value = Checked
                    .txtSBAmt.Text = Vok("SB_Amt")
                ElseIf Vok("SB_Stat") = "No" Then
                    .chkSBAc.Value = Unchecked
                End If
                If Vok("FD_Stat") = "Yes" Then
                    .chkFD.Value = Checked
                    .txtFDAmt.Text = Vok("FD_Amt")
                ElseIf Vok("FD_Stat") = "No" Then
                    .chkFD.Value = Unchecked
                End If
                If Vok("SD_Stat") = "Yes" Then
                    .chkSDL.Value = Checked
                    .txtSDLAmt.Text = Vok("SD_Amt")
                ElseIf Vok("SD_Stat") = "No" Then
                    .chkSDL.Value = Unchecked
                End If
                .cmbBank.SetFocus
                .cmdCancel.SetFocus
                
                
    End With
End If
Set Vok = Nothing

End Sub
Private Sub BankAccAssign()
Dim fInt As Integer
If sCode = "" Then
MsgBox " Field Not Selected", vbInformation + vbOKOnly, "Invalid Selection"
    frmCaseDetails.cmddel.Enabled = False
Exit Sub
End If
Set Vok = Nothing

VStr = "select * from Bank_Account where Bank_Code ='" & sCode & "'"
Vok.Open VStr, cN, adOpenKeyset, adLockOptimistic
    With frmBankAccount
        .cmbBankCode.Text = Vok("Bank_Code")
        .cmbAccName.Text = Vok("Acc_Name")
        .txtAccNo.Text = Vok("Account_No")
        .mskoDate.Mask = "##-##-####"
        .mskoDate.Text = Vok("Acc_Op_Date")
        .txtAcHolder.Text = Vok("Acc_Hol_name")
        .mskDob.Mask = "##-##-####"
        .mskDob.Text = Vok("Ac_Dob")
        
        If Vok("Ac_oper_Stat") = "Single" Then
            .optSingle.Value = True
        ElseIf Vok("Ac_oper_Stat") = "Joint" Then
            .optJoint.Value = True
            .cmbRelation.Text = Vok("Oper_Rel")
            .txtJAcc.Text = Vok("Rel_Name")
        End If
    End With
Set Vok = Nothing


End Sub
Private Sub BankMAssign()
Dim fInt As Integer
If sCode = "" Then
MsgBox " Field Not Selected", vbInformation + vbOKOnly, "Invalid Selection"
    frmCaseDetails.cmddel.Enabled = False
Exit Sub
End If
Set Vok = Nothing

VStr = "select * from Bank_Master where Bank_Code ='" & sCode & "'"
Vok.Open VStr, cN, adOpenKeyset, adLockOptimistic
    With frmBankMast
        .txtBcode.Text = Vok("Bank_Code")
        .txtBName.Text = Vok("B_Name")
        .txtBranch.Text = Vok("Branch")
        .txtManager.Text = Vok("Mgr_Name")
        .txtAddress.Text = Vok("Address")
        .txtArea.Text = Vok("Street")
        .cmbCity.Text = Vok("City")
        .cmbState.Text = Vok("State")
        .txtPhone.Text = Vok("Phone")
        .txtFax.Text = Vok("Fax")
        .txtEmail.Text = Vok("Email")
    End With
Set Vok = Nothing

End Sub
Private Sub LawIDAssign()
Dim fInt As Integer
If sCode = "" Then
MsgBox " Field Not Selected", vbInformation + vbOKOnly, "Invalid Selection"
    frmCaseDetails.cmddel.Enabled = False
Exit Sub
End If
Set Vok = Nothing
VStr = "select * from Lawyer_det where Law_Id =" + sCode
Vok.Open VStr, cN, adOpenKeyset, adLockOptimistic
    With frmPerLawyer
        .txtLCode.Text = Vok("Law_Id")
        .txtLName.Text = Vok("Lawyer_Name")
        .txtLDesig.Text = Vok("Desig")
        .mskDob.Mask = "##-##-####"
        .mskDob.Text = Format(Vok("Dob"), "dd-mm-yyyy")
    End With
Set Vok = Nothing
End Sub
Private Sub SolAssign()
Dim fInt As Integer
If sCode = "" Then
MsgBox " Field Not Selected", vbInformation + vbOKOnly, "Invalid Selection"
    frmSolicitor.cmddel.Enabled = False
Exit Sub
End If
Set Vok = Nothing
VStr = "select * from " + " " + qTable + " " + "where Year='" + sCode + " '"
Vok.Open VStr, cN, adOpenKeyset
        If Vok.RecordCount <> 0 Then
            frmSolicitor.flexSol.Rows = Vok.RecordCount + 1
            With frmSolicitor
                .fraCase.Visible = False
                .flexSol.Visible = True
                .flexSol.Top = 720
                
            For fInt = 1 To Vok.RecordCount
                .flexSol.TextMatrix(fInt, 1) = Vok("Case_No")
                .flexSol.TextMatrix(fInt, 2) = Vok("Lawyer_Name")
                .flexSol.TextMatrix(fInt, 3) = Vok("Court_Name")
                .flexSol.TextMatrix(fInt, 4) = Vok("cDate")
                .flexSol.TextMatrix(fInt, 5) = Vok("Pay_Stat")
                Vok.MoveNext
            Next fInt
                .cmbYear = Trim(sCode)
                .cmbSCaseNo.Visible = False
                .cmbSLawyer.Visible = False
                .cmbSCourt.Visible = False
                .mskSDate.Visible = False
                .cmbSStat.Visible = False
        
        End With
        End If
End Sub
Private Sub LawAssign()
Dim fInt As Integer
If sCode = "" Then
MsgBox " Field Not Selected", vbInformation + vbOKOnly, "Invalid Selection"
    frmCaseDetails.cmddel.Enabled = False
Exit Sub
End If
Set Vok = Nothing
VStr = "select * from" + " " + qTable + " " + "where Year='" + sCode + " '"
Vok.Open VStr, cN, adOpenKeyset
    With frmLawyers
        If Vok("Case_List_Stat") <> "" Then
            .optListYes = True
        Else
            .optListNo.Value = True
        End If
        
        If Vok("cause_list_stat") <> "" Then
        .chkChList.Value = Checked
        Else
        .chkChList.Value = Unchecked
        End If
        
        If Vok("News_Paper_Stat") <> "" Then
            .chkNewsPaper.Value = Checked
        Else
            .chkNewsPaper.Value = Unchecked
        End If
        
        If Vok("Rec_Client_Stat") <> "" Then
            .chkRecClients.Value = Checked
        Else
            .chkRecClients.Value = Unchecked
        End If
        
        If Vok("Court_Stat") <> "" Then
            .chkCourts.Value = Checked
        Else
            .chkCourts.Value = Unchecked
        End If
        If Vok("Civ_Munsiff_amt") <> "" Then
            .chkMunsiff.Value = Checked
            .txtMunsiff.Text = Vok("Civ_Munsiff_amt")
        Else
            .chkMunsiff.Value = Unchecked
        End If
        If Vok("Civ_CivJudges_Amt") <> "" Then
            .chkCivilJudges.Value = Checked
            .txtCivilJudges.Text = Vok("Civ_CivJudges_Amt")
        Else
            .chkCivilJudges.Value = Unchecked
        End If
        If Vok("Civ_DistJudges_Amt") <> "" Then
            .chkDistJudges.Value = Checked
            .txtDistJudges = Vok("Civ_DistJudges_Amt")
        Else
            .chkCivilJudges.Value = Unchecked
        End If
          
        If Vok("Civ_HighCourt_Amt") <> "" Then
            .chkHighCourt.Value = Checked
            .txtHighCourt.Text = Vok("Civ_HighCourt_Amt")
        Else
            .chkHighCourt.Value = Unchecked
        End If
        
        If Vok("Civ_SupCourt_Amt") <> "" Then
             .chkSupremeCourt.Value = Checked
             .txtSupremeCourt.Text = Vok("Civ_SupCourt_Amt")
        Else
            .chkSupremeCourt.Value = Unchecked
        End If
        
        If Vok("Crp_Megistrates_Amt") <> "" Then
            .chkMegistrate.Value = Checked
            .txtMegistrate.Text = Vok("Crp_Megistrates_Amt")
        Else
            .chkMegistrate.Value = Unchecked
        End If
        
        If Vok("Crp_DistSessJudge_Amt") <> "" Then
            .chkDistSessJudges.Value = Checked
            .txtDistSessJudges.Text = Vok("Crp_DistSessJudge_Amt")
        Else
            .chkDistSessJudges.Value = Unchecked
        End If
        
        If Vok("Crp_HighCourt_Amt") <> "" Then
            .chkCrHighCourt.Value = Checked
            .txtCrHighCourt.Text = Vok("Crp_HighCourt_Amt")
        Else
            .chkHighCourt.Value = Unchecked
        End If
        
        If Vok("Civ_SupCourt_Amt") <> "" Then
            .chkCrSupCourt.Value = Checked
            .txtCrSupCourt.Text = Vok("Civ_SupCourt_Amt")
        Else
            .chkCrSupCourt.Value = Unchecked
        End If
        
        
        If Vok("Spe_Lab_Trib_Amt") <> "" Then
            .chkLabTrib.Value = Checked
            .txtLabTrib.Text = Vok("Spe_Lab_Trib_Amt")
        Else
            .chkLabTrib.Value = Unchecked
        End If
        
        If Vok("Spe_IT_Trib_Amt") <> "" Then
            .chkITTribunal.Value = Checked
            .txtITTribunal.Text = Vok("Spe_IT_Trib_Amt")
        Else
            .chkITTribunal.Value = Unchecked
        End If
        
        If Vok("Spe_ST_Trib_Amt") <> "" Then
            .chkSTTribunal.Value = Checked
            .txtSTTribunal.Text = Vok("Spe_ST_Trib_Amt")
        Else
            .chkSTTribunal.Value = Unchecked
        End If
        
        If Vok("Spe_Adm_Trib_Amt") <> "" Then
            .chkAdmTribunal.Value = Checked
            .txtAdmTribunal.Text = Vok("Spe_Adm_Trib_Amt")
        Else
            .chkAdmTribunal.Value = Unchecked
        End If
        If Vok("Spe_RentCont_Trib_Amt") <> "" Then
            .chkRentControl.Value = Checked
            .txtRentControl.Text = Vok("Spe_RentCont_Trib_Amt")
        Else
            .chkRentControl.Value = Unchecked
        End If
        If Vok("Spe_Opt1_Amt") <> "" Then
            .chkOpt1.Value = Checked
            .txtOptName1.Text = Vok("Spe_Opt_Name1")
            .txtOpt1Amt.Text = Vok("Spe_Opt1_Amt")
        Else
            .chkOpt1.Value = Unchecked
        End If
        If Vok("Spe_Opt2_Amt") <> "" Then
            .chkOpt2.Value = Checked
            .txtOptName2.Text = Vok("Spe_Opt_Name2")
            .txtOpt2Amt.Text = Vok("Spe_Opt2_Amt")
        Else
            .chkOpt2.Value = Unchecked
        End If
        
        
        If Vok("Spe_Opt3_Amt") <> "" Then
            .chkOpt3.Value = Checked
            .txtOptName3.Text = Vok("Spe_Opt_Name3")
            .txtOpt3Amt.Text = Vok("Spe_Opt3_Amt")
        Else
            .chkOpt3.Value = Unchecked
        End If
        
    Set Vok = Nothing
    VStr = "select * from Case_Incourt_Det where Year='" + sCode + " '"
    Vok.Open VStr, cN, adOpenKeyset
        If Vok.RecordCount <> 0 Then
            frmLawyers.flexCaseFee.Rows = Vok.RecordCount + 1
            frmLawyers.fraCFee.Visible = False
            frmLawyers.flexCaseFee.Top = 1200
            frmLawyers.flexCaseFee.Visible = True
frmLawyers.flexCaseFee.FormatString = "Sno|Case Number |Court in which the case came up|Court Date  | Fee Received |Pay Mode"
            For fInt = 1 To Vok.RecordCount
                frmLawyers.cmbYear = Trim(sCode)
                frmLawyers.flexCaseFee.TextMatrix(fInt, 0) = fInt
                frmLawyers.flexCaseFee.TextMatrix(fInt, 1) = Vok("Case_No")
                frmLawyers.flexCaseFee.TextMatrix(fInt, 2) = Vok("Court_Cs_Name")
                frmLawyers.flexCaseFee.TextMatrix(fInt, 3) = Vok("cDate")
                frmLawyers.flexCaseFee.TextMatrix(fInt, 4) = Vok("Fee_Rec")
                frmLawyers.flexCaseFee.TextMatrix(fInt, 5) = Vok("Pay_Type")
                Vok.MoveNext
            Next fInt
            'frmLawyers.cmbCaseNo.Visible = False
            'frmLawyers.cmbPType.Visible = False
        End If
    End With
    Set Vok = Nothing

End Sub
Private Sub caseAssign()
If sCode = "" Then
MsgBox " Name Not Selected", vbInformation + vbOKOnly, "Invalid Selection"
    frmCaseDetails.cmddel.Enabled = False
Exit Sub
End If
Set Vok = Nothing
VStr = "select * from" + " " + qTable + " " + "where Year='" + sCode + " '"
Vok.Open VStr, cN, adOpenKeyset
    With frmCaseDetails
        .cmbYear.Text = Vok("Year")
        .txtCaseNo.Text = Vok("Case_No")
        .txtCaseDesc.Text = Vok("Case_Desc")
        .txtClName.Text = Vok("Client_Name")
        .txtCdate.Text = Vok("cDate")
        .txtFeeRec.Text = Vok("Fee_Rec")
        .txtRemarks.Text = Vok("Remarks")
    End With
    Set Vok = Nothing
End Sub
Private Sub expAssign()
If sCode = "" Then
MsgBox " Name Not Selected", vbInformation + vbOKOnly, "Invalid Selection"
    frmPersonal.cmddel.Enabled = False
Exit Sub
End If
Set Vok = Nothing
Call Exp_Values(sCode)

'VStr = "select * from" + " " + qTable + " " + "where Year='" + sCode + " '"
'Vok.Open VStr, cN, adOpenKeyset
'
'        With frmExpenditure
'        .cmbYear.Text = Vok("Year")
'
'
'        If Vok("Rent") <> "" Then
'            .chkRent.Value = Checked
'            .txtRent.Text = Vok("Rent")
'        End If
'        If Vok("Electricity") <> "" Then
'            .chkElectricity.Value = Checked
'            .txtElectricity.Text = Vok("Electricity")
'        End If
'
'        If Vok("Telephone") <> "" Then
'            .chkPhone.Value = Checked
'             .txtPhone.Text = Vok("Telephone")
'        End If
'
'        If Vok("Postage_Telegram") <> "" Then
'            .chkPostage.Value = Checked
'             .txtPostage.Text = Vok("Postage_Telegram")
'        End If
'
'        If Vok("Stationery") <> "" Then
'            .chkStationary.Value = Checked
'             .txtStationery.Text = Vok("Stationery")
'        End If
'
'        If Vok("Xerox") <> "" Then
'            .chkXerox.Value = Checked
'            .txtXerox.Text = Vok("Xerox")
'        End If
'
'        If Vok("Pur_Law_Books") <> "" Then
'            .chkPurLawBooks.Value = Checked
'             .txtPurLawBooks.Text = Vok("Pur_Law_Books")
'        End If
'
'        If Vok("Subscr_Bar_Assn") <> "" Then
'            .chkSubBarAssn.Value = Checked
'             .txtSubBarAssn.Text = Vok("Subscr_Bar_Assn")
'        End If
'
'        If Vok("Subscr_Wel_Assn") <> "" Then
'            .chkSubWelAssn.Value = Checked
'             .txtSubWelAssn.Text = Vok("Subscr_Wel_Assn")
'        End If
'
'        If Vok("Per_Journals") <> "" Then
'            .chkPerJournals.Value = Checked
'             .txtPerJournals.Text = Vok("Per_Journals")
'        End If
'
'        If Vok("Travelling") <> "" Then
'            .chkTravelling.Value = Checked
'             .txtTravelling.Text = Vok("Travelling")
'        End If
'
'        If Vok("Travelling_Abroad") <> "" Then
'            .chkATravelling.Value = Checked
'             .txtATravelling.Text = Vok("Travelling_Abroad")
'        End If
'
'        If Vok("Entertainment_Exp") <> "" Then
'            .chkEntertainment.Value = Checked
'             .txtEntertainment.Text = Vok("Entertainment_Exp")
'        End If
'
'        If Vok("Gift_Employees") <> "" Then
'            .chkGifts.Value = Checked
'             .txtGifts.Text = Vok("Gift_Employees")
'        End If
'
'        If Vok("Profession_Tax") <> "" Then
'            .chkProfTax.Value = Checked
'             .txtProfTax.Text = Vok("Profession_Tax")
'        End If
'
'        If Vok("Interest_Paid") <> "" Then
'            .chkIntPaid.Value = Checked
'             .txtIntPaid.Text = Vok("Interest_Paid")
'        End If
'        If Vok("Tot_Off") <> "" Then
'            .txtTotoExp.Caption = Vok("Tot_Off")
'        End If
'
'Set Vok = Nothing
'VStr = "select * from Salaries " + "where Year='" + sCode + " '"
'Vok.Open VStr, cN, adOpenKeyset
'        If Vok("Pa_Ps_Rec") <> "" Then
'            .chkPaPsRe.Value = Checked
'             .txtPaPsRec.Text = Vok("Pa_Ps_Rec")
'        End If
'        If Vok("Manager") <> "" Then
'            .chkManager.Value = Checked
'             .txtManager.Text = Vok("Manager")
'        End If
'        If Vok("Accountant") <> "" Then
'            .chkAccountant.Value = Checked
'             .txtAccountant.Text = Vok("Accountant")
'        End If
'        If Vok("Comp_Programmer") <> "" Then
'            .chkCompProgrammer.Value = Checked
'             .txtCompProgrammer.Text = Vok("Comp_Programmer")
'        End If
'        If Vok("Clerks") <> "" Then
'            .chkClerks.Value = Checked
'             .txtClerks.Text = Vok("Clerks")
'        End If
'        If Vok("Assistants") <> "" Then
'            .chkAssistants.Value = Checked
'             .txtAssistants.Text = Vok("Assistants")
'        End If
'        If Vok("Attendants") <> "" Then
'            .chkAttendants.Value = Checked
'             .txtAttendents.Text = Vok("Attendants")
'        End If
'        If Vok("Car_Drivers") <> "" Then
'            .chkCarDriver.Value = Checked
'             .txtCarDriver.Text = Vok("Car_Drivers")
'        End If
'        If Vok("Watch_Ward") <> "" Then
'            .chkWatchWard.Value = Checked
'             .txtWatchWard.Text = Vok("Watch_Ward")
'        End If
'        If Vok("Tot_Sal") <> "" Then
'            .txtTotalSal.Text = Vok("Tot_Sal")
'        End If
'
'Set Vok = Nothing
'VStr = "select * from Depreciation_Det " + "where Year='" + sCode + " '"
'Vok.Open VStr, cN, adOpenKeyset
'
'        If Vok("Motor_Car") <> "" Then
'            .ChkMotorCar.Value = Checked
'            .txtMotorCar.Text = Vok("Motor_Car")
'        End If
'        If Vok("Motor_Cycle") <> "" Then
'            .chkMotorCycle.Value = Checked
'            .txtMotorCycle.Text = Vok("Motor_Cycle")
'        End If
'        If Vok("Furniture") <> "" Then
'            .chkFurniture.Value = Checked
'            .txtFurniture.Text = Vok("Furniture")
'        End If
'
'        If Vok("Electrical") <> "" Then
'            .chkElectrical.Value = Checked
'            .txtElectrical.Text = Vok("Electrical")
'        End If
'        If Vok("Air_Condition") <> "" Then
'            .chkAirCondition.Value = Checked
'            .txtAirCondition.Text = Vok("Air_Condition")
'        End If
'
'        If Vok("Opt_name1") <> "" Then
'            .chkOpt1.Value = Checked
'            .txtOptName1.Text = Vok("Opt_name1")
'            .txtOpt1Amt.Text = Vok("Opt_name1_Amt")
'        End If
'
'        If Vok("Opt_name2") <> "" Then
'            .chkOpt2.Value = Checked
'            .txtOptName2.Text = Vok("Opt_name2")
'            .txtOpt2Amt.Text = Vok("Opt_name2_Amt")
'        End If
'        If Vok("Opt_name3") <> "" Then
'            .chkOpt3.Value = Checked
'            .txtOptName3.Text = Vok("Opt_name3")
'            .txtOpt3Amt.Text = Vok("Opt_name3_Amt")
'        End If
'        If Vok("Tot_Dep") <> "" Then
'            .txtTotalDep.Text = Vok("Tot_Dep")
'        End If
'
'
'
'Set Vok = Nothing
'VStr = "select * from Other_Expenses " + "where Year='" + sCode + " '"
'Vok.Open VStr, cN, adOpenKeyset
'
'        If Vok("Edu_Dependent") <> "" Then
'            .chkEduDep.Value = Checked
'            .txtEduDep.Text = Vok("Edu_Dependent")
'        End If
'
'        If Vok("Med_Exp") <> "" Then
'            .chkMedExp.Value = Checked
'            .txtMedExp.Text = Vok("Med_Exp")
'        End If
'        If Vok("Donation") <> "" Then
'            .chkDonation.Value = Checked
'            .txtDonation.Text = Vok("Donation")
'        End If
'        If Vok("Life_Insu_Pre") <> "" Then
'            .chkLIPremium.Value = Checked
'            .txtLIPremium.Text = Vok("Life_Insu_Pre")
'        End If
'        If Vok("Loan_Payment") <> "" Then
'            .chkRepayLoan.Value = Checked
'            .txtRepayLoan.Text = Vok("Loan_Payment")
'        End If
'        If Vok("Car_maint") <> "" Then
'            .chkCarMaint.Value = Checked
'            .txtCarMaint.Text = Vok("Car_maint")
'        End If
'        If Vok("Advance_It") <> "" Then
'            .chkAdvIT.Value = Checked
'            .txtAdvIT.Text = Vok("Advance_It")
'        End If
'        If Vok("Muncipal_Tax") <> "" Then
'            .chkMunicipalTax.Value = Checked
'            .txtMuncipalTax.Text = Vok("Muncipal_Tax")
'        End If
'        If Vok("Tot_Oth") <> "" Then
'            .txtTotOther.Text = Vok("Tot_Oth")
'        End If
'
'End With
End Sub
Private Sub legalAssign()
    If sCode = "" Then
MsgBox " Name Not Selected", vbInformation + vbOKOnly, "Invalid Selection"
    frmPersonal.cmddel.Enabled = False
Exit Sub
End If
Set Vok = Nothing
VStr = "select * from" + " " + qTable + " " + "where Year='" + sCode + " '"
Vok.Open VStr, cN, adOpenKeyset

Call Leg_Values(sCode)
        
'        With frmLegalProf
'        .cmbYear.Text = Vok("Year")
'            If Vok("Prof_Name") = "Lawyer" Then
'                .optLawyer.Value = True
'            ElseIf Vok("Prof_Name") = "Solicitor" Then
'                .optSolicitor.Value = True
'            ElseIf Vok("Prof_Name") = "Advocate on record" Then
'                .optAdvocateRec.Value = True
'            ElseIf Vok("Prof_Name") = "Senior Advocate" Then
'                .optSrAdvocate.Value = True
'            End If
'        If Vok("Diary_Stat") = "Yes" Then
'            .optYes = True
'        Else
'            .optNo = True
'        End If
'        'Vok ("Diary_Stat")
'        If Vok("Corp_Sect_Amt") <> "" Then
'            .chkCorp.Value = Checked
'            .txtCorp.Text = Vok("Corp_Sect_Amt")
'        End If
'        If Vok("Aut_Inst_Amt") <> "" Then
'            .chkAutonomous.Value = Checked
'            .txtAutAmt.Text = Vok("Aut_Inst_Amt")
'        End If
'
'        If Vok("Trust_Board_Amt") <> "" Then
'            .chkTrustBoard.Value = Checked
'            .txtTBoard.Text = Vok("Trust_Board_Amt")
'        End If
'
'        If Vok("Other_Ret_Name") <> "" Then
'            .chkOtherRet.Value = Checked
'            .txtOretName.Text = Vok("Other_Ret_Name")
'            .txtOtherAmt.Text = Vok("Rem_Part_Lect_Amt")
'        End If
'
'        If Vok("Rem_Part_Lect_Amt") <> "" Then
'            .chkPartLect.Value = Checked
'            .txtPartLectAmt.Text = Vok("Rem_Part_Lect_Amt")
'        End If
'
'        If Vok("Rem_Ans_Scripts_Amt") <> "" Then
'            .chkAnsScripts.Value = Checked
'            .txtAnsScriptsAmt.Text = Vok("Rem_Ans_Scripts_Amt")
'        End If
'
'        If Vok("Inv_RealEstate_Amt") <> "" Then
'            .chkRealEstate.Value = Checked
'            .txtRealEstateAmt.Text = Vok("Inv_RealEstate_Amt")
'        End If
'
'        If Vok("Dep_Bank_Amt") <> "" Then
'            .chkDepBank.Value = Checked
'            .txtDepBankAmt.Text = Vok("Dep_Bank_Amt")
'        End If
'
'        If Vok("Fee_Sr_Adv") <> "" Then
'            .fraFeeDisp.Visible = True
'            .chkSrAdvocateFee.Value = Checked
'            .txtSrAdvFee.Text = Vok("Fee_Sr_Adv")
'        End If
'
'        If Vok("Fee_Self") <> "" Then
'            .fraFeeDisp.Visible = True
'            .chkSelfFee.Value = Checked
'            .txtSelfFee.Text = Vok("Fee_Self")
'        End If
'        If Vok("Fee_Clerks") <> "" Then
'            .fraFeeDisp.Visible = True
'            .chkClerkFee.Value = Checked
'            .txtClrFee.Text = Vok("Fee_Clerks")
'        End If
'
'        If Vok("Exp_Onbe_Cl") <> "" Then
'            .chkExpCl.Value = Checked
'            .txtClExp.Text = Vok("Exp_Onbe_Cl")
'        End If
'
'        If Vok("Debt_Above_Stat") <> "Yes" Then
'            .optDebAYes = True
'        ElseIf Vok("Debt_Above_Stat") <> "No" Then
'            .optDebANo = True
'        End If
'
'        If Vok("Paid_Resp_Heads") <> "Yes" Then
'            .optPHeadYes.Value = True
'        Else
'            .optPHeadNo.Value = True
'        End If
'
'        If Vok("Float_Cmpy_Fee") <> "" Then
'            .chkFloatCompany.Value = Checked
'            .txtFloatCompany.Text = Vok("Float_Cmpy_Fee")
'        End If
'
'        If Vok("Nego_Cmpy_Fee") <> "" Then
'            .chkNegCompany.Value = Checked
'            .txtNegCompany.Text = Vok("Nego_Cmpy_Fee")
'        End If
'
'        If Vok("Debenture_Loan") <> "" Then
'            .chkDebenture.Value = Checked
'            .txtDebenture.Text = Vok("Debenture_Loan")
'        End If
'
'        If Vok("Fresh_Eqty_Stock_Amt") <> "" Then
'            .chkFreshEqty.Value = Checked
'            .txtFreshEqty.Text = Vok("Fresh_Eqty_Stock_Amt")
'        End If
'
'        If Vok("Underwriting_Amt") <> "" Then
'            .chkUnderwriting.Value = Checked
'            .txtUnderwriting.Text = Vok("Underwriting_Amt")
'        End If
'
'        If Vok("Loan_Int_Deb_Stat") = "Yes" Then
'            .optIntYes.Value = True
'            .txtIntDebAmt.Visible = True
'            .txtIntDebAmt.Text = IIf(IsNull(Vok("Deb_Int_Amt")), "", Vok("Deb_Int_Amt"))
'            .fraDepAsset.Visible = True
'        Else
'            .optIntPNo.Value = True
'            .txtIntDebAmt.Visible = False
'            .fraDepAsset.Visible = False
'        End If
'
'        If Vok("Dep_Asset_Amt") <> "" Then
'            .fraDepAsset.Visible = True
'            .optAsstYes.Value = True
'            .txtDepAsstAmt.Visible = True
'            .txtDepAsstAmt.Text = Vok("Dep_Asset_Amt")
'        Else
'            .optAsstYes.Value = False
'            .fraDepAsset.Visible = False
'        End If
'
'
'       If Vok("Asst_prof_Act_Stat") = "Yes" Then
'            .optAsstPYes.Value = True
'       End If
'
'        If Vok("Liq_Amt") <> "" Then
'            .chkLiquidator.Value = Checked
'            .txtLiquidator.Text = Vok("Liq_Amt")
'        End If
'        If Vok("Receive_Amt") <> "" Then
'            .chkReceiver.Value = Checked
'            .txtReceiver.Text = Vok("Receive_Amt")
'        End If
'        If Vok("Commisioner_Amt") <> "" Then
'            .chkCommisioner.Value = Checked
'            .txtCommisioner.Text = Vok("Commisioner_Amt")
'        End If
'
'
'
'        If Vok("Cash_book_stat") = "Yes" Then
'            .chkCashBook.Value = Checked
'        End If
'        If Vok("client_ledger_stat") = "Yes" Then
'            .chkClientLedger.Value = Checked
'        End If
'        If Vok("bills_reg_stat") = "Yes" Then
'            .chkBillRegister.Value = Checked
'        End If
'        If Vok("journals_stat") = "Yes" Then
'            .chkJournals.Value = Checked
'        End If
'
'    End With

End Sub
Private Sub ntAssign()
    If sCode = "" Then
MsgBox " Faculty Not Selected", vbInformation + vbOKOnly, "Invalid Selection"
    frmfaculty.cmddel.Enabled = False
Exit Sub
End If
Set Vok = Nothing
VStr = "select * from" + " " + qTable + " " + "where emp_Code='" & sCode & " '"
Vok.Open VStr, cN, adOpenKeyset, adLockOptimistic
    With frmCrEnquiry
        .txtCounsellor.Text = Vok("Emp_Name")
    End With
End Sub
Private Sub fc1Assign()
    If sCode = "" Then
    MsgBox " Faculty Not Selected", vbInformation + vbOKOnly, "Invalid Selection"
        Exit Sub
    End If
Set Vok = Nothing
    If cngForm = "frmFac1" Then
        VStr = "select * from" + " " + qTable + " " + "where F_Code='" + sCode + " '"
        Vok.Open VStr, cN, adOpenKeyset
            With frmBatchInd
                .cmbFac1.Text = Vok("F_Code")
                .lblFac1.Caption = Vok("F_Name")
                
            End With
    ElseIf cngForm = "frmFac2" Then
        VStr = "select * from" + " " + qTable + " " + "where F_Code='" + sCode + " '"
        Vok.Open VStr, cN, adOpenKeyset
            With frmBatchInd
                .cmbFac1.Visible = False
                .lblFac1.Visible = True
                .cmbFac2.Text = Vok("F_Code")
                .lblFac2.Caption = Vok("F_Name")
                
                
            End With
    End If
End Sub
Private Sub fcQAssign()
    If sCode = "" Then
MsgBox " Faculty Not Selected", vbInformation + vbOKOnly, "Invalid Selection"
    frmfaculty.cmddel.Enabled = False
Exit Sub
End If
Set Vok = Nothing
VStr = "select * from" + " " + qTable + " " + "where F_Code='" + sCode + " '"
Vok.Open VStr, cN, adOpenKeyset
    With frmQuery
        .cmbFaculty.Text = Vok("F_Code")
        .lblfname.Caption = Vok("F_name")
         
                
    End With
End Sub
Private Sub InvPropAssign()
    If sCode = "" Then
MsgBox " Name Not Selected", vbInformation + vbOKOnly, "Invalid Selection"
    frmPersonal.cmddel.Enabled = False
Exit Sub
End If
Set Vok = Nothing
VStr = "select * from" + " " + qTable + " " + "where Year='" + sCode + " '"
Vok.Open VStr, cN, adOpenKeyset
    With frmInvProperty
        
    End With

End Sub
Private Sub CntAssign()

If sCode = "" Then
    MsgBox " Center Not Selected", vbInformation + vbOKOnly, "Invalid Selection"
    frmCngCenter.cmddel.Enabled = False
    Exit Sub
End If

Set Vok = Nothing
VStr = "select * from" + " " + qTable + " " + "where C_Code='" + sCode + " '"
Vok.Open VStr, cN, adOpenKeyset
    With frmCngCenter
        .txtCCode.Text = Vok("C_Code")
        .txtIncharge = Vok("Incharge")
        .txtAddr.Text = IIf(IsNull(Vok("Addr")), "-", Vok("Addr"))
                
    End With
  
End Sub
Private Sub regBthAssign()
If sCode = "" Then
    MsgBox " Batch Not Selected", vbInformation + vbOKOnly, "Invalid Selection"
        frmBatchInd.cmddel.Enabled = False
    Exit Sub
End If
Set Vok = Nothing
    

Select Case cngForm

Case "frmRegTfl"
    Set Vok = Nothing
    VStr = "SELECT B_Code,DOST,DOED,C_Fee FROM BATCH_MAST WHERE B_code='" & sCode & "' "
    Vok.Open VStr, cN, adOpenKeyset, adLockOptimistic
    If Vok.RecordCount = 0 Then GoTo 2
        frmCrRegistration.txtTflBatch.Text = Vok("B_Code")
        frmCrRegistration.mskStjDate.Text = Format(Vok("DOST"), "dd-mm-yyyy")
        frmCrRegistration.mskTfleDate.Text = Vok("DOED")
        frmCrRegistration.lblTAfee.Caption = Vok("C_Fee")
    
     Set Vok = Nothing
2 Case "frmRegGre"
    Set Vok = Nothing
    VStr = "SELECT B_Code,DOST,DOED,C_Fee FROM BATCH_MAST WHERE B_code='" & sCode & "' "
    Vok.Open VStr, cN, adOpenKeyset, adLockOptimistic
    If Vok.RecordCount = 0 Then GoTo 3
        frmCrRegistration.txtGreBatch.Text = Vok("B_Code")
        frmCrRegistration.mskGrDate.Text = Format(Vok("DOST"), "dd-mm-yyyy")
        frmCrRegistration.mskGreeDate.Text = Vok("DOED")
        frmCrRegistration.lblGrAfee.Caption = Vok("C_Fee")
    
    Set Vok = Nothing
3 Case "frmRegGmat"
    Set Vok = Nothing
    VStr = "SELECT B_Code,DOST,DOED,C_Fee FROM BATCH_MAST WHERE B_code='" & sCode & "'"
    Vok.Open VStr, cN, adOpenKeyset, adLockOptimistic
    If Vok.RecordCount = 0 Then GoTo 4
        frmCrRegistration.txtGmatBatch.Text = Vok("B_Code")
        frmCrRegistration.mskGmDate.Text = Format(Vok("DOST"), "dd-mm-yyyy")
        frmCrRegistration.mskGmateDate.Text = Vok("DOED")
        frmCrRegistration.lblGmAfee.Caption = Vok("C_Fee")
    
        Set Vok = Nothing
4 Case "frmRegSat"
    Set Vok = Nothing
    VStr = "SELECT B_Code,DOST,DOED,C_Fee FROM BATCH_MAST WHERE B_code='" & sCode & "'"
    Vok.Open VStr, cN, adOpenKeyset, adLockOptimistic
    If Vok.RecordCount = 0 Then GoTo 5
        frmCrRegistration.txtSatBatch.Text = Vok("B_Code")
        frmCrRegistration.mskSDate.Text = Format(Vok("DOST"), "dd-mm-yyyy")
        frmCrRegistration.mskSateDate.Text = Vok("DOED")
        frmCrRegistration.lblSaFee.Caption = Vok("C_Fee")
    
        Set Vok = Nothing
5
End Select

End Sub
Private Sub bthAssign()
If sCode = "" Then
MsgBox " Batch Not Selected", vbInformation + vbOKOnly, "Invalid Selection"
    frmBatchInd.cmddel.Enabled = False
Exit Sub
End If
Set Vok = Nothing
VStr = "select * from" + " " + qTable + " " + "where B_Code='" + sCode + " '"
Vok.Open VStr, cN, adOpenKeyset
    With frmBatchInd
         .txtBcode.Text = Vok("B_code")
        .cmbCcode.Text = Vok("C_code")
        .txtCourseFee.Text = IIf(IsNull(Vok("C_Fee")), "", Vok("C_Fee"))
        If .lblFac1.Caption = Vok("Fac1") <> "" Then .cmbFac1.Visible = False
        .lblFac1.Caption = Vok("Fac1")
        If .lblFac2.Caption = Vok("Fac2") <> "" Then .cmbFac2.Visible = False
        .lblFac2.Caption = Vok("Fac2")
        .mskStDate.Mask = "##-##-####"
        .mskStDate.Text = Format$(CDate(Vok("Dost")), "dd-mm-yyyy")
        .mskedDate.Mask = "##-##-####"
        .mskedDate.Text = Format$(CDate(Vok("Doed")), "dd-mm-yyyy")
        .cmbTime.Text = Vok("Btime")
        .txtroom.Text = Vok("RoomNo")
        .txtRemarks = Vok("Remarks")
        
    End With
End Sub

Private Sub txtIdentity_LostFocus()
    Select Case cngForm
            Case "frmCrEnquiry"
                likeEnqRcpt
            Case "frmBatchInd"
                  'lovBthHead
            Case "frmCrMaster"
                  'LovCrHead
            Case "frmCrRegistration"
                  likeReg
            Case "frmFaculty"
                  'LovFcHead
            Case "frmCngCenter"
                  'lovCnthead
            Case "frmStudSlot"
                  likeSlhead
            Case "StudStat"
                  'SlStatHead
                  
            
            
        End Select
End Sub
Private Sub txtName_LostFocus()


    Select Case cngForm
        Case "frmPersonal"
            lQ = "Year"
            likePer
        Case "frmCaseDetails"
            lQ = "Year"
            likeCase
        Case "frmPersonal"
                    
        Case "frmInvProperty"
            lQ = "Year"
            likeinv
        Case "frmLegalProf"
            lQ = "Year"
            likeinv
        Case "frmExpenditure"
            lQ = "Year"
            likeinv
        Case "frmCaseDetails"
        
        Case "frmLawyers"
                
        Case "frmSolicitor"
                likeinv
        Case "frmCourt"
                
        Case "frmCtName"
                
        Case "frmPerLaywer"
                
        Case "frmBankTrans"
                    lQ = "Tran"
                    likeinv
                    lblIdentity.Visible = False
                    txtIdentity.Visible = False
                    lblName.Caption = "Account No"
                    
                 
            Case "frmBankMast"
                    lQ = "Acc"
                   likeinv
                  
            Case "frmBankAccount"
                    lQ = "Acc"
                    likeinv
                
    
                    
    End Select

End Sub
Private Sub likeinv()
Set vRs = Nothing
If txtName.Text = "" Then Exit Sub
    If lQ = "Year" Then
    
    lSql = "select * from " + qTable + " where Year like '" & UCase(Trim(txtName.Text)) & "%" & "'"
    ElseIf lQ = "Acc" Then
    lSql = "select * from " + qTable + " where Bank_Code like '" & UCase(Trim(txtName.Text)) & "%" & "'"
    ElseIf lQ = "Tran" Then
    lSql = "select * from Bank_Account where  Account_No like '" & UCase(Trim(txtName.Text)) & "%" & "'"
    MsgBox lSql
    End If
    vRs.Open lSql, cN, adOpenKeyset, adLockOptimistic
        fc = vRs.Fields.Count
        rC = vRs.RecordCount
            Lov.ListItems.Clear
   With Lov
        For i = 1 To 3
            .ColumnHeaders.Add i
             .ColumnHeaders(i).Text = vRs(i - 1).Name
        Next i
        
        
               
        
        For i = 1 To rC
            .ListItems.Add i
            .ListItems(i).Text = vRs(0)
            .ListItems(i).SubItems(1) = vRs(1)
            .ListItems(i).SubItems(2) = vRs(2)
        vRs.MoveNext
        Next i
   End With

End Sub
Private Sub likeCase()
Set vRs = Nothing
    
    lSql = "select * from Case_Master where Year like '" & UCase(Trim(txtName.Text)) & "%" & "'"
    vRs.Open lSql, cN, adOpenKeyset, adLockOptimistic
        fc = vRs.Fields.Count
        rC = vRs.RecordCount
            Lov.ListItems.Clear
   With Lov
        For i = 1 To 3
            .ColumnHeaders.Add i
             .ColumnHeaders(i).Text = vRs(i - 1).Name
        Next i
        
        
               
        
        For i = 1 To rC
            .ListItems.Add i
            .ListItems(i).Text = vRs("Year")
            .ListItems(i).SubItems(1) = vRs("Case_No")
            .ListItems(i).SubItems(2) = vRs("Client_Name")
        vRs.MoveNext
        Next i
   End With
End Sub
Private Sub likeSlots()
        Set vRs = Nothing
    
    lSql = "select * from cntSlot_Desc where C_Code like '" & Trim(txtName.Text) & "%" & "' "
    vRs.Open lSql, cN, adOpenKeyset, adLockOptimistic
        fc = vRs.Fields.Count
        rC = vRs.RecordCount
            Lov.ListItems.Clear
   With Lov
        For i = 1 To fc
            .ColumnHeaders.Add i
        Next i
        For i = 1 To fc
            .ColumnHeaders(i).Text = vRs(i - 1).Name
        Next i
               
        
        For i = 1 To rC
            .ListItems.Add i
            .ListItems(i).Text = vRs("C_Code")
            .ListItems(i).SubItems(1) = vRs("Slot_No")
        vRs.MoveNext
        Next i
   End With
   

End Sub
Private Sub likePer()
    Set vRs = Nothing
    
    lSql = "select * from Personal_Det where F_Name like '" & UCase(Trim(txtName.Text)) & "%" & "'"
    vRs.Open lSql, cN, adOpenKeyset, adLockOptimistic
        fc = vRs.Fields.Count
        rC = vRs.RecordCount
            Lov.ListItems.Clear
   With Lov
        For i = 1 To 3
            .ColumnHeaders.Add i
        Next i
        
            .ColumnHeaders(1).Text = "First Name"
            .ColumnHeaders(2).Text = "Middle Name"
            .ColumnHeaders(3).Text = "Last Name"
        
               
        
        For i = 1 To rC
            .ListItems.Add i
            .ListItems(i).Text = vRs("F_Name")
            .ListItems(i).SubItems(1) = vRs("M_Name")
            .ListItems(i).SubItems(2) = vRs("L_Name")
        vRs.MoveNext
        Next i
   End With
   
End Sub
Private Sub likeEnqRcpt()
    Set vRs = Nothing
    
    lSql = "select * from course_enquiry where Receipt_No = '" & Trim(txtIdentity.Text) & "' or st_name like '" & UCase(Trim(txtIdentity.Text)) & "%" & "' "
    vRs.Open lSql, cN, adOpenKeyset, adLockOptimistic
        fc = vRs.Fields.Count
        rC = vRs.RecordCount
            Lov.ListItems.Clear
   With Lov
        For i = 1 To fc
            .ColumnHeaders.Add i
        Next i
        For i = 1 To fc
            .ColumnHeaders(i).Text = vRs(i - 1).Name
        Next i
               
        
        For i = 1 To rC
            .ListItems.Add i
            .ListItems(i).Text = vRs("Receipt_No")
            .ListItems(i).SubItems(1) = vRs("St_Name")
        vRs.MoveNext
        Next i
   End With
End Sub
Private Sub likeReg()
     Set vRs = Nothing
    lSql = "select * from stud_reg where Reg_No = '" & Trim(txtIdentity.Text) & "' or s_name like'" & UCase(Trim(txtName.Text)) & "%" & "'"
    vRs.Open lSql, cN, adOpenKeyset, adLockOptimistic
            fc = vRs.Fields.Count
            rC = vRs.RecordCount
            Lov.ListItems.Clear
   With Lov
        For i = 1 To fc
            .ColumnHeaders.Add i
        Next i
        For i = 1 To fc
            .ColumnHeaders(i).Text = vRs(i - 1).Name
        Next i
               
        
        For i = 1 To rC
            .ListItems.Add i
            .ListItems(i).Text = vRs("Reg_No")
            .ListItems(i).SubItems(1) = vRs("S_Name")
        vRs.MoveNext
        Next i
   End With
   
End Sub
Private Sub likeCse()
        lblName.Caption = "Course Code"
        lblIdentity.Visible = False
    txtIdentity.Visible = False
    Set vRs = Nothing
    lSql = "Select * from Course_mast where C_Code like '" & Trim(txtName.Text) & "%" & "'"
    vRs.Open lSql, cN, adOpenKeyset, adLockOptimistic
        fc = vRs.Fields.Count
        rC = vRs.RecordCount
   With Lov
        For i = 1 To fc
            .ColumnHeaders.Add i
        Next i
        For i = 1 To fc
           .ColumnHeaders(i).Text = vRs(i - 1).Name
        Next i
        
        Lov.ListItems.Clear
        
        For i = 1 To rC
        .ListItems.Add i
            .ListItems(i).Text = vRs(0)
            .ListItems(i).SubItems(1) = vRs(1)
        vRs.MoveNext
        Next i
   
End With

End Sub
