VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS812 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "สอบถามข้อมูลเครื่องจักรกลที่ขอจำหน่าย"
   ClientHeight    =   7170
   ClientLeft      =   1260
   ClientTop       =   1785
   ClientWidth     =   11640
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7170
   ScaleWidth      =   11640
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   570
      Left            =   60
      TabIndex        =   13
      Top             =   6555
      Width           =   11445
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   10
         Top             =   45
         Width           =   1335
      End
      Begin EMS.uEMSPrintSearch ctlPrintFile 
         Height          =   495
         Left            =   150
         TabIndex        =   17
         Top             =   30
         Width           =   9765
         _ExtentX        =   17224
         _ExtentY        =   873
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6615
      Left            =   90
      TabIndex        =   11
      Top             =   -45
      Width           =   11550
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   1125
         Left            =   180
         TabIndex        =   14
         Top             =   135
         Width           =   11220
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   2
            Left            =   2625
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   660
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   6645
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   660
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9870
            TabIndex        =   7
            Top             =   210
            Width           =   1155
         End
         Begin VB.CommandButton CmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9870
            TabIndex        =   8
            Top             =   630
            Width           =   1155
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1905
            TabIndex        =   0
            Top             =   285
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   4
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtDescAdderss 
            Height          =   315
            Left            =   3045
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   660
            Width           =   2505
            _ExtentX        =   4419
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSMask.MaskEdBox MskAddress 
            Height          =   315
            Left            =   1905
            TabIndex        =   1
            Top             =   660
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDescAdderss2 
            Height          =   315
            Left            =   7080
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   660
            Width           =   2505
            _ExtentX        =   4419
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            FixLength       =   0
            BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSMask.MaskEdBox MskAddress2 
            Height          =   315
            Left            =   5925
            TabIndex        =   4
            Top             =   660
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   585
            TabIndex        =   18
            Top             =   720
            Width           =   1260
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5685
            TabIndex        =   19
            Top             =   720
            Width           =   180
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   540
            TabIndex        =   15
            Top             =   345
            Width           =   1305
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   5595
         Left            =   135
         TabIndex        =   12
         Top             =   945
         Width           =   11310
         Begin VB.Frame Frame4 
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            Height          =   1590
            Left            =   45
            TabIndex        =   16
            Top             =   4020
            Width           =   11265
            Begin VB.Label Label3 
               BackStyle       =   0  'Transparent
               Caption         =   "1. ขอจำหน่ายหรือสั่งจำหน่าย (จน.1)"
               Height          =   375
               Left            =   1005
               TabIndex        =   24
               Top             =   210
               Width           =   3120
            End
            Begin VB.Label Label4 
               BackStyle       =   0  'Transparent
               Caption         =   $"frmEMSS812.frx":0000
               Height          =   735
               Left            =   1005
               TabIndex        =   23
               Top             =   495
               Width           =   4080
            End
            Begin VB.Label Label6 
               BackStyle       =   0  'Transparent
               Caption         =   " 3. ส่วนกลางตรวจสอบเอกสารและตรวจภาคสนามที่จำเป็นแล้วที่เสนออนุมัติ"
               Height          =   375
               Left            =   945
               TabIndex        =   22
               Top             =   1170
               Width           =   5490
            End
            Begin VB.Label Label7 
               BackStyle       =   0  'Transparent
               Caption         =   "4. คณะอนุกรรมการพิจารณา        4.1 เห็นชอบให้จำหน่าย           4.2 ระงับจำหน่าย"
               Height          =   615
               Left            =   6765
               TabIndex        =   21
               Top             =   180
               Width           =   2085
            End
            Begin VB.Label Label13 
               BackStyle       =   0  'Transparent
               Caption         =   "5. คณะกรรมการบริหารเงินทุนฯอนุมัติจำหน่าย"
               Height          =   375
               Left            =   6750
               TabIndex        =   20
               Top             =   840
               Width           =   3225
            End
         End
         Begin GridEX20.GridEX GridEX1 
            Height          =   3525
            Left            =   120
            TabIndex        =   9
            Top             =   390
            Width           =   11070
            _ExtentX        =   19526
            _ExtentY        =   6218
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
            AllowEdit       =   0   'False
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS812.frx":0099
            FormatStyle(2)  =   "frmEMSS812.frx":01F5
            FormatStyle(3)  =   "frmEMSS812.frx":02A5
            FormatStyle(4)  =   "frmEMSS812.frx":0359
            FormatStyle(5)  =   "frmEMSS812.frx":0431
            FormatStyle(6)  =   "frmEMSS812.frx":04E9
            ImageCount      =   0
            PrinterProperties=   "frmEMSS812.frx":05C9
         End
         Begin VB.Shape Shape1 
            BackColor       =   &H00E0E0E0&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H00000000&
            FillColor       =   &H00F6CB8E&
            FillStyle       =   0  'Solid
            Height          =   3630
            Left            =   45
            Top             =   345
            Width           =   11220
         End
      End
   End
End
Attribute VB_Name = "frmEMSS812"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS812"
Private Const SCREEN_ID = "EMSS812"
Private Const TITLE_NAME = "สืบค้นความคืบหน้าในการแทงจำหน่ายเครื่องจักรกล"
Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Const CONST_COL_COUNT = 14
Const CONST_ORG_CODE_SCODE = 0
Const CONST_ORG_NAME = 1
Const CONST_EQ_AUDIT = 2
Const CONST_EQ_ORG_REQ = 3
Const CONST_SUM_EQ_AUDIT_AND_ORG_REQ = 4
Const CONST_EQ_JN1 = 5
Const CONST_EQ_JN2_FLAG_DISP_Y = 6
Const CONST_EQ_JN2_FLAG_DISP_N = 7
Const CONST_EQ_PRESENT = 8
Const CONST_EQ_PRESENT_OFFICER_AFT_Y = 9
Const CONST_EQ_PRESENT_OFFICER_AFT_N = 10
Const CONST_EQ_APPROVE_DISP = 11
Const CONST_REMAKE = 12
Const CONST_ORG_TASK = 13

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClearGrid
Call ClearTextBox
Call bSetUI(Initial)
mLock.UnlockUI
If txtYear.enabled Then txtYear.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
    Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdFind_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Index = 0 Then
      'frmEMSS815.Show 1 'หาหน่วยงาน
      Call ShowPopUpOrg_Addresss(MskAddress2, txtDescAdderss2)
   ElseIf Index = 2 Then
      'frmEMSS815.Show 1 'หาหน่วยงาน
      Call ShowPopUpOrg_Addresss(MskAddress, txtDescAdderss)
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox, DescAdderss As SmartTextBox)
On Error GoTo ErrHandle
Dim Frm As frmEMSS815
Dim sOrgCode As String
Set Frm = New frmEMSS815

Frm.gAMPHUR_LEVEL = "Y"
Frm.gService_Type = gUser.Org_Level
Frm.gService_Option = gOrgIntType.Internal
Frm.gWITH_IN_ORG_LOGIN = FLAG_N
Frm.gINCLUDE_SUB_ORG = FLAG_Y
Frm.gCase = gConstCaseE8_EMSS805
Frm.gSCREEN_ID = "EMSS815"
Frm.gTITLE_NAME = "ค้นหา" & lblOrg.Caption
Frm.show vbModal
If Not Frm.SelectCancel Then
   sOrgCode = Frm.gORG_CODE
   sOrgCode = sOrgCode & "-" & Frm.gORG_SUBCODE
   mskAd.Text = sOrgCode
   mskAd.tag = Frm.gORG_ID
   DescAdderss.Text = Frm.gOrg_Name
   Call ClearGrid
   mLock.UnlockUI
   If mskAd.enabled Then mskAd.SetFocus
End If

Unload Frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub MskAddress_Change()
On Error GoTo ErrHandle

txtDescAdderss.Text = ""
Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_Change")
   Err.Raise gErrhandler.LastErrNo, "MskAddress_Change", gErrhandler.LastErrMsg
End Sub

Private Sub MskAddress_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(MskAddress)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress2_Change()
On Error GoTo ErrHandle

txtDescAdderss2.Text = ""
Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress2_Change")
   Err.Raise gErrhandler.LastErrNo, "MskAddress_Change", gErrhandler.LastErrMsg

End Sub

Private Sub MskAddress2_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(MskAddress2)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If MskAddress.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskAddress, "ศูนย์เครื่องจักรกล จาก", txtDescAdderss) Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress2_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If MskAddress.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskAddress2, "ศูนย์เครื่องจักรกล ถึง", txtDescAdderss2) Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress2_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If Not ValidateData Then GoTo BEFORE_EXIT
If Not GetDefineAge Then GoTo BEFORE_EXIT
If Not LoadData Then
   ctlPrintFile.enabled = True
   GoTo BEFORE_EXIT
End If
Call bSetUI(Ready)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub ctlPrintFile_BeforePrint()
On Error GoTo ErrHandle
   Dim tempLong As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim pCondition As String
   Dim separateChar As String
   separateChar = ""
        
   If Len(Trim$(txtYear.Text)) > 0 Then
      pCondition = pCondition & separateChar & lblYear.Caption & " " & txtYear.Text
      separateChar = ","
   End If
   
   If Len(Trim$(txtDescAdderss.Text)) > 0 Then
      pCondition = pCondition & separateChar & " " & lblOrg.Caption & ":" & MskAddress.Text & " " & txtDescAdderss.Text
      If Len(Trim$(txtDescAdderss2.Text)) > 0 Then
         pCondition = pCondition & ", ถึง :" & MskAddress2.Text & " " & txtDescAdderss2.Text
      End If
      separateChar = ","
   End If

   ctlPrintFile.ReportCondition = pCondition
   ctlPrintFile.UseDefault = False
   ctlPrintFile.FontSize = 12
   ctlPrintFile.HeaderFormat = "^30|^70|^40|^60|^40|^15|^15|^15|^15|^15|^15|^15|^40;"
   ctlPrintFile.DataFormat = "^30|<70|^40|<60|^40|^15|^15|^15|^15|^15|^15|^15|<40;"
   ctlPrintFile.MarginLeft = 1440
   ctlPrintFile.MarginRight = 1440
   ctlPrintFile.GridData = GridEX1
   ctlPrintFile.DGrd = mCGridEx
   ctlPrintFile.GridArr = mCArray
   
   tempLong = mCGridEx.ColumnCount
   tempLong = mCArray.ColumnCount
   
   ctlPrintFile.ReportName = TITLE_NAME
   ctlPrintFile.SCREEN_NO = SCREEN_ID
   ctlPrintFile.PrintColumn = CONST_COL_COUNT
   Call ctlPrintFile.ReadyPrint
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ctlPrintFile_BeforePrint")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

    frmMain.lblScreenName.Caption = TITLE_NAME
    frmMain.cStatusBar1.FormNo = SCREEN_ID
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

    If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
    If Not mCArray Is Nothing Then Set mCArray = Nothing
    If Not mLock Is Nothing Then Set mLock = Nothing
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, True, True, False)
   Call InitialGrid
   Call bSetUI(Initial)
   ctlPrintFile.ReportName = TITLE_NAME
   ctlPrintFile.SCREEN_NO = SCREEN_ID
   
   MskAddress.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtDescAdderss.Text = gUser.Org_Name
   txtYear.Text = gUser.Default_Budget_Year
   
   Shape1.FillColor = COLOR_TAB_PANEL
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitialGrid()
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long
Dim nRows As Long

'GridEX1.เครื่องตัดหญ้าแบบสะพาย
Dim colNew As JSColumn
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Call Grid_Init_Default(GridEX1, False, True, True)
m_TotalWidth = 21
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกล", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกล", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ควรจำหน่ายตามครุภัณฑ์ประจำปี", 5, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลขอ/" & vbCrLf & "สั่งจำหน่าย", 5, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวมที่ควรพิจารณาจำหน่าย", 5, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "1", 1, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "2.1", 1, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "2.2", 1, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "3", 1, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "4.1", 1, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "4.2", 1, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "5", 1, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 5, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_Org_Task", 0, jgexAlignCenter, jgexNoButton, , False)


'call AddGridColumn(,,,,,000,
Call CrateGrid(GridEX1, m_GXColumns, m_TotalWidth)
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEx.InitObject(GridEX1, mCArray, , False)
mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = False
mCGridEx.Rebind
'GridEX1.ColumnAutoResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle
   Select Case enScrMode
      Case Enum_ScrMode.Initial
         cmdExit.Visible = True: cmdExit.enabled = True
         ctlPrintFile.enabled = False
      Case Enum_ScrMode.Ready
         cmdExit.Visible = True: cmdExit.enabled = True
         ctlPrintFile.enabled = True
   End Select
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   Err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

Private Sub ShowPopUpMachineType(typeCode As SmartTextBox, typeDesc As SmartTextBox)
On Error GoTo ErrHandle
Dim t As SmartTextBox
Set t = typeCode
Dim Frm As frmEMSS814 'ค้นรหัสประเภท
Set Frm = New frmEMSS814
Frm.gCase = gConstCaseTYPE_MACHINE
Frm.gSCREEN_ID = "EMSS814"
Frm.gTITLE_NAME = "ค้นหารหัสเครื่องจักรกล"
Load Frm
If Frm.gLoadForm Then
   Frm.show vbModal
   If Frm.gConfirm Then
      typeCode.Text = Frm.gEQ_TYPE_CODE
      typeDesc.Text = Frm.gEQ_TYPE_NAME
   End If
End If
Unload Frm
mLock.UnlockUI

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMachineType")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpMachineType", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   ctlPrintFile.ClearField
   ctlPrintFile.enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearTextBox()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next
        MskAddress.Text = gConstOrgAddressFormat
MskAddress2.Text = gConstOrgAddressFormat
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearTextBox")
   Err.Raise gErrhandler.LastErrNo, "ClearTextBox", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sOrgCode As String, sOrgSubCode As String
Dim sCode As String
Dim Errcode As Long
ValidateData = False

If Not Validate_Year(txtYear, True) Then
   mLock.UnlockUI
   If txtYear.enabled Then txtYear.SetFocus
   GoTo BEFORE_EXIT
End If

   If MskAddress.Text <> gConstOrgAddressFormat Then
      Call SplitOrg_Code(MskAddress.Text, sOrgCode, sOrgSubCode)
      MskAddress.Text = sOrgCode & "-" & sOrgSubCode
      If Not Validate_MskOrgAddress(MskAddress, True, lblOrg.Caption & " (จาก)") Then
         mLock.UnlockUI
         If MskAddress.enabled Then MskAddress.SetFocus
         GoTo BEFORE_EXIT
      Else
         If Not GetOrg_ID(MskAddress, lblOrg.Caption & " (จาก)", txtDescAdderss) Then
            mLock.UnlockUI
            If MskAddress.enabled Then MskAddress.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
  End If
  
  If MskAddress2.Text = gConstOrgAddressFormat Then
      MskAddress2.Text = MskAddress.Text
  End If
  
  If MskAddress2.Text <> gConstOrgAddressFormat Then
      Call SplitOrg_Code(MskAddress2.Text, sOrgCode, sOrgSubCode)
      MskAddress2.Text = sOrgCode & "-" & sOrgSubCode
      If Not Validate_MskOrgAddress(MskAddress2, True, lblOrg.Caption & " (ถึง)") Then
         mLock.UnlockUI
         If MskAddress2.enabled Then MskAddress2.SetFocus
         GoTo BEFORE_EXIT
      Else
         If Not GetOrg_ID(MskAddress2, lblOrg.Caption & " (จาก)", txtDescAdderss2) Then
            mLock.UnlockUI
            If MskAddress2.enabled Then MskAddress2.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
  End If
  
   If Not CheckOrgFromTo(MskAddress.Text, MskAddress2.Text, lblOrg.Caption & " (จาก)", lblOrg.Caption & " (ถึง)") Then
      Me.enabled = True
      If MskAddress2.enabled Then MskAddress2.SetFocus
      GoTo BEFORE_EXIT
   End If
ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function GetDefineAge() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(2) As String
Dim sYear As String
Dim sMsgThai As String
Dim mServiceName As String
GetDefineAge = False


sYear = Trim$(txtYear.Text)

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
mServiceName = "E8_GetDefineAge"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   sMsgThai = "จำนวนเท่าของอายุการใช้งานมาตรฐาน" & vbNewLine & "กรุณากำหนดจำนวนเท่าของอายุการใช้งานมาตรฐานก่อน"
   Call GetResMsg(0, GetMsg(No_Data_Found, sMsgThai), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

GetDefineAge = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetDefineAge")
   Err.Raise gErrhandler.LastErrNo, "GetDefineAge", gErrhandler.LastErrMsg
End Function

Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle

sOrgCode = Mid$(pData, 1, 3)
sOrgSubCode = Mid$(pData, 5, 2)

sOrgCode = Replace(sOrgCode, "_", "0")
sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   Err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
End Sub
Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String, DescAdderss As SmartTextBox) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(10) As String
Dim mServiceName As String
Dim sOrg_Code As String, sOrgSubCode As String
GetOrg_ID = False

Call SplitOrg_Code(mskAd.Text, sOrg_Code, sOrgSubCode)
pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


mServiceName = "E1_GetOrg"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSaSc, rcode, "ORG_ID")
pData(1) = SASDGetValue(gSaSc, rcode, "ORG_NAME")
pData(2) = SASDGetValue(gSaSc, rcode, "ORG_CENTER")
pData(3) = SASDGetValue(gSaSc, rcode, "ORG_TASK")
pData(4) = SASDGetValue(gSaSc, rcode, "ORG_LEVEL")
pData(5) = SASDGetValue(gSaSc, rcode, "PRV_ID")
'แก้ไขเกี่ยวกับ ADDRESS แต่ไม่ต้องการให้ index เลื่อน
'pData(6) = SASDGetValue(gSaSc, rcode, "ADDR1")
'pData(7) = SASDGetValue(gSaSc, rcode, "ADDR2")
pData(6) = ""
pData(7) = ""
pData(8) = SASDGetValue(gSaSc, rcode, "ORG_PORTION")
pData(9) = SASDGetValue(gSaSc, rcode, "STATUS")
pData(10) = SASDGetValue(gSaSc, rcode, "ORG_ID_PARENT")

mskAd.Text = sOrg_Code & "-" & sOrgSubCode
mskAd.tag = Trim$(pData(0))
DescAdderss.Text = pData(1)
GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   Err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function

Private Function Check_Type_machine(ByVal pType As String, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
Check_Type_machine = False
If Len(pType) <> 2 Then
   Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, "[ตัวเลข 2 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If
Check_Type_machine = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Type_machine")
   Err.Raise gErrhandler.LastErrNo, "Check_Type_machine", gErrhandler.LastErrMsg
End Function

Private Function GetEQ_Type_Code(ByVal sEQ_Type As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(1) As String
Dim mServiceName As String
GetEQ_Type_Code = False

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sEQ_Type) Then GoTo BEFORE_EXIT

mServiceName = "E1_GetEquipType"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   'txtDescMachType.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & " รหัสเครื่องจักรกลที่ระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
pData(1) = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME_EN")
'txtDescMachType.Text = pData(0)

GetEQ_Type_Code = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetEQ_Type_Code")
   Err.Raise gErrhandler.LastErrNo, "GetEQ_Type_Code", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim lngRowCount As Long
   Dim sData As String
   Dim pData() As String
   Dim i As Long
   Dim in_SERVICE_OPTION As String
   Dim in_DOC_NO As String
   Dim in_BUDGET_YEAR As String
   Dim in_ORG_CODE_SCODE_FROM As String
   Dim in_ORG_CODE_SCODE_TO As String
   Dim in_EQ_TYPE_CODE_FROM As String
   Dim in_EQ_TYPE_CODE_TO As String
   Dim in_FLAG_EXCEED As String
   Dim in_ORG_CODE_FROM As String
   Dim in_ORG_CODE_TO As String
   
Dim out_ORG_CODE_SCODE As String
Dim out_ORG_NAME As String
Dim out_ORG_TASK As String
Dim out_EQ_AUDIT As String
Dim out_EQ_ORG_REQ As String
Dim out_SUM_EQ_AUDIT_AND_ORG_REQ As String
Dim out_EQ_JN1 As String
Dim out_EQ_JN2_FLAG_DISP_Y As String
Dim out_EQ_JN2_FLAG_DISP_N As String
Dim out_EQ_PRESENT As String
Dim out_EQ_PRESENT_OFFICER_AFT_Y As String
Dim out_EQ_PRESENT_OFFICER_AFT_N As String
Dim out_EQ_APPROVE_DISP As String

Dim lng_ORG_CODE_SCODE As Long
Dim lng_ORG_NAME As Long
Dim lng_ORG_TASK As Long
Dim lng_EQ_AUDIT As Long
Dim lng_EQ_ORG_REQ As Long
Dim lng_SUM_EQ_AUDIT_AND_ORG_REQ As Long
Dim lng_EQ_JN1 As Long
Dim lng_EQ_JN2_FLAG_DISP_Y As Long
Dim lng_EQ_JN2_FLAG_DISP_N As Long
Dim lng_EQ_PRESENT As Long
Dim lng_EQ_PRESENT_OFFICER_AFT_Y As Long
Dim lng_EQ_PRESENT_OFFICER_AFT_N As Long
Dim lng_EQ_APPROVE_DISP As Long


   
   Dim mServiceName As String
   Dim blnEOF As Boolean
   Dim sSplit As Variant
   
   LoadData = False
   mCArray.Clear
   
   in_SERVICE_OPTION = "1"
   in_BUDGET_YEAR = Trim$(txtYear.Text)

  If MskAddress.Text <> gConstOrgAddressFormat Then
      in_ORG_CODE_FROM = Replace$(Trim$(MskAddress.Text), "-", "")
End If
If MskAddress2.Text <> gConstOrgAddressFormat Then
      in_ORG_CODE_TO = Replace$(Trim$(MskAddress2.Text), "-", "")
End If


pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", in_SERVICE_OPTION) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
If in_ORG_CODE_FROM <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE_FROM", in_ORG_CODE_FROM) Then GoTo BEFORE_EXIT
End If

If in_ORG_CODE_TO <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", in_ORG_CODE_TO) Then GoTo BEFORE_EXIT
Else
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", in_ORG_CODE_FROM) Then GoTo BEFORE_EXIT
End If
If in_FLAG_EXCEED <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "FLAG_EXCEED", in_FLAG_EXCEED) Then GoTo BEFORE_EXIT
End If

mServiceName = "E8_RepEMSR815"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
sData = gSaSc.SASDGetValue(rcode, RET_CODE)

If val(sData) = RET_DATA_NOT_FOUND Then
   mCGridEx.Rebind
   Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, RET_MSG)
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If
 out_ORG_CODE_SCODE = SASDGetValue(gSaSc, rcode, "ORG_CODE_SCODE")
 out_ORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
 out_ORG_TASK = SASDGetValue(gSaSc, rcode, "ORG_TASK")
 out_EQ_AUDIT = SASDGetValue(gSaSc, rcode, "EQ_AUDIT")
 out_EQ_ORG_REQ = SASDGetValue(gSaSc, rcode, "EQ_ORG_REQ")
 out_SUM_EQ_AUDIT_AND_ORG_REQ = SASDGetValue(gSaSc, rcode, "SUM_EQ_AUDIT_AND_ORG_REQ")
 out_EQ_JN1 = SASDGetValue(gSaSc, rcode, "EQ_JN1")
 out_EQ_JN2_FLAG_DISP_Y = SASDGetValue(gSaSc, rcode, "EQ_JN2_FLAG_DISP_Y")
 out_EQ_JN2_FLAG_DISP_N = SASDGetValue(gSaSc, rcode, "EQ_JN2_FLAG_DISP_N")
 out_EQ_PRESENT = SASDGetValue(gSaSc, rcode, "EQ_PRESENT")
 out_EQ_PRESENT_OFFICER_AFT_Y = SASDGetValue(gSaSc, rcode, "EQ_PRESENT_OFFICER_AFT_Y")
 out_EQ_PRESENT_OFFICER_AFT_N = SASDGetValue(gSaSc, rcode, "EQ_PRESENT_OFFICER_AFT_N")
 out_EQ_APPROVE_DISP = SASDGetValue(gSaSc, rcode, "EQ_APPROVE_DISP")

lngRowCount = SASDGetValue(gSaSc, rcode, ROW_COUNT)
ReDim pData(CONST_COL_COUNT - 1) As String
 
 lng_ORG_CODE_SCODE = 1
 lng_ORG_NAME = 1
 lng_ORG_TASK = 1
 lng_EQ_AUDIT = 1
 lng_EQ_ORG_REQ = 1
 lng_SUM_EQ_AUDIT_AND_ORG_REQ = 1
 lng_EQ_JN1 = 1
 lng_EQ_JN2_FLAG_DISP_Y = 1
 lng_EQ_JN2_FLAG_DISP_N = 1
 lng_EQ_PRESENT = 1
 lng_EQ_PRESENT_OFFICER_AFT_Y = 1
 lng_EQ_PRESENT_OFFICER_AFT_N = 1
 lng_EQ_APPROVE_DISP = 1


For i = 1 To lngRowCount
         pData(CONST_ORG_CODE_SCODE) = Format_OrgAddress(Trim$(GetParam(out_ORG_CODE_SCODE, lng_ORG_CODE_SCODE, blnEOF)), True)
         pData(CONST_ORG_NAME) = Trim(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
         pData(CONST_ORG_TASK) = Trim(GetParam(out_ORG_TASK, lng_ORG_TASK, blnEOF))
         pData(CONST_EQ_AUDIT) = Trim(GetParam(out_EQ_AUDIT, lng_EQ_AUDIT, blnEOF))
         pData(CONST_EQ_ORG_REQ) = Trim(GetParam(out_EQ_ORG_REQ, lng_EQ_ORG_REQ, blnEOF))
         pData(CONST_SUM_EQ_AUDIT_AND_ORG_REQ) = Trim(GetParam(out_SUM_EQ_AUDIT_AND_ORG_REQ, lng_SUM_EQ_AUDIT_AND_ORG_REQ, blnEOF))
         pData(CONST_EQ_JN1) = Trim(GetParam(out_EQ_JN1, lng_EQ_JN1, blnEOF))
         pData(CONST_EQ_JN2_FLAG_DISP_Y) = Trim(GetParam(out_EQ_JN2_FLAG_DISP_Y, lng_EQ_JN2_FLAG_DISP_Y, blnEOF))
         pData(CONST_EQ_JN2_FLAG_DISP_N) = Trim(GetParam(out_EQ_JN2_FLAG_DISP_N, lng_EQ_JN2_FLAG_DISP_N, blnEOF))
         pData(CONST_EQ_PRESENT) = Trim(GetParam(out_EQ_PRESENT, lng_EQ_PRESENT, blnEOF))
         pData(CONST_EQ_PRESENT_OFFICER_AFT_Y) = Trim(GetParam(out_EQ_PRESENT_OFFICER_AFT_Y, lng_EQ_PRESENT_OFFICER_AFT_Y, blnEOF))
         pData(CONST_EQ_PRESENT_OFFICER_AFT_N) = Trim(GetParam(out_EQ_PRESENT_OFFICER_AFT_N, lng_EQ_PRESENT_OFFICER_AFT_N, blnEOF))
         pData(CONST_EQ_APPROVE_DISP) = Trim(GetParam(out_EQ_APPROVE_DISP, lng_EQ_APPROVE_DISP, blnEOF))
         If Trim(pData(CONST_ORG_TASK)) = gOrgTask.Constract Then
            pData(CONST_ORG_TASK) = gOrgTask.ConstractName
         ElseIf Trim$(pData(CONST_ORG_TASK)) = gOrgTask.Maintenance Then
            pData(CONST_ORG_TASK) = gOrgTask.MaintenanceName
         ElseIf Trim$(pData(CONST_ORG_TASK)) = gOrgTask.Support Then
            pData(CONST_ORG_TASK) = gOrgTask.SupportName
         End If
         pData(CONST_REMAKE) = ""

   mCArray.Add pData
   DoEvents
Next
mCGridEx.Rebind
LoadData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub txtYear_Change()
On Error GoTo ErrHandle
Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle
Call SetHighLightTextBox(txtYear)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
