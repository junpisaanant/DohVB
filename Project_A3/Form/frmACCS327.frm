VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCS327 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8940
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   14670
   LinkTopic       =   "Form1"
   ScaleHeight     =   8940
   ScaleWidth      =   14670
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   7110
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   11670
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   615
         Left            =   1680
         TabIndex        =   15
         Top             =   6420
         Width           =   5535
         Begin VB.CheckBox chkToFile 
            BackColor       =   &H00FFFFFF&
            Caption         =   "Check1"
            Height          =   255
            Left            =   120
            TabIndex        =   17
            Top             =   240
            Width           =   255
         End
         Begin VB.CommandButton cmdExport 
            Caption         =   "..."
            Height          =   315
            Index           =   6
            Left            =   4800
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   180
            Width           =   375
         End
         Begin EMS.SmartTextBox txtToFile 
            Height          =   315
            Left            =   1320
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   180
            Width           =   3450
            _ExtentX        =   6085
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "นำลง file :"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   480
            TabIndex        =   19
            Top             =   240
            Width           =   705
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1575
         Left            =   150
         TabIndex        =   5
         Top             =   120
         Width           =   11355
         Begin VB.CommandButton Command4 
            Caption         =   "..."
            Height          =   315
            Left            =   6120
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   690
            Width           =   375
         End
         Begin VB.CommandButton Command1 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   345
            Left            =   9780
            TabIndex        =   9
            Top             =   690
            Width           =   1335
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   345
            Left            =   9780
            TabIndex        =   8
            Top             =   255
            Width           =   1335
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   2655
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   270
            Width           =   375
         End
         Begin VB.CommandButton Command3 
            Caption         =   "..."
            Height          =   315
            Left            =   3645
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   1080
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDesc 
            Height          =   315
            Left            =   3075
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   285
            Width           =   3405
            _ExtentX        =   6006
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "สำนักเครื่องกลและสื่อสาร"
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
            Left            =   1890
            TabIndex        =   11
            Top             =   285
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtChequeNo 
            Height          =   315
            Left            =   1890
            TabIndex        =   12
            Top             =   1080
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "บย.36/53"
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
         Begin EMS.SmartTextBox txtOrg_Desc 
            Height          =   315
            Index           =   1
            Left            =   1890
            TabIndex        =   22
            Top             =   690
            Width           =   4155
            _ExtentX        =   7329
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "น.ส. นงเยาว์  ภิญโญ"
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
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้ยืม "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1035
            TabIndex        =   20
            Top             =   720
            Width           =   735
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   1050
            TabIndex        =   14
            Top             =   330
            Width           =   720
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่สัญญาการยืมเงิน"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   60
            TabIndex        =   13
            Top             =   1110
            Width           =   1710
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   5130
         Left            =   90
         TabIndex        =   3
         Top             =   1350
         Width           =   11460
         Begin GridEX20.GridEX grdEX 
            Height          =   4575
            Left            =   60
            TabIndex        =   4
            Top             =   420
            Width           =   11340
            _ExtentX        =   20003
            _ExtentY        =   8070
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
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmACCS327.frx":0000
            FormatStyle(2)  =   "frmACCS327.frx":015C
            FormatStyle(3)  =   "frmACCS327.frx":020C
            FormatStyle(4)  =   "frmACCS327.frx":02C0
            FormatStyle(5)  =   "frmACCS327.frx":0398
            FormatStyle(6)  =   "frmACCS327.frx":0450
            FormatStyle(7)  =   "frmACCS327.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmACCS327.frx":0550
         End
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   2
         Top             =   6540
         Width           =   1335
      End
      Begin VB.CommandButton Command2 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   120
         TabIndex        =   1
         Top             =   6540
         Width           =   1455
      End
      Begin MSComDlg.CommonDialog cmdDialog 
         Left            =   7320
         Top             =   6540
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         Filter          =   "*.txt"
      End
   End
End
Attribute VB_Name = "frmACCS327"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS327"
Private Const SCREEN_ID = "ACCS327"
Private Const TITLE_NAME = "สืบค้นข้อมูลในทะเบียนคุมบัญชีย่อยลูกหนี้เงินรองจ่าย"
Private CountAct As Long
Private Const FilterPic = "Text (*.txt)|*.txt"
'GRID1
Private Const CONST_COL_COUNT = 7
Private Const CONST_1 = 0
Private Const CONST_2 = 1
Private Const CONST_3 = 2
Private Const CONST_4 = 3
Private Const CONST_5 = 4
Private Const CONST_6 = 5
Private Const CONST_7 = 6

Private out_1 As String
Private out_2 As String
Private out_3 As String
Private out_4 As String
Private out_5 As String
Private out_6 As String
Private out_7 As String

Private lng_1 As Long
Private lng_2 As Long
Private lng_3 As Long
Private lng_4 As Long
Private lng_5 As Long
Private lng_6 As Long
Private lng_7 As Long

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Dim blnEOF As Boolean


Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExport_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectFile
   
   DoEvents
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.caption = TITLE_NAME

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectFile()
On Error GoTo ErrHandle
Dim PathName As String

   cmdDialog.FileName = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "txt"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.FileName
   
   If PathName = "" Then
      txtToFile.Text = ""
      chkToFile.value = Unchecked
      'cmdToFile.Enabled = False
      GoTo BEFORE_EXIT
   Else
      txtToFile.Text = PathName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub
Private Sub cmdFind_1_Click(Index As Integer)
   Call OnCmdOrgClick(MskAddress, txtDesc)
End Sub
'Private Sub ShowPopUpOrg_Addresss1(mskAd As MaskEdBox)
'On Error GoTo ErrHandle
'Dim Frm As frmACCS137
'Dim sOrgCode As String
'Set Frm = New frmACCS137
'
'Frm.gAmphur_Level = "Y"
'Frm.gService_Type = gUser.ORG_LEVEL
'Frm.gService_Option = gOrgIntType.Internal
'Frm.gWITH_IN_ORG_LOGIN = FLAG_N
'Frm.gINCLUDE_SUB_ORG = FLAG_Y
'Frm.gCase = gConstCaseE8_EMSS808
'Frm.gSCREEN_ID = "EMSS815"
'Frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
'Frm.Show vbModal
'If Not Frm.SelectCancel Then
'   sOrgCode = Frm.gORG_CODE
'   sOrgCode = sOrgCode & "-" & Frm.gORG_SUBCODE
'   mskAd.Text = sOrgCode
'   mskAd.Tag = Frm.gORG_ID
'   txtDesc.Text = Frm.gORG_NAME
'   mLock.UnlockUI
'   If mskAd.Enabled Then mskAd.SetFocus
'End If
'Unload Frm
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
'   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
'End Sub

Private Sub cmdFind_Click()
   Call OnCmdOrgClick(MskAddress, txtDesc)
End Sub
'Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox)
'On Error GoTo ErrHandle
'Dim Frm As frmACCS137
'Dim sOrgCode As String
'Set Frm = New frmACCS137
'
'Frm.gAmphur_Level = "Y"
'Frm.gService_Type = gUser.ORG_LEVEL
'Frm.gService_Option = gOrgIntType.Internal
'Frm.gWITH_IN_ORG_LOGIN = FLAG_N
'Frm.gINCLUDE_SUB_ORG = FLAG_Y
'Frm.gCase = gConstCaseE8_EMSS808
'Frm.gSCREEN_ID = "EMSS815"
'Frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
'Frm.Show vbModal
'If Not Frm.SelectCancel Then
'   sOrgCode = Frm.gORG_CODE
'   sOrgCode = sOrgCode & "-" & Frm.gORG_SUBCODE
'   mskAd.Text = sOrgCode
'   mskAd.Tag = Frm.gORG_ID
'   txtDesc.Text = Frm.gORG_NAME
'   mLock.UnlockUI
'   If mskAd.Enabled Then mskAd.SetFocus
'End If
'Unload Frm
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
'   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
'End Sub

Private Sub Command3_Click()
On Error GoTo ErrHandle
'Dim Frm As frmACCS306
'Set Frm = New frmACCS306
'Frm.Show vbModal
'If Not Frm.SelectCancel Then
'   txtChequeNo.Text = Frm.gCode
'   mLock.UnlockUI
'   If txtChequeNo.Enabled Then txtChequeNo.SetFocus
'End If
'Unload Frm
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub Command4_Click()
On Error GoTo ErrHandle
Dim Frm As frmACCS143
Set Frm = New frmACCS143
Frm.Show vbModal
If Not Frm.SelectCancel Then
   txtOrg_Desc.Item(1).Text = Frm.gName & " " & Frm.gSurName

   mLock.UnlockUI
   If txtOrg_Desc.Item(1).Enabled Then txtOrg_Desc.Item(1).SetFocus
End If

Unload Frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.caption = TITLE_NAME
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Me.Tag = SCREEN_ID
   Call InitForm_Style(Me, True, True)
   Call initGrid
   If LoadData Then
   End If
  MskAddress.Text = "240-00"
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

Private Sub DoExit()
On Error GoTo ErrHandle
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdEX, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เดบิต", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เครดิต", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันครบกำหนด", 3, jgexAlignCenter)
   m_TotalWidth = 24
   Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.Init(7)
   Call mCGridEX.InitObject(grdEX, mCArray, , False)
   
   mCGridEX.ColumnFormat(CONST_1 + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_2 + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_3 + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_4 + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_5 + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_6 + 1) = cfNone
   mCGridEX.ColumnFormat(CONST_7 + 1) = cfNone


   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
   LoadData = False
   mCArray.Clear
   mCGridEX.Rebind
   
out_1 = "30/04/2553|07/05/2553|10/05/2553|"
out_2 = "บย.36/53|บส.530034|REC240-53-0310|"
out_3 = "ค่าเบี้ยประชุมคณะกรรมการฯ|รับชดใช้ใบสำคัญ|รับชดใช้เงินสด|"
out_4 = "15,900.00|||"
out_5 = "|13,200.00|2,700.00|"
out_6 = "15,900.00|2,700.00|0.00|"
out_7 = "29/05/2553|||"
Rowcount = 3
   ReDim pData(CONST_COL_COUNT - 1) As String
lng_1 = 1
lng_2 = 1
lng_3 = 1
lng_4 = 1
lng_5 = 1
lng_6 = 1
lng_7 = 1
   For i = 0 To Rowcount - 1
        pData(CONST_1) = GetParam(out_1, lng_1, blnEOF)
        pData(CONST_2) = GetParam(out_2, lng_2, blnEOF)
        pData(CONST_3) = GetParam(out_3, lng_3, blnEOF)
        pData(CONST_4) = GetParam(out_4, lng_4, blnEOF)
        pData(CONST_5) = GetParam(out_5, lng_5, blnEOF)
        pData(CONST_6) = GetParam(out_6, lng_6, blnEOF)
        pData(CONST_7) = GetParam(out_7, lng_7, blnEOF)
         mCArray.Add pData
   Next i
   mCGridEX.Rebind
   LoadData = True
'BEFORE_EXIT:
'   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
'   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS327 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


