VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS172 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   7095
   ClientLeft      =   615
   ClientTop       =   3375
   ClientWidth     =   10695
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7095
   ScaleWidth      =   10695
   StartUpPosition =   1  'CenterOwner
   Begin GridEX20.GridEX grdData 
      Height          =   5025
      Left            =   90
      TabIndex        =   15
      Top             =   1500
      Width           =   10545
      _ExtentX        =   18600
      _ExtentY        =   8864
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS172.frx":0000
      FormatStyle(2)  =   "frmEMSS172.frx":015C
      FormatStyle(3)  =   "frmEMSS172.frx":020C
      FormatStyle(4)  =   "frmEMSS172.frx":02C0
      FormatStyle(5)  =   "frmEMSS172.frx":0398
      FormatStyle(6)  =   "frmEMSS172.frx":0450
      FormatStyle(7)  =   "frmEMSS172.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS172.frx":0550
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1440
      Left            =   90
      TabIndex        =   13
      Top             =   45
      Width           =   10545
      Begin VB.CommandButton cmdORG_To 
         Caption         =   "..."
         Height          =   300
         Left            =   3300
         Style           =   1  'Graphical
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   1035
         Width           =   315
      End
      Begin VB.CommandButton cmdORG_From 
         Caption         =   "..."
         Height          =   300
         Left            =   3300
         Style           =   1  'Graphical
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   675
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   8235
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   300
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   6255
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   300
         Width           =   315
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   9210
         TabIndex        =   10
         Top             =   615
         Width           =   1185
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   9210
         TabIndex        =   9
         Top             =   255
         Width           =   1185
      End
      Begin EMS.SmartTextBox txtDoc_NO 
         Height          =   315
         Left            =   2400
         TabIndex        =   0
         Top             =   300
         Width           =   1530
         _ExtentX        =   2699
         _ExtentY        =   556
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   4965
         TabIndex        =   1
         Top             =   300
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   6945
         TabIndex        =   3
         Top             =   300
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtORG_From 
         Height          =   315
         Left            =   3675
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   675
         Width           =   2715
         _ExtentX        =   4789
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin EMS.SmartTextBox txtORG_To 
         Height          =   315
         Left            =   3675
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   1035
         Width           =   2715
         _ExtentX        =   4789
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin MSMask.MaskEdBox mskORG_From 
         Height          =   300
         Left            =   2400
         TabIndex        =   5
         Top             =   675
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskORG_To 
         Height          =   300
         Left            =   2400
         TabIndex        =   7
         Top             =   1035
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label lblORG_To 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกลต้นสังกัดผู้รับ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   165
         TabIndex        =   21
         Top             =   1035
         Width           =   2160
      End
      Begin VB.Label lblORG_From 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกลต้นสังกัดผู้ส่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   195
         TabIndex        =   20
         Top             =   675
         Width           =   2130
      End
      Begin VB.Label lblEndDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   6630
         TabIndex        =   17
         Top             =   300
         Width           =   180
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4350
         TabIndex        =   16
         Top             =   300
         Width           =   480
      End
      Begin VB.Label lblDoc_NO 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่หนังสือส่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1320
         TabIndex        =   14
         Top             =   300
         Width           =   1005
      End
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   11
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   9300
      TabIndex        =   12
      Top             =   6600
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS172"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS172"
Private Const SCREEN_ID = "EMSS172"
Private Const TITLE_NAME = "ค้นทะเบียนรับ - ส่งงานประกันภัย"

Private mLock As clsLockUI
Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private ORG_ID_FROM As String
Private ORG_ID_TO As String
Private DocNO As String
Private docDate As String
Private mCancel As Boolean
Private Const CONST_COL_COUNT = 10

Private Const CONST_EMSS172_SRH_COL1 = 1
Private Const CONST_EMSS172_SRH_COL2 = 2
Private Const CONST_EMSS172_SRH_COL5 = 5
Private Const CONST_EMSS172_SRH_COL6 = 6
Private Const CONST_EMSS172_SRH_COL7 = 7
Private Const CONST_EMSS172_SRH_COL8 = 8

Private Enum COL
   Order_NO = 0
   send_doc_date
   Send_From
   Send_To
   Send_Type
   Insur_Cnt
   Resp_Doc_NO
   Resp_Doc_Date
   
   'Hide
   
   Insur_Send_ID
   send_doc_no
End Enum

Public Property Get Cancel() As Boolean
   Cancel = mCancel
End Property

Public Property Get doc_no() As String
   doc_no = DocNO
End Property
Public Property Get doc_date() As String
   doc_date = docDate
End Property

'==================================== SUB PROGRAM ==============================

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
   
   If txtDoc_NO.Text = "" _
      And txtORG_From.Text = "" And txtORG_To.Text = "" _
      And mskDate(0).Text = gConstMskDate Then

      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDoc_NO.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0).Text, False, , lblDate.Caption, , False) Then
      mLock.UnlockUI
      If mskDate(0).enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(1).Text, False, , lblDate.Caption, , False) Then
      mLock.UnlockUI
      If mskDate(1).enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(mskDate(0).Text, mskDate(1).Text, lblDate.Caption, lblDate.Caption, False) Then
      mLock.UnlockUI
      If mskDate(0).enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT) As String
   Dim i As Long
   
   Dim doc_no As String
   Dim StartDate As String
   Dim EndDate As String

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_Insur_Send_ID As String
   Dim out_Send_Doc_NO As String
   Dim out_Send_Doc_Date As String
   Dim out_Send_From As String
   Dim out_Send_To As String
   Dim out_Send_Type As String
   Dim out_Insur_Cnt As String
   Dim out_Resp_Doc_NO As String
   Dim out_Resp_Doc_Date As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_Insur_Send_ID As Long
   Dim lng_Send_Doc_NO As Long
   Dim lng_Send_Doc_Date As Long
   Dim lng_Send_From As Long
   Dim lng_Send_To As Long
   Dim lng_Send_Type As Long
   Dim lng_Insur_Cnt As Long
   Dim lng_Resp_Doc_NO As Long
   Dim lng_Resp_Doc_Date As Long
   Dim blnEOF As Boolean

   LoadData = False

   mCArray.Clear
   mCGridEx.Rebind

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   doc_no = Trim$(txtDoc_NO.Text)

   If mskDate(0).Text <> gConstMskDate Then
      'StartDate = modDate.InternalDate(mskDate(0).Text)
      StartDate = DateDMY2YMD(mskDate(0).Text)
   End If
   
   If mskDate(1).Text <> gConstMskDate Then
      'EndDate = modDate.InternalDate(mskDate(1).Text)
      EndDate = DateDMY2YMD(mskDate(1).Text)
   End If

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_DOC_NO", doc_no) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_DATE", StartDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_DATE", EndDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_ORG_ID", ORG_ID_FROM) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_ORG_ID", ORG_ID_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LOGIN_ORG", gUser.Org_ID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "E1_LstInsurSendBook", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   out_Insur_Send_ID = SASDGetValue(gSaSc, rcode, "INSUR_SEND_ID")
   out_Send_Doc_NO = SASDGetValue(gSaSc, rcode, "SEND_DOC_NO")
   out_Send_Doc_Date = SASDGetValue(gSaSc, rcode, "SEND_DOC_DATE")
   out_Send_From = SASDGetValue(gSaSc, rcode, "SEND_FROM")
   out_Send_To = SASDGetValue(gSaSc, rcode, "SEND_TO")
   out_Send_Type = SASDGetValue(gSaSc, rcode, "SEND_TYPE")
   out_Insur_Cnt = SASDGetValue(gSaSc, rcode, "INSUR_CNT")
   out_Resp_Doc_NO = SASDGetValue(gSaSc, rcode, "RESP_DOC_NO")
   out_Resp_Doc_Date = SASDGetValue(gSaSc, rcode, "RESP_DOC_DATE")

   Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))

   lng_Insur_Send_ID = 1
   lng_Send_Doc_NO = 1
   lng_Send_Doc_Date = 1
   lng_Send_From = 1
   lng_Send_To = 1
   lng_Send_Type = 1
   lng_Insur_Cnt = 1
   lng_Resp_Doc_NO = 1
   lng_Resp_Doc_Date = 1

   For i = 0 To Rowcount - 1
      pData(COL.Order_NO) = Trim$(GetParam(out_Send_Doc_NO, lng_Send_Doc_NO, blnEOF))
      pData(COL.Insur_Send_ID) = Trim$(GetParam(out_Insur_Send_ID, lng_Insur_Send_ID, blnEOF))
      pData(COL.send_doc_date) = modDate.ThaiDate(Trim$(GetParam(out_Send_Doc_Date, lng_Send_Doc_Date, blnEOF)))
      pData(COL.Send_From) = Trim$(GetParam(out_Send_From, lng_Send_From, blnEOF))
      pData(COL.Send_To) = Trim$(GetParam(out_Send_To, lng_Send_To, blnEOF))
      pData(COL.Send_Type) = Trim$(GetParam(out_Send_Type, lng_Send_Type, blnEOF))
      pData(COL.Insur_Cnt) = Trim$(GetParam(out_Insur_Cnt, lng_Insur_Cnt, blnEOF))
      pData(COL.Resp_Doc_NO) = Trim$(GetParam(out_Resp_Doc_NO, lng_Resp_Doc_NO, blnEOF))
      pData(COL.Resp_Doc_Date) = ThaiDate(Trim$(GetParam(out_Resp_Doc_Date, lng_Resp_Doc_Date, blnEOF)))
      
      mCArray.Add pData
   Next i

   mCGridEx.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

'================================== EVENT GRID ======================================

Private Function initGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสือส่ง", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หนังสือส่งลงวันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จาก", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ถึง", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เรื่อง", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนกรมธรรม์", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสือออก", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หนังสือออกลงวันที่", 3, jgexAlignCenter)

   m_TotalWidth = 27

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   grdData.Columns(CONST_EMSS172_SRH_COL1).Width = 2700
   grdData.Columns(CONST_EMSS172_SRH_COL2).Width = 1560
   grdData.Columns(CONST_EMSS172_SRH_COL5).Width = 2415
   grdData.Columns(CONST_EMSS172_SRH_COL6).Width = 1410
   grdData.Columns(CONST_EMSS172_SRH_COL7).Width = 1425
   grdData.Columns(CONST_EMSS172_SRH_COL8).Width = 1560
      
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   Call SelectData
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'================================== EVENT FORM ======================================

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   
   Dim i As Integer
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next
   mCancel = True
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSS170 = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'======================================= BUTTON ================================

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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Dim i As Integer
   For i = 0 To cmdDate.count - 1
      mskDate(i).Text = gConstMskDate
   Next

   txtDoc_NO.Text = ""
   mskORG_From.Text = gConstOrgFormat
   mskORG_To.Text = gConstOrgFormat
   Call ClearGrid
   mLock.UnlockUI
   txtDoc_NO.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(index))

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle


   Call SelectData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function SelectData()
On Error GoTo ErrHandle
   
   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
         DocNO = mCArray(grdData.row, COL.Order_NO)
         docDate = mCArray(grdData.row, COL.send_doc_date)
      End If
   End If
   mCancel = False
   Me.Hide
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   Screen.MousePointer = vbDefault
   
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

Private Sub cmdORG_From_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS138
   Set frm = New frmEMSS138
   
   frm.gService_Type = gOrgLevel.Department
   frm.gAmphur_Level = "Y"
   
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      ORG_ID_FROM = frm.gORG_ID
      mskORG_From.Text = Format_OrgAddress(frm.gORG_CODE & frm.gORG_SUBCODE)
      txtORG_From.Text = frm.gORG_NAME
   End If
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdORG_From_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdORG_To_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS138
   Set frm = New frmEMSS138
   
   frm.gService_Type = gOrgLevel.Department
   frm.gAmphur_Level = "Y"
   
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      ORG_ID_TO = frm.gORG_ID
      mskORG_To.Text = Format_OrgAddress(frm.gORG_CODE & frm.gORG_SUBCODE)
      txtORG_To.Text = frm.gORG_NAME
   End If
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdORG_To_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function ClearGrid()
On Error GoTo ErrHandle
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   
   mCArray.Clear
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Function

Private Sub mskDate_Change(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call ClearGrid

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskORG_From_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call ClearGrid
   txtORG_From.Text = ""
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskORG_From_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskORG_From_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim orgCode As String
   Dim orgSubCode As String
   Dim orgName As String
   Dim OrgID As String
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   Call getOrg(orgCode, orgSubCode, OrgID, orgName, mskORG_From.Text)
   
   mskORG_From.Text = Format_Org(orgCode & orgSubCode)
   txtORG_From.Text = orgName
   

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskORG_From_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskORG_To_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call ClearGrid
   txtORG_To.Text = ""
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskORG_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskORG_To_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim orgCode As String
   Dim orgSubCode As String
   Dim orgName As String
   Dim OrgID As String
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   Call getOrg(orgCode, orgSubCode, OrgID, orgName, mskORG_To.Text)
   
   mskORG_To.Text = Format_Org(orgCode & orgSubCode)
   txtORG_To.Text = orgName
   

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskORG_To_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_NO_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearGrid

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_NO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
