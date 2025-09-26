VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSB17 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7485
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11880
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7485
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin EMS.uEMSPrintSearch usrPrint 
      Height          =   495
      Left            =   30
      TabIndex        =   18
      Top             =   6600
      Width           =   9000
      _ExtentX        =   15875
      _ExtentY        =   873
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6585
      Left            =   30
      TabIndex        =   8
      Top             =   -30
      Width           =   11655
      Begin VB.Frame fraInput 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1125
         Left            =   90
         TabIndex        =   13
         Top             =   150
         Width           =   11490
         Begin EMS.ComboSelect cboDocStatus 
            Height          =   315
            Left            =   6090
            TabIndex        =   17
            Top             =   225
            Width           =   2200
            _ExtentX        =   3889
            _ExtentY        =   556
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin EMS.SmartTextBox txtF20 
            Height          =   315
            Left            =   2100
            TabIndex        =   15
            Top             =   225
            Width           =   2500
            _ExtentX        =   4419
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.PictureBox Picture2 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   10
            Top             =   0
            Width           =   0
         End
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   9
            Top             =   0
            Width           =   0
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9270
            TabIndex        =   5
            Top             =   620
            Width           =   1395
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9270
            TabIndex        =   4
            Top             =   230
            Width           =   1395
         End
         Begin VB.CommandButton cmdDateFr 
            Height          =   315
            Left            =   3180
            Style           =   1  'Graphical
            TabIndex        =   1
            Top             =   630
            Width           =   375
         End
         Begin VB.CommandButton cmdDateTo 
            Height          =   315
            Left            =   7170
            Style           =   1  'Graphical
            TabIndex        =   3
            Top             =   630
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDateFr 
            Height          =   315
            Left            =   2100
            TabIndex        =   0
            Top             =   630
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDateTo 
            Height          =   315
            Left            =   6090
            TabIndex        =   2
            Top             =   630
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label lblDocStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะเอกสาร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4965
            TabIndex        =   16
            Top             =   225
            Width           =   990
         End
         Begin VB.Label lblF20 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ใบเบิกเลขที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1170
            TabIndex        =   14
            Top             =   225
            Width           =   840
         End
         Begin VB.Label lblF20DateFr 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1545
            TabIndex        =   12
            Top             =   630
            Width           =   480
         End
         Begin VB.Label lblF20DateTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5790
            TabIndex        =   11
            Top             =   630
            Width           =   180
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   5085
         Left            =   90
         TabIndex        =   6
         Top             =   1320
         Width           =   11460
         _ExtentX        =   20214
         _ExtentY        =   8969
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         AllowColumnDrag =   0   'False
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
         FormatStyle(1)  =   "frmEMSSB17.frx":0000
         FormatStyle(2)  =   "frmEMSSB17.frx":015C
         FormatStyle(3)  =   "frmEMSSB17.frx":020C
         FormatStyle(4)  =   "frmEMSSB17.frx":02C0
         FormatStyle(5)  =   "frmEMSSB17.frx":0398
         FormatStyle(6)  =   "frmEMSSB17.frx":0450
         FormatStyle(7)  =   "frmEMSSB17.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSSB17.frx":0550
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10215
      TabIndex        =   7
      Top             =   6680
      Width           =   1395
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11880
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSSB17"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Event UnloadForm()

Private Const MODULE_NAME = "frmEMSSB17"
Private Const FORM_TITLE = "สืบค้นข้อมูลใบเบิกของ(พ.20)"
Private Const SCREEN_ID = "EMSSB17"
Private mSCREEN_NO As String

Private f20_service As clsF20_DAO
Private f20_data As clsF20_DTO

Private mLock As clsLockUI
Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private statusName() As String

Private Enum GRID_DATA
   COL_F20_NO = 0
   COL_F20_DATE
   COL_PROCURE_METHOD
   COL_F101_NO
   COL_F101_DATE
   COL_REF_DOC_NO
   COL_REF_DOC_DATE
   COL_F109_NO
   COL_F109_DATE
   COL_F128_NO
   COL_F128_DATE
   COL_TOT_AMT
   COL_COUNT
End Enum

Private Enum TYPE_UI
   ALL = 0
   SRH_CONDITION
   GRD_DATA
End Enum

Private Enum DOC_STAT
   ALL = 1
   NO_DOC
   F101
   F122_TENDER
   F1281
   COL_COUNT = F1281
End Enum

Private Sub cboDocStatus_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If f20_data.GET_F20_ARRAY.ItemCount > 0 And _
      cboDocStatus.ValueStr <> DOC_STAT.ALL Then Call ClearUI(GRD_DATA)
   
   cboDocStatus.listindex = DOC_STAT.ALL - 1
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboDocStatus_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboDocStatus_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If f20_data.GET_F20_ARRAY.ItemCount > 0 Then Call ClearUI(GRD_DATA)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboDocStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearUI
   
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

Private Sub cmdDateFr_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim lastDate As String
   lastDate = mskDateFr.Text
   
   Call ClickCalendar(mskDateFr)
   Call SetHighLightMaskEdBox(mskDateFr)
   Call SetFocusControl(mskDateFr)
   
   If f20_data.GET_F20_ARRAY.ItemCount > 0 And _
      lastDate <> mskDateFr.Text Then Call ClearUI(GRD_DATA)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDateFr_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDateTo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim lastDate As String
   lastDate = mskDateTo.Text
   
   Call ClickCalendar(mskDateTo)
   Call SetHighLightMaskEdBox(mskDateTo)
   Call SetFocusControl(mskDateTo)
   
   If f20_data.GET_F20_ARRAY.ItemCount > 0 And _
      lastDate <> mskDateTo.Text Then Call ClearUI(GRD_DATA)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDateTo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   RaiseEvent UnloadForm
   Call Unload(Me)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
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
   
   If Not Validate Then GoTo BEFORE_EXIT
   If f20_data.GET_F20_ARRAY.ItemCount > 0 Then Call ClearUI(GRD_DATA)
      
   Call GetUI
   
   If Not SrhF20 Then GoTo BEFORE_EXIT
   
   Call SetUI(GRD_DATA)
   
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

Private Sub mskDateFr_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If f20_data.GET_F20_ARRAY.ItemCount > 0 Then Call ClearUI(GRD_DATA)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDateFr_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDateTo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If f20_data.GET_F20_ARRAY.ItemCount > 0 Then Call ClearUI(GRD_DATA)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDateTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF20_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If f20_data.GET_F20_ARRAY.ItemCount > 0 Then Call ClearUI(GRD_DATA)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF20_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub usrPrint_BeforePrint()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim separateChar As String
   Dim searchCondition As String

   separateChar = ""
   searchCondition = ""
   
   If txtF20.Text <> "" Then
      searchCondition = searchCondition & separateChar & _
                        lblF20.Caption & " : " & txtF20.Text
      separateChar = ", "
   End If
   
   If cboDocStatus.Text <> "" Then
      searchCondition = searchCondition & separateChar & _
                        lblDocStatus.Caption & " : " & cboDocStatus.Text
      separateChar = ", "
   End If
   
   If mskDateFr.Text <> gConstMskDate Then
      searchCondition = searchCondition & separateChar & _
                        lblF20DateFr.Caption & " " & mskDateFr.Text
      separateChar = " "
      If mskDateTo.Text <> gConstMskDate Then
         searchCondition = searchCondition & separateChar & _
                           lblF20DateTo.Caption & " " & mskDateTo.Text
      End If
   End If
   
   
   usrPrint.ReportCondition = searchCondition
   usrPrint.ConditionNotBold = True
   
   usrPrint.UseDefault = False
   usrPrint.HeaderFormat = "^9|^6|^10|^9|^6|^8|^8|^9|^6|^9|^6|^10;" '96
   usrPrint.DataFormat = "<9|^6|<10|<9|^6|<8|^8|<9|^6|<9|^6|>10;" '96
   usrPrint.AdjustFormat = "0.9|||0.9||0.9||0.9||0.9||"
   usrPrint.FontSize = 10
   usrPrint.MarginLeft = 700
   usrPrint.MarginRight = 700
   usrPrint.GridData = grdData
   usrPrint.DGrd = mCGridEx
   usrPrint.GridArr = mCArray
   usrPrint.reportName = FORM_TITLE
   usrPrint.SCREEN_NO = SCREEN_ID
   usrPrint.PrintColumn = GRID_DATA.COL_COUNT
   Call usrPrint.ReadyPrint
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "usrPrint_BeforePrint")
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

   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE
   'Call Refresh_Tab_Control(Me)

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
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mSCREEN_NO = Format_ScreenNo(SCREEN_ID, gCurrAppPartType)
   Me.tag = mSCREEN_NO

   Set f20_service = New clsF20_DAO
   Set f20_data = New clsF20_DTO

   Call LoadControl
   Call initGrid
   Call SetEnableUI
   
   Call SetFocusControl(txtF20)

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
   
   Set f20_service = Nothing
   Set f20_data = Nothing
   
   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใบเบิกเลขที่", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลงวันที่", 15, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ซื้อโดยวิธี", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-01", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.1-01", 15, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-22/ประกวดราคา", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.1-22/ประกวดราคา", 15, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่สัญญา", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สัญญา", 15, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-28", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.1-28", 15, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 25, jgexAlignRight)

   m_TotalWidth = 110

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 600)

   Call mCArray.init(GRID_DATA.COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetEnableUI()
On Error GoTo ErrHandle

   usrPrint.Enabled = IIf(f20_data.GET_F20_ARRAY.ItemCount > 0, True, False)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnableUI")
   Err.Raise gErrhandler.LastErrNo, "SetEnableUI", gErrhandler.LastErrMsg
End Sub

Private Sub LoadControl()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Call SetTabIndex(txtF20, Index)
   Call SetTabIndex(mskDateFr, Index)
   Call SetTabIndex(cmdDateFr, Index)
   Call SetTabIndex(mskDateTo, Index)
   Call SetTabIndex(cmdDateTo, Index)
   Call SetTabIndex(cboDocStatus, Index)

   Call SetTabIndex(cmdSearch, Index)
   Call SetTabIndex(cmdClear, Index)
   
   Call SetTabIndex(grdData, Index)
   
   Call SetTabIndex(usrPrint, Index, , True)
   Call SetTabIndex(cmdExit, Index)

   Call SetTextBoxProperty(txtF20, 20, eNormal, vbLeftJustify)

   mskDateFr.Text = gConstMskDate
   mskDateTo.Text = gConstMskDate

   cmdDateFr.Picture = LoadResPicture("CALENDAR", 0)
   cmdDateTo.Picture = LoadResPicture("CALENDAR", 0)
   
   ReDim statusName(1 To DOC_STAT.COL_COUNT) As String
   statusName(DOC_STAT.ALL) = "ทั้งหมด"
   statusName(DOC_STAT.NO_DOC) = "ยังไม่ดำเนินการต่อ"
   statusName(DOC_STAT.F101) = "จัดทำ พ.1-01 แล้ว"
   statusName(DOC_STAT.F122_TENDER) = "จัดทำสัญญาซื้อขาย/พ.1-28 แล้ว"
   statusName(DOC_STAT.F1281) = "ตรวจรับแล้ว"
   
   Call cboDocStatus.AddItemData(statusName(DOC_STAT.ALL), , DOC_STAT.ALL)
   Call cboDocStatus.AddItemData(statusName(DOC_STAT.NO_DOC), , DOC_STAT.NO_DOC)
   Call cboDocStatus.AddItemData(statusName(DOC_STAT.F101), , DOC_STAT.F101)
   Call cboDocStatus.AddItemData(statusName(DOC_STAT.F122_TENDER), , DOC_STAT.F122_TENDER)
   Call cboDocStatus.AddItemData(statusName(DOC_STAT.F1281), , DOC_STAT.F1281)

   cboDocStatus.listindex = DOC_STAT.ALL - 1
   
   usrPrint.SCREEN_NO = mSCREEN_NO
   
   f20_data.SET_STATUS = cboDocStatus.ValueStr
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadControl")
   Err.Raise gErrhandler.LastErrNo, "LoadControl", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex(frmUI As control, ByRef Index As Integer, Optional ByVal TabStop As Boolean = True, Optional ByVal forceSet As Boolean = False)
On Error GoTo ErrHandle

   If Not TypeOf frmUI Is Frame And _
      Not TypeOf frmUI Is GridEX And _
      Not TypeOf frmUI Is SmartTab And _
      Not TypeOf frmUI Is CheckBox And _
      Not TypeOf frmUI Is MaskEdBox And _
      Not TypeOf frmUI Is ComboSelect And _
      Not TypeOf frmUI Is SmartTextBox And _
      Not TypeOf frmUI Is CommandButton And _
      Not TypeOf frmUI Is OptionButton And Not forceSet Then GoTo BEFORE_EXIT

   If Index < 0 Then GoTo BEFORE_EXIT

   frmUI.tabIndex = Index
   frmUI.TabStop = TabStop

   Index = Index + 1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetTextBoxProperty(txtUI As SmartTextBox, _
                               ByVal maxLength As Integer, _
                               ByVal inputStyle As eInputStyle, _
                               ByVal alignMent As AlignmentConstants, _
                               Optional ByVal maxVal As String = gConstFormat_16Digit)
On Error GoTo ErrHandle

   txtUI.maxLength = maxLength
   txtUI.inputStyle = inputStyle
   txtUI.alignMent = alignMent

   If inputStyle = eNumberOnly Or inputStyle = eNumberHasComma Then
      If maxVal = gConstFormat_16Digit Then maxVal = gConstFormat_14
      txtUI.MaxValue = CLng(maxVal)
   ElseIf inputStyle = eCurrency Or inputStyle = eFloating Then
      txtUI.MaxValue = CDbl(maxVal)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTextBoxProperty")
   Err.Raise gErrhandler.LastErrNo, "SetTextBoxProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetFocusControl(frmUI As control)
On Error GoTo ErrHandle

   If Not TypeOf frmUI Is GridEX And _
      Not TypeOf frmUI Is SmartTab And _
      Not TypeOf frmUI Is CheckBox And _
      Not TypeOf frmUI Is MaskEdBox And _
      Not TypeOf frmUI Is ComboSelect And _
      Not TypeOf frmUI Is SmartTextBox And _
      Not TypeOf frmUI Is CommandButton And _
      Not TypeOf frmUI Is OptionButton Then GoTo BEFORE_EXIT
      
   If Not mLock Is Nothing Then mLock.UnlockUI
   If frmUI.Visible And frmUI.Enabled Then
      frmUI.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusControl")
   Err.Raise gErrhandler.LastErrNo, "SetFocusControl", gErrhandler.LastErrMsg
End Sub

Private Sub GetUI()
On Error GoTo ErrHandle

   f20_data.SET_F20_NO = txtF20.Text
   f20_data.SET_F20_DATE_FR = DateDMY2YMD(mskDateFr.Text)
   f20_data.SET_F20_DATE_TO = DateDMY2YMD(mskDateTo.Text)
   f20_data.SET_STATUS = cboDocStatus.ValueStr

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetUI")
   Err.Raise gErrhandler.LastErrNo, "GetUI", gErrhandler.LastErrMsg
End Sub

Private Sub ClearUI(Optional ByVal clearType As TYPE_UI = TYPE_UI.ALL, Optional ByVal byRecursive As Boolean = False)
On Error GoTo ErrHandle
   
   Select Case clearType
      Case TYPE_UI.ALL
         Call ClearUI(SRH_CONDITION, True)
         Call ClearUI(GRD_DATA, True)
      
         Call SetUI
      
      Case TYPE_UI.SRH_CONDITION
         f20_data.SET_F20_NO = ""
         f20_data.SET_F20_DATE_FR = ""
         f20_data.SET_F20_DATE_TO = ""
         f20_data.SET_STATUS = DOC_STAT.ALL
         
         If Not byRecursive Then
            Call SetUI(SRH_CONDITION)
         End If
         
      Case TYPE_UI.GRD_DATA
         f20_data.GET_F20_ARRAY.Clear
         
         If Not byRecursive Then
            Call SetUI(GRD_DATA)
         End If
   End Select
   
   usrPrint.ClearField

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearUI")
   Err.Raise gErrhandler.LastErrNo, "ClearUI", gErrhandler.LastErrMsg
End Sub

Private Sub SetUI(Optional ByVal setType As TYPE_UI = TYPE_UI.ALL)
On Error GoTo ErrHandle
   
   Select Case setType
      Case TYPE_UI.ALL
         Call SetUI(SRH_CONDITION)
         Call SetUI(GRD_DATA)
      
      Case TYPE_UI.SRH_CONDITION
         txtF20.Text = f20_data.GET_F20_NO
         mskDateFr.Text = ThaiDate(f20_data.GET_F20_DATE_FR, , True)
         mskDateTo.Text = ThaiDate(f20_data.GET_F20_DATE_TO, , True)
         
         Select Case f20_data.GET_STATUS
            Case DOC_STAT.ALL
               cboDocStatus.listindex = DOC_STAT.ALL - 1
            
            Case DOC_STAT.NO_DOC
               cboDocStatus.listindex = DOC_STAT.NO_DOC - 1
               
            Case DOC_STAT.F101
               cboDocStatus.listindex = DOC_STAT.F101 - 1
               
            Case DOC_STAT.F122_TENDER
               cboDocStatus.listindex = DOC_STAT.F122_TENDER - 1
               
            Case DOC_STAT.F1281
               cboDocStatus.listindex = DOC_STAT.F1281 - 1
         End Select
         
      Case TYPE_UI.GRD_DATA
         Dim i As Integer
         Dim pdata(GRID_DATA.COL_COUNT) As String
         Dim tmpData() As String
         
         mCArray.Clear
         
         For i = 1 To f20_data.GET_F20_ARRAY.ItemCount
            If Not f20_data.GetRowDataDetail(tmpData, i) Then GoTo BEFORE_EXIT
            pdata(GRID_DATA.COL_F20_NO) = tmpData(SRH_F20.COL_F20_NO)
            pdata(GRID_DATA.COL_F20_DATE) = ThaiDate(tmpData(SRH_F20.COL_F20_DATE))
            pdata(GRID_DATA.COL_PROCURE_METHOD) = tmpData(SRH_F20.COL_PROCURE_METHOD)
            pdata(GRID_DATA.COL_F101_NO) = tmpData(SRH_F20.COL_F101_NO)
            pdata(GRID_DATA.COL_F101_DATE) = ThaiDate(tmpData(SRH_F20.COL_F101_DATE))
            pdata(GRID_DATA.COL_REF_DOC_NO) = tmpData(SRH_F20.COL_REF_DOC_NO)
            pdata(GRID_DATA.COL_REF_DOC_DATE) = ThaiDate(tmpData(SRH_F20.COL_REF_DOC_DATE))
            pdata(GRID_DATA.COL_F109_NO) = tmpData(SRH_F20.COL_F109_NO)
            pdata(GRID_DATA.COL_F109_DATE) = ThaiDate(tmpData(SRH_F20.COL_F109_DATE))
            pdata(GRID_DATA.COL_F128_NO) = tmpData(SRH_F20.COL_F128_NO)
            pdata(GRID_DATA.COL_F128_DATE) = ThaiDate(tmpData(SRH_F20.COL_F128_DATE))
            pdata(GRID_DATA.COL_TOT_AMT) = Format_Number(tmpData(SRH_F20.COL_TOT_AMT))
            
            If Not mCArray.Add(pdata) Then GoTo BEFORE_EXIT
         Next
         
         mCGridEx.Rebind
         Call SetEnableUI
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Function SrhF20() As Boolean
On Error GoTo ErrHandle
   
   SrhF20 = False
   
   If Not f20_service.SrhF20(f20_data) Then GoTo BEFORE_EXIT
   
   SrhF20 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SrhF20")
   Err.Raise gErrhandler.LastErrNo, "SrhF20", gErrhandler.LastErrMsg
End Function

Private Function Validate() As Boolean
On Error GoTo ErrHandle
   
   Validate = False
   
   If Not AccValidate_Lengh(txtF20.Text, lblF20.Caption, 1, txtF20.maxLength, False, True) Then
      Call SetFocusControl(txtF20)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDateFr.Text, lblF20DateFr.Caption) Then
      Call SetFocusControl(mskDateFr)
      GoTo BEFORE_EXIT
   End If
   
   If mskDateFr <> gConstMskDate And mskDateTo = gConstMskDate Then
      mskDateTo = mskDateFr
   End If
   
   If Not AccValidate_Date(mskDateTo.Text, lblF20DateTo.Caption) Then
      Call SetFocusControl(mskDateTo)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo(mskDateFr.Text, mskDateTo.Text, lblF20DateFr.Caption, lblF20DateTo.Caption) Then
      Call SetFocusControl(mskDateFr)
      GoTo BEFORE_EXIT
   End If
   
   Validate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate")
   Err.Raise gErrhandler.LastErrNo, "Validate", gErrhandler.LastErrMsg
End Function
