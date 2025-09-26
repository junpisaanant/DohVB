VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS403s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสารลงทะเบียนคุม กลุ่มอาคารสถานที่ กรณีต่อเติมอาคาร [frmACCS403s]"
   ClientHeight    =   6810
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10380
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6810
   ScaleWidth      =   10380
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1540
      Left            =   60
      TabIndex        =   3
      Top             =   60
      Width           =   10275
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Left            =   1500
         Style           =   2  'Dropdown List
         TabIndex        =   22
         Top             =   700
         Width           =   2100
      End
      Begin VB.CommandButton cmdClearCon 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   8850
         TabIndex        =   10
         Top             =   680
         Width           =   1215
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   8850
         TabIndex        =   9
         Top             =   270
         Width           =   1215
      End
      Begin VB.CommandButton cmdDocExDate 
         Height          =   315
         Index           =   0
         Left            =   6150
         Style           =   1  'Graphical
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   345
         Width           =   375
      End
      Begin VB.CommandButton cmdDocExRxDate 
         Height          =   315
         Index           =   0
         Left            =   6150
         Style           =   1  'Graphical
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   700
         Width           =   375
      End
      Begin VB.CommandButton cmdDocExRxDate 
         Height          =   315
         Index           =   1
         Left            =   8100
         Style           =   1  'Graphical
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   700
         Width           =   375
      End
      Begin VB.CommandButton cmdDocExDate 
         Height          =   315
         Index           =   1
         Left            =   8100
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   330
         Width           =   375
      End
      Begin VB.ComboBox cboDocExType 
         Height          =   315
         Left            =   1500
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   1060
         Width           =   5060
      End
      Begin EMS.SmartTextBox txtDocExNo 
         Height          =   315
         Left            =   1500
         TabIndex        =   11
         Top             =   345
         Width           =   2100
         _extentx        =   3704
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   16777215
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         id              =   ""
         fixlength       =   0
         textfont        =   "frmACCS403s.frx":0000
         textfont        =   "frmACCS403s.frx":002C
      End
      Begin MSMask.MaskEdBox mskDocExDate 
         Height          =   315
         Index           =   0
         Left            =   4980
         TabIndex        =   12
         Top             =   345
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDocExRxDate 
         Height          =   315
         Index           =   0
         Left            =   4980
         TabIndex        =   13
         Top             =   700
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDocExDate 
         Height          =   315
         Index           =   1
         Left            =   6930
         TabIndex        =   14
         Top             =   330
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDocExRxDate 
         Height          =   315
         Index           =   1
         Left            =   6930
         TabIndex        =   15
         Top             =   700
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   915
         TabIndex        =   23
         Top             =   760
         Width           =   465
      End
      Begin VB.Label lblDocExNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่เอกสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   495
         TabIndex        =   21
         Top             =   405
         Width           =   885
      End
      Begin VB.Label lblDocExDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เอกสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   4020
         TabIndex        =   20
         Top             =   405
         Width           =   840
      End
      Begin VB.Label lblDocExRxDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ตรวจรับ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   3975
         TabIndex        =   19
         Top             =   720
         Width           =   885
      End
      Begin VB.Label lblDocExRxDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   6650
         TabIndex        =   18
         Top             =   760
         Width           =   180
      End
      Begin VB.Label lblDocExDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   6650
         TabIndex        =   17
         Top             =   405
         Width           =   180
      End
      Begin VB.Label lblDocExType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทเอกสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   300
         TabIndex        =   16
         Top             =   1120
         Width           =   1080
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   1
      Top             =   6375
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9075
      TabIndex        =   0
      Top             =   6375
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4725
      Left            =   60
      TabIndex        =   2
      Top             =   1640
      Width           =   10245
      _ExtentX        =   18071
      _ExtentY        =   8334
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmACCS403s.frx":0058
      FormatStyle(2)  =   "frmACCS403s.frx":01B4
      FormatStyle(3)  =   "frmACCS403s.frx":0264
      FormatStyle(4)  =   "frmACCS403s.frx":0318
      FormatStyle(5)  =   "frmACCS403s.frx":03F0
      FormatStyle(6)  =   "frmACCS403s.frx":04A8
      FormatStyle(7)  =   "frmACCS403s.frx":0588
      ImageCount      =   0
      PrinterProperties=   "frmACCS403s.frx":05A8
   End
End
Attribute VB_Name = "frmACCS403s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS403s"
Private Const SCREEN_ID = "ACCS403s"
Private Const TITLE_NAME = "ค้นหาเอกสารลงทะเบียนคุม กลุ่มอาคารสถานที่ กรณีต่อเติมอาคาร"

Private Enum GCOL
   C_REG_DOC_ID = 0
   C_DOC_NO
   C_DOC_DATE
   C_RECEIVE_DATE
   C_QUATITY
   C_PRICE
   C_DOC_STATUS
   C_REMARK
   C_COUNT
End Enum

Private MainMode As Enum_ScrMode

Private mRegDocID As String
Private mRegDocNo As String
Private mSelected As Boolean
Private mDoc_status As String

Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Public Property Let P_DOC_STATUS(value As String)
   mDoc_status = value
End Property

Public Property Get P_SELECTED() As Boolean
On Error GoTo ErrHandle

   P_SELECTED = mSelected
   
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_P_SELECTED")
   Err.Raise gErrhandler.LastErrNo, "PropGet_P_SELECTED", gErrhandler.LastErrMsg
End Property

Public Property Get P_REG_DOC_ID() As String
On Error GoTo ErrHandle

   P_REG_DOC_ID = mRegDocID

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_P_REG_DOC_ID")
   Err.Raise gErrhandler.LastErrNo, "PropGet_P_REG_DOC_ID", gErrhandler.LastErrMsg
End Property

Public Property Get P_REG_DOC_NO() As String
On Error GoTo ErrHandle

   P_REG_DOC_NO = mRegDocNo

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_P_REG_DOC_NO")
   Err.Raise gErrhandler.LastErrNo, "PropGet_P_REG_DOC_NO", gErrhandler.LastErrMsg
End Property

'-------------------------- F(x) --------------------------

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REG_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจรับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนรายการต่อเติม", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 3, jgexAlignLeft)
   
   m_TotalWidth = 18
      
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function EncodeDocType(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case 0
         EncodeDocType = A4_DOC_TYPE_01
      Case 1
         EncodeDocType = A4_DOC_TYPE_02
      Case 2
         EncodeDocType = A4_DOC_TYPE_03
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeDocType")
   Err.Raise gErrhandler.LastErrNo, "EncodeDocType", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
Dim rowCount As Integer
Dim pData() As String
Dim cls As clsPipeData

Dim i As Integer

LoadData = False

Dim sDocNo As String
Dim sDocDateFr As String
Dim sDocDateTo As String
Dim sReceiveDateFr As String
Dim sReceiveDateTo As String
Dim strDocStatus As String

Dim sDocType As String

   mCArray.Clear
   mCGridEx.Rebind

   sServiceName = "A4_SrhRegDoc"
   
   sDocNo = txtDocExNo.Text
   sDocDateFr = DateDMY2YMD(mskDocExDate(0).Text)
   sDocDateTo = DateDMY2YMD(mskDocExDate(1).Text)

   sReceiveDateFr = DateDMY2YMD(mskDocExRxDate(0).Text)
   sReceiveDateTo = DateDMY2YMD(mskDocExRxDate(1).Text)
   
   sDocType = EncodeDocType(cboDocExType.listindex)
   
   strDocStatus = ""
   Select Case cboStatus.listindex
    Case 1: strDocStatus = "O"
    Case 2: strDocStatus = "C"
   End Select

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "E") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE", sDocType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FROM", sDocDateFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", sDocDateTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_DATE_FROM", sReceiveDateFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_DATE_TO", sReceiveDateTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_STATUS", strDocStatus) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   rowCount = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   Set cls = New clsPipeData
   ReDim pData(GCOL.C_COUNT) As String

   With cls

      Call .init(gSaSc, ColumnPipe, rowCount, GCOL.C_COUNT, rcode)

      Call .SetValue(GCOL.C_REG_DOC_ID, "REG_DOC_ID")
      Call .SetValue(GCOL.C_DOC_NO, "DOC_NO")
      Call .SetValue(GCOL.C_DOC_DATE, "DOC_DATE")
      Call .SetValue(GCOL.C_RECEIVE_DATE, "RECEIVE_DATE")
      Call .SetValue(GCOL.C_QUATITY, "QUANTITY")
      Call .SetValue(GCOL.C_PRICE, "PRICE")
      Call .SetValue(GCOL.C_REMARK, "REMARK")
      Call .SetValue(GCOL.C_DOC_STATUS, "DOC_STATUS")
      
      strDocStatus = ""
      For i = 0 To rowCount - 1
         pData(GCOL.C_REG_DOC_ID) = .GetValue(GCOL.C_REG_DOC_ID)
         pData(GCOL.C_DOC_NO) = .GetValue(GCOL.C_DOC_NO)
         pData(GCOL.C_DOC_DATE) = ThaiDate(.GetValue(GCOL.C_DOC_DATE))
         pData(GCOL.C_RECEIVE_DATE) = ThaiDate(.GetValue(GCOL.C_RECEIVE_DATE))
         pData(GCOL.C_QUATITY) = .GetValue(GCOL.C_QUATITY)
         pData(GCOL.C_PRICE) = Format_Number(.GetValue(GCOL.C_PRICE))
         pData(GCOL.C_REMARK) = .GetValue(GCOL.C_REMARK)
         strDocStatus = .GetValue(GCOL.C_DOC_STATUS)
         pData(GCOL.C_DOC_STATUS) = IIf(strDocStatus = "O", "สร้างเอกสาร", "ยืนยันข้อมูล")

         mCArray.Add pData
      Next i

   End With

   Set cls = Nothing
   mCGridEx.Rebind
   
LoadData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         grdData.Enabled = False
         cmdChoose.Enabled = False
      Case Ready
         grdData.Enabled = True
         cmdChoose.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim TabIndex As Integer

   Call SetSmartTextBoxProperty(txtDocExNo, TabIndex, , , gMaxLengthDocNo)
   Call SetCtrlProperty(cboStatus, TabIndex)
   
   Call SetMskEdBoxProperty(mskDocExDate(0), TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdDocExDate(0), TabIndex)
   
   Call SetMskEdBoxProperty(mskDocExDate(1), TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdDocExDate(1), TabIndex)
   
   Call SetMskEdBoxProperty(mskDocExRxDate(0), TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdDocExRxDate(0), TabIndex)
   
   Call SetMskEdBoxProperty(mskDocExRxDate(1), TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdDocExRxDate(1), TabIndex)
   
   Call SetCtrlProperty(cboDocExType, TabIndex)
   
   Call SetCtrlProperty(cmdSearch, TabIndex)
   Call SetCtrlProperty(cmdClearCon, TabIndex)
   
   Call SetCtrlProperty(grdData, TabIndex)
   
   Call SetCtrlProperty(cmdChoose, TabIndex)
   Call SetCtrlProperty(cmdExit, TabIndex)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   mCArray.Clear
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle

   cboDocExType.listindex = -1
   
   If mDoc_status <> "C" Then
        cboStatus.listindex = 0
   End If
   
   txtDocExNo.Text = ""
   
   mskDocExDate(0).Text = gConstMskDate
   mskDocExDate(1).Text = gConstMskDate
   
   mskDocExRxDate(0).Text = gConstMskDate
   mskDocExRxDate(1).Text = gConstMskDate
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function validateData() As Boolean
On Error GoTo ErrHandle
Dim ErrorType As Enum_ErrorType
validateData = False
   
   If Not AccValidate_Date_FromTo_Ex(mskDocExDate(0), mskDocExDate(1), lblDocExDate(0).Caption, lblDocExDate(1).Caption, False, False, , ErrorType) Then
      Select Case ErrorType
         Case ERR_TYPE_FROM
            mLock.UnlockUI
            If mskDocExDate(0).Visible And mskDocExDate(0).Enabled Then
               mskDocExDate(0).SetFocus
            End If
         Case ERR_TYPE_TO
            mLock.UnlockUI
            If mskDocExDate(1).Visible And mskDocExDate(1).Enabled Then
               mskDocExDate(1).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDocExRxDate(0), mskDocExRxDate(1), lblDocExRxDate(0).Caption, lblDocExRxDate(1).Caption, False, False, , ErrorType) Then
      Select Case ErrorType
         Case ERR_TYPE_FROM
            mLock.UnlockUI
            If mskDocExRxDate(0).Visible And mskDocExRxDate(0).Enabled Then
               mskDocExRxDate(0).SetFocus
            End If
         Case ERR_TYPE_TO
            mLock.UnlockUI
            If mskDocExRxDate(1).Visible And mskDocExRxDate(1).Enabled Then
               mskDocExRxDate(1).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
validateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cboStatus_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'----------------------------------------------------------------------------

Private Sub mskDocExDate_Change(Index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid
   
   MainMode = Initial
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDocExDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDocExDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDocExDate(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDocExDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDocExRxDate_Change(Index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid
   
   MainMode = Initial
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDocExRxDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDocExRxDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDocExRxDate(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDocExRxDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocExNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
   MainMode = Initial
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocExNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboDocExType_Change()
On Error GoTo ErrHandle

   MainMode = Initial
   Call ClearGrid
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboDocExType_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboDocExType_Click()
On Error GoTo ErrHandle

   MainMode = Initial
   Call ClearGrid
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBuildType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClearCon_Click()
On Error GoTo ErrHandle

   Call ClearGrid
   Call ClearField
   
   MainMode = Initial
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClearCon_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDocExDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDocExDate(Index))
   mLock.UnlockUI
   If mskDocExDate(Index).Visible And mskDocExDate(Index).Enabled Then
      mskDocExDate(Index).SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocExDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDocExRxDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDocExRxDate(Index))
   mLock.UnlockUI
   If mskDocExRxDate(Index).Visible And mskDocExRxDate(Index).Enabled Then
      mskDocExRxDate(Index).SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocExRxDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'-------------------------- EVENT --------------------------

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   MainMode = Initial
   Call SetLocalMode(MainMode)

   If Not validateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
   MainMode = Ready
   Call SetLocalMode(MainMode)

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

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

   mRegDocID = mCArray(grdData.row, GCOL.C_REG_DOC_ID)
   mRegDocNo = mCArray(grdData.row, GCOL.C_DOC_NO)
   
   mSelected = True
   
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   If grdData.row = 0 Then GoTo BEFORE_EXIT
   If grdData.row > grdData.ItemCount Then GoTo BEFORE_EXIT
   
   mRegDocID = mCArray(grdData.row, GCOL.C_REG_DOC_ID)
   mRegDocNo = mCArray(grdData.row, GCOL.C_DOC_NO)

   mSelected = True
   
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub LoadDataComboBox()
On Error GoTo ErrHandle

   cboDocExType.Clear
   cboDocExType.AddItem "ใบส่งพัสดุและการโอนย้ายเครื่องจักร - ยานพาหนะ (พ.1-26)"
   cboDocExType.AddItem "ใบสั่งซื้อ/สั่งจ้าง (พ.1-28)"
   cboDocExType.AddItem "สัญญาซื้อขาย"
   cboDocExType.listindex = -1
   
   cboStatus.Clear
   cboStatus.AddItem ("ทั้งหมด")
   cboStatus.AddItem ("สร้างเอกสาร")
   cboStatus.AddItem ("ยืนยันข้อมูลแล้ว")
   If mDoc_status = "C" Then
        cboStatus.listindex = 2
        cboStatus.Enabled = False
   Else
        cboStatus.listindex = 0
        cboStatus.Enabled = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataComboBox")
   Err.Raise gErrhandler.LastErrNo, "LoadDataComboBox", gErrhandler.LastErrMsg
End Sub

'-------------------------- Form Event --------------------------

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)
   
   Call InitForm_Style(Me, True, True, True)
   Call InitGrid
   Call InitCtrlProperty
   
   Call LoadDataComboBox
   Call CenterForm(Me)
   
   MainMode = Initial
   Call SetLocalMode(MainMode)
   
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
  Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmACCS403s = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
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
