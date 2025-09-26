VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS402s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสารลงทะเบียนคุม กลุ่มอาคารสถานที่ [frmACCS402s]"
   ClientHeight    =   6780
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10350
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6780
   ScaleWidth      =   10350
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1515
      Left            =   30
      TabIndex        =   3
      Top             =   60
      Width           =   10275
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Left            =   1470
         Style           =   2  'Dropdown List
         TabIndex        =   22
         Top             =   720
         Width           =   2100
      End
      Begin VB.ComboBox cboDocType 
         Height          =   315
         Left            =   1470
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   1080
         Width           =   5070
      End
      Begin VB.CommandButton cmdDocDate 
         Height          =   315
         Index           =   1
         Left            =   8070
         Style           =   1  'Graphical
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   360
         Width           =   375
      End
      Begin VB.CommandButton cmdReceiveDate 
         Height          =   315
         Index           =   1
         Left            =   8070
         Style           =   1  'Graphical
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   720
         Width           =   375
      End
      Begin VB.CommandButton cmdReceiveDate 
         Height          =   315
         Index           =   0
         Left            =   6120
         Style           =   1  'Graphical
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   720
         Width           =   375
      End
      Begin VB.CommandButton cmdDocDate 
         Height          =   315
         Index           =   0
         Left            =   6120
         Style           =   1  'Graphical
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   360
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   8960
         TabIndex        =   5
         Top             =   360
         Width           =   1215
      End
      Begin VB.CommandButton cmdClearCon 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   8960
         TabIndex        =   4
         Top             =   780
         Width           =   1215
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   1470
         TabIndex        =   11
         Top             =   360
         Width           =   2100
         _ExtentX        =   3704
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin MSMask.MaskEdBox mskDocDate 
         Height          =   315
         Index           =   0
         Left            =   4950
         TabIndex        =   12
         Top             =   360
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskReceiveDate 
         Height          =   315
         Index           =   0
         Left            =   4950
         TabIndex        =   13
         Top             =   720
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDocDate 
         Height          =   315
         Index           =   1
         Left            =   6900
         TabIndex        =   14
         Top             =   360
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskReceiveDate 
         Height          =   315
         Index           =   1
         Left            =   6900
         TabIndex        =   15
         Top             =   720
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
         Left            =   885
         TabIndex        =   23
         Top             =   780
         Width           =   465
      End
      Begin VB.Label lblDocType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทเอกสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   270
         TabIndex        =   21
         Top             =   1140
         Width           =   1080
      End
      Begin VB.Label lblDocDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   6620
         TabIndex        =   20
         Top             =   420
         Width           =   180
      End
      Begin VB.Label lblReceiveDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   6620
         TabIndex        =   19
         Top             =   780
         Width           =   180
      End
      Begin VB.Label lblReceiveDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ตรวจรับ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   3945
         TabIndex        =   18
         Top             =   780
         Width           =   885
      End
      Begin VB.Label lblDocDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เอกสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   3990
         TabIndex        =   17
         Top             =   420
         Width           =   840
      End
      Begin VB.Label lblDocNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่เอกสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   465
         TabIndex        =   16
         Top             =   420
         Width           =   885
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9075
      TabIndex        =   1
      Top             =   6345
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   30
      TabIndex        =   0
      Top             =   6345
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4605
      Left            =   30
      TabIndex        =   2
      Top             =   1640
      Width           =   10275
      _ExtentX        =   18124
      _ExtentY        =   8123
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
      FormatStyle(1)  =   "frmACCS402s.frx":0000
      FormatStyle(2)  =   "frmACCS402s.frx":015C
      FormatStyle(3)  =   "frmACCS402s.frx":020C
      FormatStyle(4)  =   "frmACCS402s.frx":02C0
      FormatStyle(5)  =   "frmACCS402s.frx":0398
      FormatStyle(6)  =   "frmACCS402s.frx":0450
      FormatStyle(7)  =   "frmACCS402s.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS402s.frx":0550
   End
End
Attribute VB_Name = "frmACCS402s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS402s"
Private Const SCREEN_ID = "ACCS402s"
Private Const TITLE_NAME = "ค้นหาเอกสารลงทะเบียนคุม กลุ่มอาคารสถานที่"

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

Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private mSelected As Boolean
Private mRegDocID As String
Private mRegDocNo As String
Private mDoc_status As String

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
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Property Get P_REG_DOC_ID() As String
On Error GoTo ErrHandle
   P_REG_DOC_ID = mRegDocID
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_P_REG_DOC_ID")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Property Get P_REG_DOC_NO() As String
On Error GoTo ErrHandle
   P_REG_DOC_NO = mRegDocNo
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_P_REG_DOC_NO")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

'##################################################################
'#                                                                #
'#                        FUNCTION ZONE                           #
'#                                                                #
'##################################################################

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REG_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจรับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนอาคาร", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 3, jgexAlignLeft)
   
   m_TotalWidth = 16
      
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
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
   Dim sDocNo As String
   Dim sDocDateFr As String
   Dim sDocDateTo As String
   Dim sReceiveDateFr As String
   Dim sReceiveDateTo As String
   Dim sDocType As String
   Dim strDocStatus As String

   LoadData = False

   
   mCArray.Clear
   mCGridEx.Rebind
   
   sServiceName = "A4_SrhRegDoc"
   
   sDocNo = txtDocNO.Text
   sDocDateFr = DateDMY2YMD(mskDocDate(0).Text)
   sDocDateTo = DateDMY2YMD(mskDocDate(1).Text)
   
   sReceiveDateFr = DateDMY2YMD(mskReceiveDate(0).Text)
   sReceiveDateTo = DateDMY2YMD(mskReceiveDate(1).Text)
   sDocType = EncodeDocType(cboDocType.listindex)
   
   strDocStatus = ""
   Select Case cboStatus.listindex
    Case 1: strDocStatus = "O"
    Case 2: strDocStatus = "C"
   End Select
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "B") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE", sDocType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_STATUS", strDocStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FROM", sDocDateFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", sDocDateTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_DATE_FROM", sReceiveDateFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_DATE_TO", sReceiveDateTo) Then GoTo BEFORE_EXIT
   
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
         pData(GCOL.C_DOC_STATUS) = IIf(strDocStatus = "O", "สร้างเอกสาร", "ยืนยันข้อมูลแล้ว")
         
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

Private Function validateData() As Boolean
On Error GoTo ErrHandle
Dim ErrorType As Enum_ErrorType
validateData = False
   
   If Not AccValidate_Date_FromTo_Ex(mskDocDate(0), mskDocDate(1), lblDocDate(0).Caption, lblDocDate(1).Caption, False, False, , ErrorType) Then
      Select Case ErrorType
         Case ERR_TYPE_FROM
            mLock.UnlockUI
            If mskDocDate(0).Visible And mskDocDate(0).Enabled Then
               mskDocDate(0).SetFocus
            End If
         Case ERR_TYPE_TO
            mLock.UnlockUI
            If mskDocDate(1).Visible And mskDocDate(1).Enabled Then
               mskDocDate(1).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskReceiveDate(0), mskReceiveDate(1), lblReceiveDate(0).Caption, lblReceiveDate(1).Caption, False, False, , ErrorType) Then
      Select Case ErrorType
         Case ERR_TYPE_FROM
            mLock.UnlockUI
            If mskReceiveDate(0).Visible And mskReceiveDate(0).Enabled Then
               mskReceiveDate(0).SetFocus
            End If
         Case ERR_TYPE_TO
            mLock.UnlockUI
            If mskReceiveDate(1).Visible And mskReceiveDate(1).Enabled Then
               mskReceiveDate(1).SetFocus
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

Private Sub LoadDataComboBox()
On Error GoTo ErrHandle

   cboDocType.Clear
   
   cboDocType.AddItem "ใบส่งพัสดุและการโอนย้ายเครื่องจักร - ยานพาหนะ (พ.1-26)"
   cboDocType.AddItem "ใบสั่งซื้อ/สั่งจ้าง (พ.1-28)"
   cboDocType.AddItem "สัญญาซื้อขาย"
   cboDocType.listindex = -1
   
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

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim TabIndex As Integer

   Call SetSmartTextBoxProperty(txtDocNO, TabIndex, , , gMaxLengthDocNo)
   Call SetCtrlProperty(cboStatus, TabIndex)
   
   Call SetMskEdBoxProperty(mskDocDate(0), TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdDocDate(0), TabIndex)
   
   Call SetMskEdBoxProperty(mskDocDate(1), TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdDocDate(1), TabIndex)
   
   Call SetMskEdBoxProperty(mskReceiveDate(0), TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdReceiveDate(0), TabIndex)
   
   Call SetMskEdBoxProperty(mskReceiveDate(1), TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdReceiveDate(1), TabIndex)
   
   Call SetCtrlProperty(cboDocType, TabIndex)
   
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

Private Sub ClearCondition()
On Error GoTo ErrHandle

   If cboDocType.ListCount > 0 Then
      cboDocType.listindex = 0
   Else
      cboDocType.listindex = -1
   End If
   
   
   
   txtDocNO.Text = ""
   
   mskDocDate(0).Text = gConstMskDate
   mskDocDate(1).Text = gConstMskDate
   
   mskReceiveDate(0).Text = gConstMskDate
   mskReceiveDate(1).Text = gConstMskDate

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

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

'##################################################################
'#                                                                #
'#                      CONTROL EVENT ZONE                        #
'#                                                                #
'##################################################################

Private Sub cboDocType_Change()
On Error GoTo ErrHandle

   MainMode = Initial
   Call ClearGrid
   Call SetLocalMode(MainMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboDocType_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboDocType_Click()
On Error GoTo ErrHandle

   MainMode = Initial
   Call ClearGrid
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboDocType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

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

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

   If grdData.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT

   mSelected = True
   mRegDocID = mCArray(grdData.row, GCOL.C_REG_DOC_ID)
   mRegDocNo = mCArray(grdData.row, GCOL.C_DOC_NO)
   
   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdChoose_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClearCon_Click()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind
   
   cboDocType.listindex = -1
   
   If mDoc_status <> "C" Then
        cboStatus.listindex = 0
   End If
   
   txtDocNO.Text = ""
   
   mskDocDate(0).Text = gConstMskDate
   mskDocDate(1).Text = gConstMskDate
   
   mskReceiveDate(0).Text = gConstMskDate
   mskReceiveDate(1).Text = gConstMskDate

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClearCon_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDocDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDocDate(Index))
   
   mLock.UnlockUI
   If mskDocDate(Index).Visible And mskDocDate(Index).Enabled Then
      mskDocDate(Index).SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdReceiveDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskReceiveDate(Index))
   mLock.UnlockUI
   If mskReceiveDate(Index).Visible And mskReceiveDate(Index).Enabled Then
      mskReceiveDate(Index).SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdReceiveDate_Click")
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

  Unload Me
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub mskDocDate_Change(Index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid
   MainMode = Initial
   Call SetLocalMode(MainMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDocDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDocDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDocDate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDocDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskReceiveDate_Change(Index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid
   MainMode = Initial
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskReceiveDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskReceiveDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskReceiveDate(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskReceiveDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   MainMode = Initial
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################
'#                                                                #
'#                       FORM EVENT ZONE                          #
'#                                                                #
'##################################################################

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   
   Call CenterForm(Me)
   Call InitForm_Style(Me, True, True, True)
   Call InitGrid
   Call InitCtrlProperty
   
   Call LoadDataComboBox
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   
   Set frmACCS402s = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   If grdData.row > grdData.ItemCount Then GoTo BEFORE_EXIT
   If grdData.row = 0 Then GoTo BEFORE_EXIT
   
   mSelected = True
   mRegDocID = mCArray(grdData.row, GCOL.C_REG_DOC_ID)
   mRegDocNo = mCArray(grdData.row, GCOL.C_DOC_NO)
   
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
