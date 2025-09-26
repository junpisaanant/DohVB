VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS410_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสารลงทะเบียนคุม กลุ่มอาคารสถานที่ [frmACCS410_1]"
   ClientHeight    =   6840
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10350
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6840
   ScaleWidth      =   10350
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2085
      Left            =   30
      TabIndex        =   3
      Top             =   0
      Width           =   10275
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Index           =   1
         Left            =   6135
         Style           =   1  'Graphical
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   1050
         Width           =   375
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Index           =   0
         Left            =   4185
         Style           =   1  'Graphical
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   1050
         Width           =   375
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Index           =   3
         Left            =   6135
         Style           =   1  'Graphical
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   1410
         Width           =   375
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Index           =   2
         Left            =   4185
         Style           =   1  'Graphical
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   1410
         Width           =   375
      End
      Begin VB.ComboBox cboDocType 
         Enabled         =   0   'False
         Height          =   315
         Left            =   3000
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   240
         Width           =   4830
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8850
         TabIndex        =   5
         Top             =   240
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   3000
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   645
         Width           =   1560
         _ExtentX        =   2752
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         Enabled         =   0   'False
         MaxLength       =   20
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   3000
         TabIndex        =   14
         Top             =   1050
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   1
         Left            =   4935
         TabIndex        =   15
         Top             =   1050
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   2
         Left            =   3000
         TabIndex        =   16
         Top             =   1410
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   3
         Left            =   4935
         TabIndex        =   17
         Top             =   1410
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8850
         TabIndex        =   4
         Top             =   570
         Width           =   1335
      End
      Begin VB.Label Label113 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   330
         Index           =   1
         Left            =   4455
         TabIndex        =   21
         Top             =   1095
         Width           =   420
      End
      Begin VB.Label lblDocDate 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เอกสารลงทะเบียนคุม"
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   690
         TabIndex        =   20
         Top             =   1095
         Width           =   2190
      End
      Begin VB.Label Label113 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   330
         Index           =   0
         Left            =   4455
         TabIndex        =   19
         Top             =   1455
         Width           =   420
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ตรวจรับ"
         ForeColor       =   &H00000000&
         Height          =   210
         Left            =   690
         TabIndex        =   18
         Top             =   1455
         Width           =   2190
      End
      Begin VB.Label lblDocType 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทเอกสาร"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1560
         TabIndex        =   9
         Top             =   315
         Width           =   1320
      End
      Begin VB.Label lblDocNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่เอกสารลงทะเบียนคุม"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1035
         TabIndex        =   8
         Top             =   690
         Width           =   1845
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9075
      TabIndex        =   1
      Top             =   6375
      Width           =   1230
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   30
      TabIndex        =   0
      Top             =   6375
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4155
      Left            =   30
      TabIndex        =   2
      Top             =   2130
      Width           =   10275
      _ExtentX        =   18124
      _ExtentY        =   7329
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
      FormatStyle(1)  =   "frmACCS410_1.frx":0000
      FormatStyle(2)  =   "frmACCS410_1.frx":015C
      FormatStyle(3)  =   "frmACCS410_1.frx":020C
      FormatStyle(4)  =   "frmACCS410_1.frx":02C0
      FormatStyle(5)  =   "frmACCS410_1.frx":0398
      FormatStyle(6)  =   "frmACCS410_1.frx":0450
      FormatStyle(7)  =   "frmACCS410_1.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS410_1.frx":0550
   End
End
Attribute VB_Name = "frmACCS410_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS410_1"
Private Const SCREEN_ID = "ACCS410_1"
Private Const TITLE_NAME = "ค้นหาเอกสารลงทะเบียนคุมสินทรัพย์กลุ่มอาคารสถานที่"

Private Enum GCOL
   C_REG_DOC_ID = 0
   C_DOC_NO
   C_DOC_DATE
   C_RECEIVE_DATE
   C_BUILD_NO
   C_BUILD_USEFUL_LIFE
   C_PRICE
   C_DEPREC_VALUE
   C_REMARK
   C_BUILD_NAME
   C_BUILD_ID
   C_UNIT_SHORT_NAME
   C_UNIT_ID
   C_MONTH_CNT
   C_DEPREC_ACCR
   C_ASSET_NET_VALUE
   C_COUNT
End Enum

Private MainMode As Enum_ScrMode

Private strDocType As String

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private mSelected As Boolean
Private mBuildID As String
Private mBuildNo As String
Private mBuildName As String
Private mUsefullife As String
Private mPrice As String
Private mUnitID As String
Private mReceiveDate As String
Private mUnitShortName As String

Public Property Let P_REG_DOC_TYPE_L(P_REG_DOC_TYPE As String)
On Error GoTo ErrHandle
   
   If P_REG_DOC_TYPE = A4_DOC_TYPE_01 Then
      cboDocType.listindex = 0
   ElseIf P_REG_DOC_TYPE = A4_DOC_TYPE_02 Then
      cboDocType.listindex = 1
   ElseIf P_REG_DOC_TYPE = A4_DOC_TYPE_03 Then
      cboDocType.listindex = 2
   End If
   'cboDocType.Enabled = True
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_P_REG_DOC_TYPE")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Property Let P_REG_DOC_NO_L(P_REG_DOC_NO As String)
On Error GoTo ErrHandle

   txtDocNo.Text = P_REG_DOC_NO
   txtDocNo.Locked = False
   Call cmdSearch_Click
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_P_REG_DOC_TYPE")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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

Public Property Get P_BUILD_ID() As String
On Error GoTo ErrHandle
   P_BUILD_ID = mBuildID
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "P_BUILD_ID")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Property Get P_BUILD_NO() As String
On Error GoTo ErrHandle
   P_BUILD_NO = mBuildNo
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "P_BUILD_NO")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Property Get P_BUILD_NAME() As String
On Error GoTo ErrHandle
   P_BUILD_NAME = mBuildName
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "P_BUILD_NAME")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Property Get P_USEFUL_LIFE() As String
On Error GoTo ErrHandle
   P_USEFUL_LIFE = mUsefullife
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "P_USEFUL_LIFE")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Property Get P_PRICE() As String
On Error GoTo ErrHandle
   P_PRICE = mPrice
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "P_PRICE")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Property Get P_UNIT_ID() As String
On Error GoTo ErrHandle
   P_UNIT_ID = mUnitID
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "P_UNIT_ID")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Property Get P_RECEIVE_DATE() As String
On Error GoTo ErrHandle
   P_RECEIVE_DATE = mReceiveDate
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "P_RECEIVE_DATE")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Property

Public Property Get P_UNIT_SHORT_NAME() As String
On Error GoTo ErrHandle
   P_UNIT_SHORT_NAME = mUnitShortName
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "P_UNIT_SHORT_NAME")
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
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REG_ID", 1, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสารลงทะเบียนคุม", 15, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสารลงทะเบียนคุม", 15, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจรับ", 10, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขอาคาร", 10, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อายุการใช้งาน", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา", 10, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเสื่อมรายเดือน", 10, jgexAlignRight)
   
   m_TotalWidth = 75
      
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , True)
   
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
Dim sServiceName As String
Dim RowCount As Integer
Dim pData() As String
Dim cls As clsPipeData

Dim i As Integer

LoadData = False

Dim sDocNo As String
Dim sDocDateFr As String
Dim sDocDateTo As String
Dim sReceiveDateFr As String
Dim sReceiveDateTo As String

   mCArray.Clear
   mCGridEX.Rebind
   
   sServiceName = "A4_SrhRegBuildDoc"
   
   sDocNo = txtDocNo.Text
   
   If cboDocType.listindex = 0 Then strDocType = A4_DOC_TYPE_01
   If cboDocType.listindex = 1 Then strDocType = A4_DOC_TYPE_02
   If cboDocType.listindex = 2 Then strDocType = A4_DOC_TYPE_03
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE", strDocType) Then GoTo BEFORE_EXIT
   
   If Not sDocNo = "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "FROM_DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_DOC_DATE", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_RECEIVE_DATE", DateDMY2YMD(mskDate(2).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_RECEIVE_DATE", DateDMY2YMD(mskDate(3).Text)) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   Set cls = New clsPipeData
   ReDim pData(GCOL.C_COUNT) As String
   
   With cls
   
      Call .init(gSaSc, columnpipe, RowCount, GCOL.C_COUNT, rcode)
   
      Call .SetValue(GCOL.C_REG_DOC_ID, "REG_DOC_ID")
      Call .SetValue(GCOL.C_DOC_NO, "DOC_NO")
      Call .SetValue(GCOL.C_DOC_DATE, "DOC_DATE")
      Call .SetValue(GCOL.C_RECEIVE_DATE, "RECEIVE_DATE")
      Call .SetValue(GCOL.C_BUILD_ID, "BUILD_ID")
      Call .SetValue(GCOL.C_BUILD_NO, "BUILD_NO")
      Call .SetValue(GCOL.C_BUILD_NAME, "BUILD_NAME")
      Call .SetValue(GCOL.C_BUILD_USEFUL_LIFE, "BUILD_USEFUL_LIFE")
      Call .SetValue(GCOL.C_REMARK, "REMARK")
      Call .SetValue(GCOL.C_PRICE, "PRICE")
      Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(GCOL.C_DEPREC_VALUE, "DEPREC_VALUE")
      Call .SetValue(GCOL.C_MONTH_CNT, "MONTH_CNT")
      Call .SetValue(GCOL.C_DEPREC_ACCR, "DEPREC_ACCR")
      Call .SetValue(GCOL.C_ASSET_NET_VALUE, "ASSET_NET_VALUE")

      For i = 0 To RowCount - 1
         pData(GCOL.C_REG_DOC_ID) = .GetValue(GCOL.C_REG_DOC_ID)
         pData(GCOL.C_DOC_NO) = .GetValue(GCOL.C_DOC_NO)
         pData(GCOL.C_DOC_DATE) = ThaiDate(.GetValue(GCOL.C_DOC_DATE))
         pData(GCOL.C_RECEIVE_DATE) = ThaiDate(.GetValue(GCOL.C_RECEIVE_DATE))
         pData(GCOL.C_BUILD_ID) = .GetValue(GCOL.C_BUILD_ID)
         pData(GCOL.C_BUILD_NO) = .GetValue(GCOL.C_BUILD_NO)
         pData(GCOL.C_BUILD_USEFUL_LIFE) = .GetValue(GCOL.C_BUILD_USEFUL_LIFE)
         pData(GCOL.C_REMARK) = .GetValue(GCOL.C_REMARK)
         pData(GCOL.C_BUILD_NAME) = .GetValue(GCOL.C_BUILD_NAME)
         pData(GCOL.C_PRICE) = Format_Number(.GetValue(GCOL.C_PRICE))
         pData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
         pData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         pData(GCOL.C_DEPREC_VALUE) = Format_Number(.GetValue(GCOL.C_DEPREC_VALUE))
         pData(GCOL.C_MONTH_CNT) = .GetValue(GCOL.C_MONTH_CNT)
         pData(GCOL.C_DEPREC_ACCR) = Format_Number(.GetValue(GCOL.C_DEPREC_ACCR))
         pData(GCOL.C_ASSET_NET_VALUE) = Format_Number(.GetValue(GCOL.C_ASSET_NET_VALUE))
         
         mCArray.Add pData
      Next i
   
   End With
   
   Set cls = Nothing
   mCGridEX.Rebind
   
LoadData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function validateData() As Boolean
On Error GoTo ErrHandle
Dim enErrType As Enum_ErrorType
validateData = False

    If mskDate(1).Text = gConstMskDate Then mskDate(1).Text = mskDate(0).Text
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่เอกสารลงทะเบียนคุม" & "(จาก)", "วันที่เอกสารลงทะเบียนคุม" & "(ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(0).Enabled Then
               mskDate(0).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(1).Enabled Then
               mskDate(1).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
       If mskDate(3).Text = gConstMskDate Then mskDate(3).Text = mskDate(2).Text
   If Not AccValidate_Date_FromTo_Ex(mskDate(2), mskDate(3), "วันที่ตรวจรับ" & "(จาก)", "วันที่ตรวจรับ" & "(ถึง)", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(2).Enabled Then
               mskDate(2).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(3).Enabled Then
               mskDate(3).SetFocus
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
   
   cboDocType.AddItem A4_DOC_TYPE_01_DESC
   cboDocType.AddItem A4_DOC_TYPE_02_DESC
   cboDocType.AddItem A4_DOC_TYPE_03_DESC

   cboDocType.listindex = -1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataComboBox")
   Err.Raise gErrhandler.LastErrNo, "LoadDataComboBox", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim TabIndex As Integer

   Call SetCtrlProperty(cboDocType, TabIndex)
   Call SetSmartTextBoxProperty(txtDocNo, TabIndex, , , gMaxLengthDocNo)
   
   Call SetMskEdBoxProperty(mskDate(0), TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdCalen(0), TabIndex)
   Call SetMskEdBoxProperty(mskDate(1), TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdCalen(1), TabIndex)
   Call SetMskEdBoxProperty(mskDate(2), TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdCalen(2), TabIndex)
   Call SetMskEdBoxProperty(mskDate(3), TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdCalen(3), TabIndex)
   
   Call SetCtrlProperty(cmdSearch, TabIndex)
   Call SetCtrlProperty(cmdClear, TabIndex)
   
   Call SetCtrlProperty(grdData, TabIndex)
   
   Call SetCtrlProperty(cmdSelect, TabIndex)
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
   mCGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
On Error GoTo ErrHandle

Dim i As Integer

For i = 0 To 3
    mskDate(i).Text = gConstMskDate
Next

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   Err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case initial
         grdData.Enabled = False
         cmdSelect.Enabled = False
      Case Ready
         grdData.Enabled = True
         cmdSelect.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub cboDocType_Click()
On Error GoTo ErrHandle
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboDocType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearCondition
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################
'#                                                                #
'#                      CONTROL EVENT ZONE                        #
'#                                                                #
'##################################################################

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   If grdData.row = 0 Or mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT

   mSelected = True
   mBuildID = mCArray(grdData.row, GCOL.C_BUILD_ID)
   mBuildNo = mCArray(grdData.row, GCOL.C_BUILD_NO)
   mBuildName = mCArray(grdData.row, GCOL.C_BUILD_NAME)
   mUsefullife = mCArray(grdData.row, GCOL.C_BUILD_USEFUL_LIFE)
   mPrice = mCArray(grdData.row, GCOL.C_PRICE)
   mUnitID = mCArray(grdData.row, GCOL.C_UNIT_ID)
   mReceiveDate = mCArray(grdData.row, GCOL.C_RECEIVE_DATE)
   mUnitShortName = mCArray(grdData.row, GCOL.C_UNIT_SHORT_NAME)
   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdSelect_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   MainMode = initial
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

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   MainMode = initial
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
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   
   Call CenterForm(Me)
   Call InitForm_Style(Me, True, True, True)
   Call InitGrid
   Call InitCtrlProperty
   
   Call LoadDataComboBox
   MainMode = initial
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
   Set mCGridEX = Nothing
   
   Set frmACCS410_1 = Nothing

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
   mBuildID = mCArray(grdData.row, GCOL.C_BUILD_ID)
   mBuildNo = mCArray(grdData.row, GCOL.C_BUILD_NO)
   mBuildName = mCArray(grdData.row, GCOL.C_BUILD_NAME)
   mUsefullife = mCArray(grdData.row, GCOL.C_BUILD_USEFUL_LIFE)
   mPrice = mCArray(grdData.row, GCOL.C_PRICE)
   mUnitID = mCArray(grdData.row, GCOL.C_UNIT_ID)
   mReceiveDate = mCArray(grdData.row, GCOL.C_RECEIVE_DATE)
   mUnitShortName = mCArray(grdData.row, GCOL.C_UNIT_SHORT_NAME)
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

Private Sub cmdCalen_Click(Index As Integer)
On Error GoTo ErrHandle
   Call ClickCalendar(mskDate(Index))
   mLock.UnlockUI
   If mskDate(Index).Visible And mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

