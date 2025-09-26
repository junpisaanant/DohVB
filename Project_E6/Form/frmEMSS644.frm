VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS644 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหารหัสพัสดุ"
   ClientHeight    =   6825
   ClientLeft      =   1845
   ClientTop       =   3150
   ClientWidth     =   11055
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6825
   ScaleWidth      =   11055
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1815
      Left            =   60
      TabIndex        =   11
      Top             =   120
      Width           =   10950
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Left            =   4680
         Style           =   2  'Dropdown List
         TabIndex        =   19
         Top             =   1380
         Width           =   1755
      End
      Begin VB.CheckBox chkAll 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลือกทั้งหมด"
         Height          =   255
         Left            =   360
         TabIndex        =   18
         Top             =   1440
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   9405
         TabIndex        =   6
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   9405
         TabIndex        =   7
         Top             =   600
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtTypeNo 
         Height          =   315
         Left            =   1290
         TabIndex        =   0
         Top             =   255
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   2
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
      Begin EMS.SmartTextBox txtTypeName 
         Height          =   315
         Left            =   4680
         TabIndex        =   1
         Top             =   255
         Width           =   3975
         _ExtentX        =   7011
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtMakeNo 
         Height          =   315
         Left            =   1290
         TabIndex        =   2
         Top             =   615
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   4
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
      Begin EMS.SmartTextBox txtMakeName 
         Height          =   315
         Left            =   4680
         TabIndex        =   3
         Top             =   615
         Width           =   3975
         _ExtentX        =   7011
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtPartNo 
         Height          =   315
         Left            =   1290
         TabIndex        =   4
         Top             =   990
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   20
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
      Begin EMS.SmartTextBox txtPartName 
         Height          =   315
         Left            =   4680
         TabIndex        =   5
         Top             =   990
         Width           =   3975
         _ExtentX        =   7011
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ปรับปรุงสถานะเป็น"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   6
         Left            =   3240
         TabIndex        =   20
         Top             =   1410
         Width           =   1335
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   4
         Left            =   285
         TabIndex        =   17
         Top             =   1050
         Width           =   960
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   5
         Left            =   3960
         TabIndex        =   16
         Top             =   1050
         Width           =   615
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อยี่ห้อพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   3
         Left            =   3765
         TabIndex        =   15
         Top             =   675
         Width           =   810
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสยี่ห้อพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   345
         TabIndex        =   14
         Top             =   675
         Width           =   900
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อประเภทพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   3510
         TabIndex        =   13
         Top             =   315
         Width           =   1065
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสประเภทพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   90
         TabIndex        =   12
         Top             =   315
         Width           =   1155
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "ยืนยัน"
      Enabled         =   0   'False
      Height          =   375
      Left            =   60
      TabIndex        =   9
      Top             =   6345
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9705
      TabIndex        =   10
      Top             =   6345
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4215
      Left            =   60
      TabIndex        =   8
      Top             =   2040
      Width           =   10920
      _ExtentX        =   19262
      _ExtentY        =   7435
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS644.frx":0000
      FormatStyle(2)  =   "frmEMSS644.frx":015C
      FormatStyle(3)  =   "frmEMSS644.frx":020C
      FormatStyle(4)  =   "frmEMSS644.frx":02C0
      FormatStyle(5)  =   "frmEMSS644.frx":0398
      FormatStyle(6)  =   "frmEMSS644.frx":0450
      FormatStyle(7)  =   "frmEMSS644.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS644.frx":0550
   End
End
Attribute VB_Name = "frmEMSS644"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS644"
Private Const TITLE_NAME = "ปรับปรุงสถานะรหัสพัสดุ"
Private Const SCREEN_ID = "EMSS644"
Private Const CONST_COL_COUNT = 27
Private Const CONST_CHK_STATUS = 0
Private Const CONST_STATUS_DESC = 1
Private Const CONST_MAKE_CODE = 2
Private Const CONST_MAKE_NAME = 3
Private Const CONST_PART_CODE = 4
Private Const CONST_PART_NAME = 5
Private Const CONST_PART_TYPE_ID = 6
Private Const CONST_PART_TYPE_CODE = 7
Private Const CONST_PART_TYPE_NAME = 8
Private Const CONST_UNIT_ID = 9
Private Const CONST_UNIT_CODE = 10
Private Const CONST_UNIT_SHORT_NAME = 11
Private Const CONST_PART_SIZE = 12
Private Const CONST_PART_MODEL = 13
Private Const CONST_REMARK = 14
Private Const CONST_CREATE_ORG_ID = 15
Private Const CONST_CREATE_ORG_CODE = 16
Private Const CONST_CREATE_ORG_NAME = 17
Private Const CONST_CREATE_USER = 18
Private Const CONST_CREATE_DATE = 19
Private Const CONST_UPDATE_USER = 20
Private Const CONST_UPDATE_DATE = 21
Private Const CONST_PART_ID = 22
Private Const CONST_MAKE_ID = 23
Private Const CONST_OK = 24
Private Const CONST_CHK_CHANGE = 25
Private Const CONST_STATUS = 26




Private Const STATUS_DESC_Y = "ใช้งาน"
Private Const STATUS_DESC_N = "ยกเลิก"
Private Const STATUS_DESC_P = "ไม่สามารถรับเพิ่ม"
'Private Const STATUS_DESC_W = "รออนุมัติ"

Private Const STATUS_Y = "Y"
Private Const STATUS_N = "N"
Private Const STATUS_P = "P"
'Private Const STATUS_W = "W"

Private mSTATUS As String
Private mCArray As CgrdArray
Private mCGridEx As CGridEX





Private Sub chkAll_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle
   Dim i As Long
   Dim tmpIndex As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

   tmpIndex = grdData.row
   
   For i = 1 To mCArray.ItemCount
      mCArray(i, CONST_CHK_STATUS) = chkAll.value
   Next i
   mCGridEx.Rebind

   grdData.row = tmpIndex
   
   Call isGridChkAll
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkAll_MouseUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'#################################################################################################
'##########  InterFace  ##########  InterFace  ##########  InterFace  ###########  InterFace  ####
'#################################################################################################
'-------------------------------------------------------------------------------------------------
'                                           Command_Button_Event
'-------------------------------------------------------------------------------------------------
Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   
   Call ClearField
   Call SetLocalMode(True)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not doUpdate Then GoTo BEFORE_EXIT
  
   If Not MySearchClick Then
      Call SetLocalMode(True)
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function doUpdate() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   Dim i As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long

   doUpdate = False
   
   strServiceName = "E6_UpdPartStatus"
   
   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSaSc, lngSin, "ORG_CENTER", gUser.Org_Center) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.Org_ID) Then
      GoTo BEFORE_EXIT:
   End If
   
   lngRowCount = 0
   For i = 1 To mCArray.ItemCount
      If mCArray(i, CONST_CHK_STATUS) = "1" Or mCArray(i, CONST_CHK_STATUS) = "-1" Then
         If Not SASDAddVar_Array(gSaSc, lngSin, "PART_ID", mCArray(i, CONST_PART_ID), lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, lngSin, "PART_CODE", mCArray(i, CONST_PART_CODE), lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, lngSin, "PART_NAME", mCArray(i, CONST_PART_NAME), lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, lngSin, "MAKE_NAME", mCArray(i, CONST_MAKE_NAME), lngRowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, lngSin, "STATUS", EncodeStatus(cboStatus.listindex), lngRowCount) Then GoTo BEFORE_EXIT
         lngRowCount = lngRowCount + 1
      End If
   Next i
   
   If Not SASDAddVar(gSaSc, lngSin, "ROW_COUNT", Trim$(str(lngRowCount))) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Update(gSaSc, lngSout, , , , True) Then
      GoTo BEFORE_EXIT
   End If
   
   doUpdate = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "doUpdate")
   Err.Raise gErrhandler.LastErrNo, "doUpdate", gErrhandler.LastErrMsg
End Function
Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Unload Me
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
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
   Screen.MousePointer = vbHourglass
 
   If Not ValidateData Then GoTo BEFORE_EXIT
     
   If MySearchClick Then
      If grdData.enabled Then
         If grdData.ItemCount > 0 Then
            mLock.UnlockUI
            grdData.SetFocus
            grdData.row = 1
         End If
      End If
      
      cmdChoose.enabled = True
   Else
      If cmdChoose.enabled Then cmdChoose.enabled = False
      Call SetLocalMode(True)
      GoTo BEFORE_EXIT
   End If
   
   Call SetLocalMode(False)
   
   Call isGridChkAll
   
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

'-------------------------------------------------------------------------------------------------
'                                           Form_Event
'-------------------------------------------------------------------------------------------------
Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   
   cboStatus.Clear
   cboStatus.AddItem STATUS_DESC_Y
   cboStatus.AddItem STATUS_DESC_N
   cboStatus.AddItem STATUS_DESC_P
   cboStatus.listindex = 0
   
   Screen.MousePointer = vbDefault
   cmdChoose.enabled = False
   cmdChoose.tag = "CONFIRM"
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set mLock = Nothing
   Set frmEMSS642 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################################################
'#####  Process Function  #####  Process Function  #####  Process Function  #####  Process Function
'##################################################################################################
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         If obj.Text <> gConstMskDate Then
            obj.Text = gConstMskDate
         End If
      ElseIf TypeOf obj Is ComboBox Then
         obj.listindex = 0
      End If
   Next

   cmdChoose.enabled = False
   
   mLock.UnlockUI
   txtTypeNo.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim i As Long
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter) 'CHKBOX
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 3, jgexAlignCenter) 'MAKE_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อ", 5, jgexAlignLeft) 'MAKE_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 7, jgexAlignLeft) 'PART_CODE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 8, jgexAlignLeft) 'PART_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทพัสดุ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False) 'PART_TYPE_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อย่อหน่วยนับ", 4, jgexAlignLeft) 'UNIT_SHORT_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขนาดพัสดุ", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่น", 5, jgexAlignLeft) 'PART_MODEL
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False) 'CREATE_ORG_NAME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
  
'   m_TotalWidth = 92
   
   
   m_TotalWidth = 25

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   
'   grdData.Columns(CONST_STATUS + 1).HasValueList = True
'   grdData.Columns(CONST_STATUS + 1).ValueList.Add STATUS_Y, STATUS_DESC_Y
'   grdData.Columns(CONST_STATUS + 1).ValueList.Add STATUS_N, STATUS_DESC_N
'   grdData.Columns(CONST_STATUS + 1).ValueList.Add STATUS_P, STATUS_DESC_P
'   grdData.Columns(CONST_STATUS + 1).ValueList.Add STATUS_W, STATUS_DESC_W
   
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind
   
   grdData.AllowEdit = True
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False

   If (Trim$(txtTypeNo.Text) = "" And Trim$(txtTypeName.Text) = "" And _
       Trim$(txtMakeNo.Text) = "" And Trim$(txtMakeName.Text) = "" And _
       Trim$(txtPartNo.Text) = "" And Trim$(txtPartName.Text) = "") Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtTypeNo.SetFocus
      GoTo BEFORE_EXIT
   End If


   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function MySearchClick() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim cls As clsPipeData
   Dim pData() As String
   
   Dim i As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long

   MySearchClick = False
   
   strServiceName = "E6_LstPartForUpdStatus"
   
   mCArray.Clear
   mCGridEx.Rebind
   
   Call isGridChkAll
   
   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSaSc, lngSin, "CHANGE_TO_STATUS", EncodeStatus(cboStatus.listindex)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PART_TYPE_CODE", txtTypeNo.Text) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PART_TYPE_NAME", txtTypeName.Text) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSaSc, lngSin, "MAKE_CODE", txtMakeNo.Text) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSaSc, lngSin, "MAKE_NAME", txtMakeName.Text) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PART_CODE", txtPartNo.Text) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PART_NAME", txtPartName.Text) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSaSc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   Set cls = New clsPipeData
   ReDim pData(CONST_COL_COUNT) As String
   
   lngRowCount = CLng(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   
   With cls
      If Not .init(gSaSc, Enum_PipeType.ColumnPipe, lngRowCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_STATUS, "STATUS")
      Call .SetValue(CONST_PART_ID, "PART_ID")
      Call .SetValue(CONST_MAKE_CODE, "MAKE_CODE")
      Call .SetValue(CONST_MAKE_NAME, "MAKE_NAME")
      Call .SetValue(CONST_PART_CODE, "PART_CODE")
      Call .SetValue(CONST_PART_NAME, "PART_NAME")
      Call .SetValue(CONST_PART_TYPE_CODE, "PART_TYPE_CODE")
      Call .SetValue(CONST_UNIT_SHORT_NAME, "UNIT_NAME")
      Call .SetValue(CONST_PART_SIZE, "PART_SIZE")
      Call .SetValue(CONST_PART_MODEL, "PART_MODEL")
      
      For i = 1 To lngRowCount
         pData(CONST_STATUS) = .GetValue(CONST_STATUS)
         pData(CONST_STATUS_DESC) = DecodeStatus(pData(CONST_STATUS))
         pData(CONST_PART_ID) = .GetValue(CONST_PART_ID)
         pData(CONST_MAKE_CODE) = .GetValue(CONST_MAKE_CODE)
         pData(CONST_MAKE_NAME) = .GetValue(CONST_MAKE_NAME)
         pData(CONST_PART_CODE) = .GetValue(CONST_PART_CODE)
         pData(CONST_PART_NAME) = .GetValue(CONST_PART_NAME)
         pData(CONST_PART_TYPE_CODE) = .GetValue(CONST_PART_TYPE_CODE)
         pData(CONST_UNIT_SHORT_NAME) = .GetValue(CONST_UNIT_SHORT_NAME)
         pData(CONST_PART_SIZE) = .GetValue(CONST_PART_SIZE)
         pData(CONST_PART_MODEL) = .GetValue(CONST_PART_MODEL)
         
         mCArray.Add (pData)
      Next i
      
      mCGridEx.Rebind
      
   End With
   
   MySearchClick = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "MySearchClick")
   Err.Raise gErrhandler.LastErrNo, "MySearchClick", gErrhandler.LastErrMsg
End Function

Private Sub GridRebind(Item As Long)
On Error GoTo ErrHandle

   grdData.ItemCount = Item
   grdData.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridRebind")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_Click()
On Error GoTo ErrHandle
   Dim row As Integer
   Dim COL As Integer
   Dim i As Integer
   row = grdData.row
   COL = grdData.COL
   
   If COL <> 1 Then GoTo BEFORE_EXIT
    
   mCArray(grdData.row, CONST_CHK_STATUS) = grdData.value(CONST_CHK_STATUS + 1)
   
   Call isGridChkAll
   
BEFORE_EXIT:
  ' grdData.row = row
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub isGridChkAll()
On Error GoTo ErrHandle

   Dim i As Integer
   Dim blnUnCheckAtLeastOne As Boolean
   Dim blnCheckAtLeastOne As Boolean
   
   If grdData.Rowcount <= 0 Then
      chkAll.value = 0
      cmdChoose.enabled = False
      GoTo BEFORE_EXIT
   End If
  
   For i = 1 To mCArray.ItemCount
      If mCArray(i, CONST_CHK_STATUS) = "0" Or mCArray(i, CONST_CHK_STATUS) = "" Then
         blnUnCheckAtLeastOne = True
      Else
         blnCheckAtLeastOne = True
      End If
   Next i
   
   If blnUnCheckAtLeastOne Then
      chkAll.value = 0
   Else
      chkAll.value = 1
   End If
   
   If blnCheckAtLeastOne Then
      cmdChoose.enabled = True
   Else
      cmdChoose.enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "isGridChkAll")
   Err.Raise gErrhandler.LastErrNo, "isGridChkAll", gErrhandler.LastErrMsg
End Sub

Private Sub txtMakeName_Change()
On Error GoTo ErrHandle
   mCArray.Clear
   mCGridEx.Rebind
   chkAll.value = 0
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeName_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtMakeName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeNo_Change()
On Error GoTo ErrHandle
   mCArray.Clear
   mCGridEx.Rebind
   chkAll.value = 0
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeNo_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtMakeNo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub txtPartName_Change()
On Error GoTo ErrHandle
   mCArray.Clear
   mCGridEx.Rebind
   chkAll.value = 0
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartName_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtPartName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartNo_Change()
On Error GoTo ErrHandle
   mCArray.Clear
   mCGridEx.Rebind
   chkAll.value = 0
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartNo_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtPartNo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeName_Change()
On Error GoTo ErrHandle
   mCArray.Clear
   mCGridEx.Rebind
   chkAll.value = 0
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeName_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtTypeName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeNo_Change()
On Error GoTo ErrHandle
   mCArray.Clear
   mCGridEx.Rebind
   chkAll.value = 0
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeNo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeNo_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtTypeNo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function EncodeStatus(Index As Integer) As String
On Error GoTo ErrHandle
     
   Select Case Index
      Case 0
         EncodeStatus = STATUS_Y
      Case 1
         EncodeStatus = STATUS_N
      Case 2
         EncodeStatus = STATUS_P
   End Select
     
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeStatus")
   Err.Raise gErrhandler.LastErrNo, "EncodeStatus", gErrhandler.LastErrMsg
End Function

Private Function DecodeStatus(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case STATUS_Y
         DecodeStatus = STATUS_DESC_Y
      Case STATUS_N
         DecodeStatus = STATUS_DESC_N
      Case STATUS_P
         DecodeStatus = STATUS_DESC_P
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeStatus")
   Err.Raise gErrhandler.LastErrNo, "DecodeStatus", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode(ByVal enableOption As Boolean)
On Error GoTo ErrHandle
   
   txtTypeNo.enabled = enableOption
   txtTypeName.enabled = enableOption
   txtMakeNo.enabled = enableOption
   txtMakeName.enabled = enableOption
   txtPartNo.enabled = enableOption
   txtPartName.enabled = enableOption
   cboStatus.enabled = enableOption
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub
