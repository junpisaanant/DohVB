VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSSD05 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7515
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11940
   LinkTopic       =   "Form1"
   ScaleHeight     =   7515
   ScaleWidth      =   11940
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6630
      Left            =   30
      TabIndex        =   11
      Top             =   0
      Width           =   11550
      Begin VB.Frame fraMaster 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   0  'None
         Height          =   5730
         Left            =   135
         TabIndex        =   13
         Top             =   855
         Width           =   11310
         Begin VB.CheckBox chkSelectAll 
            Caption         =   "เลือกทั้งหมด"
            Height          =   225
            Left            =   120
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   60
            Width           =   225
         End
         Begin VB.Frame fraData 
            Appearance      =   0  'Flat
            BackColor       =   &H00C0E0FF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   1065
            Left            =   120
            TabIndex        =   14
            Top             =   4500
            Width           =   11040
            Begin VB.CommandButton cmdFindOrg 
               Caption         =   "..."
               Height          =   315
               Left            =   7845
               TabIndex        =   20
               TabStop         =   0   'False
               Top             =   225
               Width           =   375
            End
            Begin VB.OptionButton optDisposal 
               BackColor       =   &H00C0E0FF&
               Caption         =   "จำหน่าย"
               Height          =   285
               Index           =   0
               Left            =   150
               TabIndex        =   4
               Top             =   240
               Value           =   -1  'True
               Width           =   1050
            End
            Begin VB.OptionButton optDisposal 
               BackColor       =   &H00C0E0FF&
               Caption         =   "ยังไม่จำหน่าย"
               Height          =   285
               Index           =   1
               Left            =   150
               TabIndex        =   6
               Top             =   630
               Width           =   1290
            End
            Begin VB.ComboBox cboDisposalType 
               Height          =   315
               Left            =   2250
               TabIndex        =   5
               Text            =   "cboDisposalType"
               Top             =   225
               Width           =   2745
            End
            Begin VB.CommandButton cmdSaveDetail 
               Caption         =   "บันทึก"
               Height          =   360
               Left            =   9840
               TabIndex        =   8
               Top             =   625
               Width           =   1140
            End
            Begin EMS.SmartTextBox txtRemark 
               Height          =   315
               Left            =   2250
               TabIndex        =   7
               Top             =   630
               Width           =   5430
               _ExtentX        =   9578
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   40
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
            Begin EMS.SmartTextBox txtDescOrg 
               Height          =   315
               Left            =   8280
               TabIndex        =   21
               Top             =   225
               Width           =   2685
               _ExtentX        =   4736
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
            Begin MSMask.MaskEdBox mskOrg 
               Height          =   315
               Left            =   7170
               TabIndex        =   22
               Top             =   240
               Width           =   660
               _ExtentX        =   1164
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   6
               Mask            =   "###-##"
               PromptChar      =   "_"
            End
            Begin VB.Label lblOrg 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00C0FFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ศูนย์เครื่องจักรกลที่จำหน่าย"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   5100
               TabIndex        =   23
               Top             =   255
               Width           =   1980
            End
            Begin VB.Label lblDisposalType 
               BackStyle       =   0  'Transparent
               Caption         =   "โดยวิธี "
               ForeColor       =   &H00FF0000&
               Height          =   240
               Left            =   1710
               TabIndex        =   16
               Top             =   255
               Width           =   465
            End
            Begin VB.Label lblRemark 
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเหตุ"
               Height          =   240
               Left            =   1470
               TabIndex        =   15
               Top             =   660
               Width           =   660
            End
         End
         Begin GridEX20.GridEX grdData 
            Height          =   4185
            Left            =   120
            TabIndex        =   19
            Top             =   330
            Width           =   11040
            _ExtentX        =   19473
            _ExtentY        =   7382
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   3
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
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSSD05.frx":0000
            FormatStyle(2)  =   "frmEMSSD05.frx":015C
            FormatStyle(3)  =   "frmEMSSD05.frx":020C
            FormatStyle(4)  =   "frmEMSSD05.frx":02C0
            FormatStyle(5)  =   "frmEMSSD05.frx":0398
            FormatStyle(6)  =   "frmEMSSD05.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmEMSSD05.frx":0530
         End
         Begin VB.Label lblSelect 
            AutoSize        =   -1  'True
            BackColor       =   &H00C0E0FF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลือกทั้งหมด "
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   420
            MouseIcon       =   "frmEMSSD05.frx":0708
            MousePointer    =   99  'Custom
            TabIndex        =   17
            Top             =   60
            Width           =   900
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   645
         Left            =   180
         TabIndex        =   12
         Top             =   180
         Width           =   11310
         Begin VB.CommandButton cmdLoadData 
            Caption         =   "แสดงข้อมูล"
            Height          =   375
            Left            =   9870
            TabIndex        =   2
            Top             =   120
            Width           =   1335
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   6795
            TabIndex        =   1
            Top             =   180
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   5010
            TabIndex        =   0
            Top             =   180
            Width           =   1740
            _ExtentX        =   3069
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   40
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
         Begin VB.Label lblJN 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "อ้างอิงถึงเลขที่ จน.5"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   3600
            TabIndex        =   18
            Top             =   240
            Width           =   1335
         End
      End
   End
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   30
      TabIndex        =   10
      Top             =   6600
      Width           =   11550
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10110
         TabIndex        =   9
         Top             =   45
         Width           =   1335
      End
   End
End
Attribute VB_Name = "frmEMSSD05"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSD05"
Private Const SCREEN_ID_OFFICE = "EMSSD05"
Private Const SCREEN_ID_SURVEY = "EMSSD19"
Private Const TITLE_NAME = "บันทึกวิธีจำหน่าย"

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private Enum DTCOL ' Disposal Type Column
   C_ID = 0
   C_NAME
   C_STATUS
   C_COUNT
End Enum

Private Enum GCOL
   ' ------ Grid Columns
   C_CHECKBOX = 0
   C_ORDER_NO

   'Display Data ------------------------

   C_OFF_EQ_MAKE_NAME
   C_ASSET_OFF_EQ_NAME
   C_OFF_EQ_NO

   C_FLAG_CONFIRM_DISPOSAL_DISP
   C_DISPOSAL_METHOD_NAME

   C_UNIT_PRICE
   C_QUANTITY
   C_BUY_PRICE
   C_CURRENT_PRICE
   C_LAST_SALES_PRICE

   C_CONFIRM_DISPOSAL_REMARK

   C_CONFRIM_DISPOSAL_USER
   C_CONFIRM_DISPOSAL_DATETIME

   C_DISPOSAL_METHOD_ID
   C_FLAG_CAN_EDIT
   C_DISPOSAL_ORG_ID

   'Hidden Data ----------------------
   C_JN5_D_ID

   C_OFF_EQ_TYPE_ID
   C_OFF_EQ_TYPE_CODE
   C_OFF_EQ_TYPE_NAME

   C_ASSET_OFF_EQ_ID
   C_ASSET_OFF_EQ_CODE

   C_OFF_EQ_ID
   C_OFF_EQ_PROPERTY
   C_OFF_EQ_MODEL
   C_OFF_EQ_SERIAL_NO

   C_UNIT_ID
   C_UNIT_CODE
   C_UNIT_SHORT_NAME

   C_OFF_EQ_MAKE_ID
   C_OFF_EQ_MAKE_CODE

   C_FLAG_DISPOSAL

   C_OPINION_REMARK

   C_FLAG_APPROVE_D
   C_FLAG_CONFIRM_DISPOSAL
   C_DISPOSAL_METHOD_CODE

   C_ORG_CODE
   C_ORG_NAME

   C_COUNT
End Enum

Private Enum DISPOSAL_TYPE
   C_OK = 0
   C_CANCEL
End Enum

Private Const CAN_EDIT_Y = "Y"
Private Const CAN_EDIT_N = "N"

Private Type TypeDisPosal
   DISPOSAL_METHOD_ID As String
   DISPOSAL_METHOD_NAME As String
End Type
Private mArDisPosal() As TypeDisPosal

Private iMode As Enum_ScrMode
Private mJN5_ID As String
Private mJN5_DocNo As String
Private mJN5_OrgId As String

Public Event UnloadForm()

Private mObjectCode As String
Private mProductType As String

Public Property Let ObjectCode(pValue As String)
   mObjectCode = pValue
End Property

Public Property Let ProductType(pValue As String)
   mProductType = pValue
End Property

Private Sub ClearGrid()
   On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearScreen(bClearID As Boolean, Optional bClearDocNo As Boolean = False)
On Error GoTo ErrHandle

   If bClearID Then
      mJN5_ID = ""
   End If

   If bClearDocNo Then
      txtDocNo.Text = ""
   End If

   mJN5_OrgId = ""
   mJN5_DocNo = ""

   chkSelectAll.value = vbUnchecked

   optDisposal(0).value = vbChecked
   optDisposal(1).value = vbUnchecked

   cboDisposalType.Text = ""
   cboDisposalType.listindex = -1
   txtREMARK.Text = ""

   mskOrg.Text = gConstOrgAddressFormat
   txtDescOrg.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearScreen")
   Err.Raise gErrhandler.LastErrNo, "ClearScreen", gErrhandler.LastErrMsg
End Sub

Private Function ControlPermission() As Boolean
   On Error GoTo ErrHandle

   Me.tag = mObjectCode

   cmdLoadData.tag = gE8_CMD_SERACH  ' ค้นหา
   cmdFind.tag = gE8_CMD_SERACH ' lookup ค้นหา
   cmdSaveDetail.tag = gE8_CMD_EDIT   ' บันทึก

   Call SetTagPermission(Me, mObjectCode, True)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function

Private Sub DoExit()
   On Error GoTo ErrHandle

   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not frmEMSSD05 Is Nothing Then Set frmEMSSD05 = Nothing

   RaiseEvent UnloadForm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub DoSelectAll(ByVal mCase As Integer)
   On Error GoTo ErrHandle

   Dim i As Long
   For i = 1 To mCArray.ItemCount
      If Trim(mCArray.data(i, GCOL.C_FLAG_CAN_EDIT)) = "Y" Then
         mCArray.data(i, GCOL.C_CHECKBOX) = mCase
      End If
   Next

   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoSelectAll")
   Err.Raise gErrhandler.LastErrNo, "DoSelectAll", gErrhandler.LastErrMsg
End Sub

Private Sub FillData()
   On Error GoTo ErrHandle
   Dim sFlag As String
   Dim sMethod_ID As String
   Dim sReMark As String
   Dim Index As Integer
   Dim iRow As Long
   Dim sTemp As String

   iRow = grdData.RowIndex(grdData.Row)
   cboDisposalType.listindex = -1

   If mCArray.ItemCount = 0 Then
      txtREMARK.Text = ""
      cmdSaveDetail.enabled = False
      GoTo BEFORE_EXIT
   End If

   sFlag = Trim$(mCArray(iRow, GCOL.C_FLAG_CONFIRM_DISPOSAL))
   If sFlag = FLAG_Y Then
      optDisposal(DISPOSAL_TYPE.C_OK).value = True
      Call onOptDisposal_Click(DISPOSAL_TYPE.C_OK)
   Else
      optDisposal(DISPOSAL_TYPE.C_CANCEL).value = True
      Call onOptDisposal_Click(DISPOSAL_TYPE.C_CANCEL)
   End If

   sMethod_ID = Trim$(mCArray(iRow, GCOL.C_DISPOSAL_METHOD_ID))

   cboDisposalType.Text = Trim$(mCArray(iRow, GCOL.C_DISPOSAL_METHOD_NAME))

   txtREMARK.Text = Trim$(mCArray(iRow, GCOL.C_CONFIRM_DISPOSAL_REMARK))
   cmdSaveDetail.enabled = cBoolTag(cmdSaveDetail.tag)

   mskOrg.tag = Trim$(mCArray(iRow, GCOL.C_DISPOSAL_ORG_ID))
   If mskOrg.tag <> "" Then
      mskOrg.Text = Trim$(mCArray(iRow, GCOL.C_ORG_CODE))
      txtDescOrg.Text = Trim$(mCArray(iRow, GCOL.C_ORG_NAME))
   Else
      mskOrg.Text = gConstOrgAddressFormat
      txtDescOrg.Text = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
   On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "เลือก", 7, jgexAlignCenter) ' C_CHECKBOX
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 7, jgexAlignCenter) 'C_ORDER_NO

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 5, jgexAlignLeft) 'C_OFF_EQ_MAKE_NAME

   If mProductType = PRODUCT_TYPE_OFFICE Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์สำนักงาน", 10, jgexAlignLeft) 'C_ASSET_OFF_EQ_NAME
   Else
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์สำรวจ", 10, jgexAlignLeft) 'C_ASSET_SURVEY_NAME
   End If

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 8, jgexAlignCenter) 'C_OFF_EQ_NO

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 15, jgexAlignCenter) 'C_FLAG_CONFIRM_DISPOSAL_DISP
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "โดยวิธี", 20, jgexAlignLeft) 'C_DISPOSAL_METHOD_NAME

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อหน่าย", 15, jgexAlignRight) 'C_UNIT_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 15, jgexAlignRight) 'C_QUATITY
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาซื้อ", 15, jgexAlignRight) 'C_BUY_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาปัจจุบัน", 15, jgexAlignRight) 'C_CURRENT_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาขายทอดตลาดครั้งสุดท้าย", 25, jgexAlignRight) 'C_LAST_SALES_PRICE

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุการจำหน่าย/ยังไม่จำหน่าย", 30, jgexAlignLeft) 'C_CONFIRM_DISPOSAL_REMARK

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ที่บันทึกวิธีจำหน่าย ", 20, jgexAlignLeft) 'C_CONFIRM_DISPOSAL_DATETIME
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึกวิธีจำหน่าย", 20, jgexAlignCenter) 'C_CONFRIM_DISPOSAL_USER

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "C_DISPOSAL_METHOD_ID", 0, jgexAlignCenter) 'C_DISPOSAL_METHOD_ID
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "C_FLAG_CAN_EDIT", 0, jgexAlignCenter) 'C_FLAG_CAN_EDIT
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "C_DISPOSAL_ORG_ID ", 0, jgexAlignCenter) 'C_DISPOSAL_ORG_ID

   m_TotalWidth = 105

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   grdData.AllowEdit = True
   mCGridEx.AllowColEdit(GCOL.C_CHECKBOX + 1) = True
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True


   With grdData.Columns
      .Item(1).Width = 735
      .Item(2).Width = 615
      .Item(3).Width = 1605
      .Item(4).Width = 3075
      .Item(5).Width = 1725
      .Item(6).Width = 1560
      .Item(7).Width = 2085
      .Item(8).Width = 1560
      .Item(9).Width = 840
      .Item(10).Width = 1560
      .Item(11).Width = 1560
      .Item(12).Width = 2175
      .Item(13).Width = 2670
      .Item(14).Width = 2085
      .Item(15).Width = 2085
      .Item(16).Width = 0
      .Item(17).Width = 0
      .Item(18).Width = 0
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitUI()
On Error GoTo ErrHandle

   fraMaster.BackColor = COLOR_TAB_PANEL
   fraData.BackColor = COLOR_TAB_PANEL
   lblSelect.BackColor = COLOR_TAB_PANEL

   chkSelectAll.BackColor = COLOR_TAB_PANEL

   optDisposal(DISPOSAL_TYPE.C_OK).BackColor = COLOR_TAB_PANEL
   optDisposal(DISPOSAL_TYPE.C_CANCEL).BackColor = COLOR_TAB_PANEL

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitUI")
   Err.Raise gErrhandler.LastErrNo, "InitUI", gErrhandler.LastErrMsg
End Sub

Private Function IsSelectedAll() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim lngCount As Long
Dim COL As Variant

   IsSelectedAll = False

   lngCount = 0
   For Each COL In mCArray.ColumnData(GCOL.C_CHECKBOX)
      If COL = CStr(CHECK_TRUE) Then
         lngCount = lngCount + 1
      End If
   Next COL

   IsSelectedAll = IIf(lngCount = mCArray.ItemCount, True, False)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "IsSelectedAll")
   Err.Raise gErrhandler.LastErrNo, "IsSelectedAll", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRowCount As Long, i As Long
   Dim mServiceName As String

   Dim pData() As String
   Dim cls As clsPipeData

   '---- Temp Variable
   Dim pUnitPrice As String
   Dim pQuantity As String

   LoadData = False
   mCArray.Clear

   mServiceName = "E13_GetConfDispMethod"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PRODUCT_TYPE", mProductType) Then GoTo BEFORE_EXIT

   If mJN5_ID <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "JN5_ID", mJN5_ID) Then GoTo BEFORE_EXIT
   ElseIf mJN5_DocNo <> "" Then
      If Not SASDAddVar(gSaSc, lngSin, "DOC_NO", mJN5_DocNo) Then GoTo BEFORE_EXIT
   Else
      Call MsgBox("Coding << BUG >> mJN5_ID && mJN5_DocNo are gone", vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   ' ทำไว้เพราะ Service ส่งข้อความ PUT_THAI_MSG เป็นข้อความเต็ม
   ' ทำให้ข้อความไม่สามารถมา CONCAT กับข้อความในฟังก์ชัน SASDShow_Return_Get ได้
   ' เลยเอาไว้แสดงข้อความ "ไม่พบข้อมูล" อย่างเดียว
   If SASDGetValue(gSaSc, lngSout, "RET_CODE") = RET_DATA_NOT_FOUND Then
      If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   Else
      If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   End If

   mJN5_ID = SASDGetValue(gSaSc, lngSout, "JN5_ID")
   mJN5_DocNo = SASDGetValue(gSaSc, lngSout, "DOC_NO")
   mJN5_OrgId = SASDGetValue(gSaSc, lngSout, "ORG_ID")

   txtDocNo.Text = mJN5_DocNo

   lngRowCount = val(SASDGetValue(gSaSc, lngSout, ROW_COUNT))
   If lngRowCount = 0 Then GoTo BEFORE_EXIT

   ReDim pData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   With cls

      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then GoTo BEFORE_EXIT

      Call .SetValue(GCOL.C_JN5_D_ID, "JN5_D_ID")

      Select Case mProductType
         Case PRODUCT_TYPE_OFFICE
            Call .SetValue(GCOL.C_OFF_EQ_TYPE_ID, "OFF_EQ_TYPE_ID")
            Call .SetValue(GCOL.C_OFF_EQ_TYPE_CODE, "OFF_EQ_TYPE_CODE")
            Call .SetValue(GCOL.C_OFF_EQ_TYPE_NAME, "OFF_EQ_TYPE_NAME")
            Call .SetValue(GCOL.C_ASSET_OFF_EQ_ID, "ASSET_OFF_EQ_ID")
            Call .SetValue(GCOL.C_ASSET_OFF_EQ_CODE, "ASSET_OFF_EQ_CODE")
            Call .SetValue(GCOL.C_ASSET_OFF_EQ_NAME, "ASSET_OFF_EQ_NAME")
            Call .SetValue(GCOL.C_OFF_EQ_ID, "OFF_EQ_ID")
            Call .SetValue(GCOL.C_OFF_EQ_NO, "OFF_EQ_NO")
            Call .SetValue(GCOL.C_OFF_EQ_PROPERTY, "OFF_EQ_PROPERTY")
            Call .SetValue(GCOL.C_OFF_EQ_MODEL, "OFF_EQ_MODEL")
            Call .SetValue(GCOL.C_OFF_EQ_SERIAL_NO, "OFF_EQ_SERIAL_NO")
            Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
            Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
            Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
            Call .SetValue(GCOL.C_OFF_EQ_MAKE_ID, "OFF_EQ_MAKE_ID")
            Call .SetValue(GCOL.C_OFF_EQ_MAKE_CODE, "OFF_EQ_MAKE_CODE")
            Call .SetValue(GCOL.C_OFF_EQ_MAKE_NAME, "OFF_EQ_MAKE_NAME")

         Case PRODUCT_TYPE_SURVEY
            Call .SetValue(GCOL.C_OFF_EQ_TYPE_ID, "SURVEY_TYPE_ID")
            Call .SetValue(GCOL.C_OFF_EQ_TYPE_CODE, "SURVEY_TYPE_CODE")
            Call .SetValue(GCOL.C_OFF_EQ_TYPE_NAME, "SURVEY_TYPE_NAME")
            Call .SetValue(GCOL.C_ASSET_OFF_EQ_ID, "ASSET_SURVEY_ID")
            Call .SetValue(GCOL.C_ASSET_OFF_EQ_CODE, "ASSET_SURVEY_CODE")
            Call .SetValue(GCOL.C_ASSET_OFF_EQ_NAME, "ASSET_SURVEY_NAME")
            Call .SetValue(GCOL.C_OFF_EQ_ID, "SURVEY_ID")
            Call .SetValue(GCOL.C_OFF_EQ_NO, "SURVEY_NO")
            Call .SetValue(GCOL.C_OFF_EQ_PROPERTY, "PROPERTY_DESC")
            Call .SetValue(GCOL.C_OFF_EQ_MODEL, "MODEL_DESC")
            Call .SetValue(GCOL.C_OFF_EQ_SERIAL_NO, "SERIAL_NO")
            Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
            Call .SetValue(GCOL.C_UNIT_CODE, "UNIT_CODE")
            Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_NAME")
            Call .SetValue(GCOL.C_OFF_EQ_MAKE_ID, "MAKE_ID")
            Call .SetValue(GCOL.C_OFF_EQ_MAKE_CODE, "MAKE_CODE")
            Call .SetValue(GCOL.C_OFF_EQ_MAKE_NAME, "MAKE_NAME")
      End Select

      Call .SetValue(GCOL.C_UNIT_PRICE, "UNIT_PRICE")
      Call .SetValue(GCOL.C_QUANTITY, "QUANTITY")
      Call .SetValue(GCOL.C_FLAG_DISPOSAL, "FLAG_DISPOSAL")
      Call .SetValue(GCOL.C_LAST_SALES_PRICE, "LAST_SALES_PRICE")
      Call .SetValue(GCOL.C_CURRENT_PRICE, "CURRENT_PRICE")
      Call .SetValue(GCOL.C_OPINION_REMARK, "OPINION_REMARK")
      Call .SetValue(GCOL.C_FLAG_APPROVE_D, "FLAG_APPROVE_D")
      Call .SetValue(GCOL.C_FLAG_CONFIRM_DISPOSAL, "FLAG_CONFIRM_DISPOSAL")
      Call .SetValue(GCOL.C_DISPOSAL_METHOD_ID, "DISPOSAL_METHOD_ID")
      Call .SetValue(GCOL.C_DISPOSAL_METHOD_CODE, "DISPOSAL_METHOD_CODE")
      Call .SetValue(GCOL.C_DISPOSAL_METHOD_NAME, "DISPOSAL_METHOD_NAME")
      Call .SetValue(GCOL.C_CONFIRM_DISPOSAL_REMARK, "CONFIRM_DISPOSAL_REMARK")
      Call .SetValue(GCOL.C_CONFRIM_DISPOSAL_USER, "CONFRIM_DISPOSAL_USER")
      Call .SetValue(GCOL.C_CONFIRM_DISPOSAL_DATETIME, "CONFIRM_DISPOSAL_DATETIME")

      Call .SetValue(GCOL.C_FLAG_CAN_EDIT, "FLAG_CAN_EDIT")
      Call .SetValue(GCOL.C_DISPOSAL_ORG_ID, "DISPOSAL_ORG_ID")
      Call .SetValue(GCOL.C_ORG_CODE, "ORG_CODE")
      Call .SetValue(GCOL.C_ORG_NAME, "ORG_NAME")

      For i = 1 To lngRowCount

         pData(GCOL.C_ORDER_NO) = CStr(i)

         pData(GCOL.C_JN5_D_ID) = .GetValue(GCOL.C_JN5_D_ID)
         pData(GCOL.C_OFF_EQ_TYPE_ID) = .GetValue(GCOL.C_OFF_EQ_TYPE_ID)
         pData(GCOL.C_OFF_EQ_TYPE_CODE) = .GetValue(GCOL.C_OFF_EQ_TYPE_CODE)
         pData(GCOL.C_OFF_EQ_TYPE_NAME) = .GetValue(GCOL.C_OFF_EQ_TYPE_NAME)
         pData(GCOL.C_ASSET_OFF_EQ_ID) = .GetValue(GCOL.C_ASSET_OFF_EQ_ID)
         pData(GCOL.C_ASSET_OFF_EQ_CODE) = .GetValue(GCOL.C_ASSET_OFF_EQ_CODE)
         pData(GCOL.C_ASSET_OFF_EQ_NAME) = .GetValue(GCOL.C_ASSET_OFF_EQ_NAME)
         pData(GCOL.C_OFF_EQ_ID) = .GetValue(GCOL.C_OFF_EQ_ID)
         pData(GCOL.C_OFF_EQ_NO) = .GetValue(GCOL.C_OFF_EQ_NO)
         pData(GCOL.C_OFF_EQ_PROPERTY) = .GetValue(GCOL.C_OFF_EQ_PROPERTY)
         pData(GCOL.C_OFF_EQ_MODEL) = .GetValue(GCOL.C_OFF_EQ_MODEL)
         pData(GCOL.C_OFF_EQ_SERIAL_NO) = .GetValue(GCOL.C_OFF_EQ_SERIAL_NO)
         pData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         pData(GCOL.C_UNIT_CODE) = .GetValue(GCOL.C_UNIT_CODE)
         pData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
         pData(GCOL.C_OFF_EQ_MAKE_ID) = .GetValue(GCOL.C_OFF_EQ_MAKE_ID)
         pData(GCOL.C_OFF_EQ_MAKE_CODE) = .GetValue(GCOL.C_OFF_EQ_MAKE_CODE)
         pData(GCOL.C_OFF_EQ_MAKE_NAME) = .GetValue(GCOL.C_OFF_EQ_MAKE_NAME)

         pUnitPrice = .GetValue(GCOL.C_UNIT_PRICE)
         pQuantity = .GetValue(GCOL.C_QUANTITY)

         pData(GCOL.C_UNIT_PRICE) = Format_Number(pUnitPrice)
         pData(GCOL.C_QUANTITY) = Format_Number(pQuantity, 0)
         pData(GCOL.C_BUY_PRICE) = Format_Number(CStr(val(pUnitPrice) * val(pQuantity)))
         pData(GCOL.C_LAST_SALES_PRICE) = Format_Number(.GetValue(GCOL.C_LAST_SALES_PRICE))
         pData(GCOL.C_CURRENT_PRICE) = Format_Number(.GetValue(GCOL.C_CURRENT_PRICE))

         pData(GCOL.C_FLAG_DISPOSAL) = .GetValue(GCOL.C_FLAG_DISPOSAL)
         pData(GCOL.C_OPINION_REMARK) = .GetValue(GCOL.C_OPINION_REMARK)

         pData(GCOL.C_FLAG_APPROVE_D) = .GetValue(GCOL.C_FLAG_APPROVE_D)
         pData(GCOL.C_FLAG_CONFIRM_DISPOSAL) = .GetValue(GCOL.C_FLAG_CONFIRM_DISPOSAL)
         pData(GCOL.C_DISPOSAL_METHOD_ID) = .GetValue(GCOL.C_DISPOSAL_METHOD_ID)
         pData(GCOL.C_DISPOSAL_METHOD_CODE) = .GetValue(GCOL.C_DISPOSAL_METHOD_CODE)
         pData(GCOL.C_DISPOSAL_METHOD_NAME) = .GetValue(GCOL.C_DISPOSAL_METHOD_NAME)
         pData(GCOL.C_CONFIRM_DISPOSAL_REMARK) = .GetValue(GCOL.C_CONFIRM_DISPOSAL_REMARK)

         pData(GCOL.C_CONFRIM_DISPOSAL_USER) = .GetValue(GCOL.C_CONFRIM_DISPOSAL_USER)
         pData(GCOL.C_CONFIRM_DISPOSAL_DATETIME) = ThaiDate(.GetValue(GCOL.C_CONFIRM_DISPOSAL_DATETIME))

         If pData(GCOL.C_FLAG_CONFIRM_DISPOSAL) = FLAG_Y Then
            pData(GCOL.C_FLAG_CONFIRM_DISPOSAL_DISP) = gConstFLAG_CONFIRM_DISPOSAL_NAME_Y
         Else
            pData(GCOL.C_FLAG_CONFIRM_DISPOSAL_DISP) = gConstFLAG_CONFIRM_DISPOSAL_NAME_N
         End If

         pData(GCOL.C_FLAG_CAN_EDIT) = .GetValue(GCOL.C_FLAG_CAN_EDIT)

         pData(GCOL.C_DISPOSAL_ORG_ID) = .GetValue(GCOL.C_DISPOSAL_ORG_ID)
         pData(GCOL.C_ORG_CODE) = .GetValue(GCOL.C_ORG_CODE)
         pData(GCOL.C_ORG_NAME) = .GetValue(GCOL.C_ORG_NAME)

         mCArray.Add pData

      Next i

   End With

   mCGridEx.Rebind
   LoadData = True

BEFORE_EXIT:
   If Not cls Is Nothing Then Set cls = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   If Not cls Is Nothing Then Set cls = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadData_DisposalType() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRowCount As Long, i As Long
   Dim mServiceName As String
   Dim iUBound As Long

   Dim pData() As String
   Dim cls As clsPipeData
   Dim bFlagY As Boolean

   LoadData_DisposalType = False
   cboDisposalType.Clear

   mServiceName = "E8_LstDisposalMethod"

   lngSin = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", "N") Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   lngRowCount = val(gSaSc.SASDGetValue(lngSout, ROW_COUNT))
   If lngRowCount = 0 Then GoTo BEFORE_EXIT

   ReDim pData(0 To 2) As String
   ReDim mArDisPosal(0) As TypeDisPosal ' Reset Data

   bFlagY = False

   Set cls = New clsPipeData
   With cls

      If Not .init(gSaSc, ColumnPipe, lngRowCount, DTCOL.C_COUNT, lngSout) Then GoTo BEFORE_EXIT

      Call .SetValue(DTCOL.C_ID, "DISPOSAL_METHOD_ID")
      Call .SetValue(DTCOL.C_NAME, "DISPOSAL_METHOD_NAME")
      Call .SetValue(DTCOL.C_STATUS, "STATUS")

      For i = 1 To lngRowCount

         pData(DTCOL.C_ID) = .GetValue(DTCOL.C_ID)
         pData(DTCOL.C_NAME) = .GetValue(DTCOL.C_NAME)
         pData(DTCOL.C_STATUS) = .GetValue(DTCOL.C_STATUS)

         If Trim$(pData(DTCOL.C_STATUS)) = "Y" Then

            If i <> 0 And bFlagY Then
               ReDim Preserve mArDisPosal(iUBound + 1) As TypeDisPosal
            End If

            iUBound = UBound(mArDisPosal)

            mArDisPosal(iUBound).DISPOSAL_METHOD_ID = pData(DTCOL.C_ID)
            mArDisPosal(iUBound).DISPOSAL_METHOD_NAME = pData(DTCOL.C_NAME)

            cboDisposalType.AddItem mArDisPosal(iUBound).DISPOSAL_METHOD_NAME, iUBound
            bFlagY = True

         End If
      Next i
   End With

   If Not bFlagY Then
      Call GetResMsg(0, "ข้อมูล วิธีจำหน่ายทั้งหมดถูกยกเลิก", , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If

   LoadData_DisposalType = True

BEFORE_EXIT:
   If Not cls Is Nothing Then Set cls = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   If Not cls Is Nothing Then Set cls = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_DisposalType")
   Err.Raise gErrhandler.LastErrNo, "LoadData_DisposalType", gErrhandler.LastErrMsg
End Function

Private Sub PreSaveData()
   On Error GoTo ErrHandle
   Dim i As Long

   Dim sDisposalFlag As String
   Dim sReMark As String
   Dim sDisposalRemark As String
   Dim sDisposalFlagID As String
   Dim sDisposalOrgID As String

   sDisposalRemark = Trim$(txtREMARK.Text)

   If optDisposal(0).value = True Then
      sDisposalFlag = FLAG_Y
      sReMark = gConstFLAG_CONFIRM_DISPOSAL_NAME_Y
      sDisposalFlagID = Trim$(mArDisPosal(cboDisposalType.listindex).DISPOSAL_METHOD_ID)
      sDisposalOrgID = Trim$(mskOrg.tag)
   Else
      sDisposalFlag = FLAG_N
      sReMark = gConstFLAG_CONFIRM_DISPOSAL_NAME_N
      sDisposalFlagID = ""
      sDisposalOrgID = ""
      mskOrg.Text = gConstOrgAddressFormat
      txtDescOrg.Text = ""
   End If

   For i = 1 To mCArray.ItemCount
      If mCArray(i, GCOL.C_CHECKBOX) = CHECK_TRUE Then
         mCArray(i, GCOL.C_FLAG_CONFIRM_DISPOSAL) = sDisposalFlag
         mCArray(i, GCOL.C_FLAG_CONFIRM_DISPOSAL_DISP) = sReMark
         mCArray(i, GCOL.C_CONFIRM_DISPOSAL_REMARK) = sDisposalRemark
         mCArray(i, GCOL.C_DISPOSAL_METHOD_ID) = sDisposalFlagID
         mCArray(i, GCOL.C_DISPOSAL_ORG_ID) = sDisposalOrgID
      End If
   Next i

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PreSaveData")
   Err.Raise gErrhandler.LastErrNo, "PreSaveData", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(enScrMode As Enum_ScrMode)
   On Error GoTo ErrHandle

   Select Case enScrMode
      Case Enum_ScrMode.Initial

         txtDocNo.Locked = False
         cmdFind.enabled = cBoolTag(cmdFind.tag)

         grdData.enabled = False

         chkSelectAll.enabled = False

         cmdSaveDetail.enabled = False

         optDisposal(DISPOSAL_TYPE.C_OK).enabled = False
         optDisposal(DISPOSAL_TYPE.C_CANCEL).enabled = False

         cboDisposalType.enabled = False
         txtREMARK.Locked = True
         mskOrg.enabled = False
         cmdFindOrg.enabled = False
         txtDescOrg.enabled = False

      Case Enum_ScrMode.Ready

         txtDocNo.Locked = False
         cmdFind.enabled = cBoolTag(cmdFind.tag)
         txtDescOrg.enabled = False

         grdData.enabled = True

         cmdSaveDetail.enabled = mCArray.ItemCount > 0
         chkSelectAll.enabled = mCArray.ItemCount > 0

         optDisposal(DISPOSAL_TYPE.C_OK).enabled = True
         optDisposal(DISPOSAL_TYPE.C_CANCEL).enabled = True

         cboDisposalType.enabled = True
         txtREMARK.Locked = False
         mskOrg.enabled = True
         cmdFindOrg.enabled = True

   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub ShowPopUpJN5()
   On Error GoTo ErrHandle

   Dim frmSearch As frmEMSSD01s
   Set frmSearch = New frmEMSSD01s

   frmSearch.PRODUCT_TYPE = mProductType

   Call frmSearch.show(vbModal)
   If Not frmSearch.gDialogResult = vbOK Then GoTo BEFORE_EXIT

   mJN5_ID = frmSearch.JN5_ID
   mJN5_DocNo = frmSearch.DOC_NO
   txtDocNo.Text = mJN5_DocNo

   If Not LoadData() Then GoTo BEFORE_EXIT

   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

   mLock.UnlockUI
   If txtDocNo.Visible And txtDocNo.enabled Then
      txtDocNo.SetFocus
   End If

BEFORE_EXIT:
   Unload frmSearch
   Set frmSearch = Nothing
   Exit Sub
ErrHandle:
   Unload frmSearch
   Set frmSearch = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopupJN5")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Checked_Count() As Long
On Error GoTo ErrHandle
Dim i As Long
Dim cnt As Long

   For i = 1 To mCArray.ItemCount
      If mCArray(i, GCOL.C_CHECKBOX) = CHECK_TRUE Then
         cnt = cnt + 1
      End If
   Next

   Checked_Count = cnt

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Checked_Count")
   Err.Raise gErrhandler.LastErrNo, "Checked_Count", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
   On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim mServiceName As String

   Dim oCheckedCount As Long
   Dim sTmpCGArr As CgrdArray

   UpdateData = False

   mServiceName = "E13_UpdConfDispMethod"

   lngSin = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   'Master ----------
   If Not SASDAddVar(gSaSc, lngSin, "JN5_ID", mJN5_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mJN5_OrgId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "PRODUCT_TYPE", mProductType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT

   'Prepare Data -------------
   If Not CloneCGridArray_EX(mCArray, sTmpCGArr, oCheckedCount, OPT_EQUAL, GCOL.C_CHECKBOX, CHECK_TRUE) Then GoTo BEFORE_EXIT

   'Detail ---------
   If Not SASDAddVar(gSaSc, lngSin, "REC_COUNT", oCheckedCount) Then GoTo BEFORE_EXIT

   If Not SASDAddVarPipe(gSaSc, lngSin, "JN5_D_ID", sTmpCGArr, GCOL.C_JN5_D_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "FLAG_CONFIRM_DISPOSAL", sTmpCGArr, GCOL.C_FLAG_CONFIRM_DISPOSAL) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "DISPOSAL_METHOD_ID", sTmpCGArr, GCOL.C_DISPOSAL_METHOD_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "CONFIRM_DISPOSAL_REMARK", sTmpCGArr, GCOL.C_CONFIRM_DISPOSAL_REMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVarPipe(gSaSc, lngSin, "DISPOSAL_ORG_ID", sTmpCGArr, GCOL.C_DISPOSAL_ORG_ID) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, mServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, lngSout) Then GoTo BEFORE_EXIT

   UpdateData = True

BEFORE_EXIT:
   If Not sTmpCGArr Is Nothing Then Set sTmpCGArr = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   If Not sTmpCGArr Is Nothing Then Set sTmpCGArr = Nothing
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Function Validate_Data() As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   Dim n As Long
   Dim sOrgCode As String, sOrgSubCode As String

   Validate_Data = False

   If Not optDisposal(DISPOSAL_TYPE.C_OK).value And Not optDisposal(DISPOSAL_TYPE.C_CANCEL).value Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "การจำหน่าย/ไม่จำหน่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   If optDisposal(DISPOSAL_TYPE.C_OK).value Then
      If UBound(mArDisPosal) > -1 Then
         For i = 0 To UBound(mArDisPosal)
            If Trim$(mArDisPosal(i).DISPOSAL_METHOD_NAME) = Trim$(cboDisposalType.Text) Then
               cboDisposalType.listindex = i
               Exit For
            End If
         Next
      End If

      If cboDisposalType.listindex = -1 Or cboDisposalType.Text = "" Then
         If Trim$(cboDisposalType.Text) = "" Then
            Call GetResMsg(0, GetMsg(Require_Data_Combo, "วิธีจำหน่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If cboDisposalType.enabled Then cboDisposalType.SetFocus
            GoTo BEFORE_EXIT
         Else
            Call GetResMsg(0, GetMsg(Invalid_Data, "วิธีจำหน่าย", "กรุณาระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If cboDisposalType.enabled Then cboDisposalType.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If

      If mskOrg.Text <> gConstOrgAddressFormat Then
         Call SplitOrg_Code(mskOrg.Text, sOrgCode, sOrgSubCode)
         mskOrg.Text = sOrgCode & "-" & sOrgSubCode
      End If
      If Not Validate_MskOrgAddress(mskOrg, True, lblOrg.Caption) Then
         mLock.UnlockUI
         If mskOrg.enabled Then mskOrg.SetFocus
         GoTo BEFORE_EXIT
      Else
         If Not GetOrg_ID(mskOrg, lblOrg.Caption, txtDescOrg) Then
            mLock.UnlockUI
            If mskOrg.enabled Then mskOrg.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If

   'ไม่พบการเลือกรายการ
   If Not mCArray.FindItem(GCOL.C_CHECKBOX, CHECK_TRUE) > 0 Then
      Call MsgBox("กรุณาเลือกรายการที่ต้องการบันทึกอย่างน้อย 1 รายการ", vbOK + vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

   Validate_Data = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

Private Function Validate_DocNo() As Boolean
   On Error GoTo ErrHandle
   Dim sOrgCode As String, sOrgSubCode As String
   Validate_DocNo = False

   If Trim$(txtDocNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่บันทึกข้อความ จน.5"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If

   Validate_DocNo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_DocNo")
   Err.Raise gErrhandler.LastErrNo, "Validate_DocNo", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim pScreenNO As String

   If mProductType = PRODUCT_TYPE_OFFICE Then
      pScreenNO = SCREEN_ID_OFFICE
   Else
      pScreenNO = SCREEN_ID_SURVEY
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = pScreenNO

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

   '!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call ControlPermission
   Call InitForm_Style(Me, True, True, False)
   Call InitUI
   Call InitGrid

   iMode = Initial
   Call SetLocalMode(iMode)

   'ไม่พบ วิธีจำแหน่าย ไม่สามารถ ทำงานต่อได้
   If Not LoadData_DisposalType Then
      Call CHECK_ENABLED_UI(Me, False, cmdExit.name)
      GoTo BEFORE_EXIT
   End If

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

   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not frmEMSSD05 Is Nothing Then Set frmEMSSD05 = Nothing

   RaiseEvent UnloadForm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub GrdData_Checkbox_Clicked()
   On Error GoTo ErrHandle
   Dim iRow As Long

   iRow = grdData.RowIndex(grdData.Row)

   If val(grdData.value(GCOL.C_CHECKBOX + 1)) <> 0 Then
      mCArray(iRow, GCOL.C_CHECKBOX) = CHECK_TRUE
   Else
      mCArray(iRow, GCOL.C_CHECKBOX) = CHECK_FALSE
   End If

   chkSelectAll.value = IIf(IsSelectedAll, vbChecked, vbUnchecked)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GrdData_Checkbox_Clicked")
   Err.Raise gErrhandler.LastErrNo, "GrdData_Checkbox_Clicked", gErrhandler.LastErrMsg
End Sub

Private Sub chkSelectAll_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkSelectAll.value Then
      Call DoSelectAll(CHECK_TRUE)
   Else
      Call DoSelectAll(CHECK_FALSE)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkSelectAll_Click")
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

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ShowPopUpJN5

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

Private Sub cmdLoadData_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearScreen(False)

   mJN5_DocNo = Trim$(txtDocNo.Text)

   If Not Validate_DocNo Then GoTo BEFORE_EXIT
   If Not LoadData() Then GoTo BEFORE_EXIT

   iMode = Ready
   Call SetLocalMode(iMode)
   Call FillData

   mLock.UnlockUI
   If grdData.Visible And grdData.enabled Then
      grdData.SetFocus
   End If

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

Private Sub cmdSaveDetail_Click()
   On Error GoTo ErrHandle
   Dim iRow As Long
   If Not mLock.LockUI Then Exit Sub

   'Save
   iRow = grdData.RowIndex(grdData.Row)

   If Not Validate_Data Then GoTo BEFORE_EXIT

   Call PreSaveData
   If Not UpdateData Then GoTo BEFORE_EXIT

   'Reload
   If Not LoadData() Then GoTo BEFORE_EXIT

   chkSelectAll.value = vbUnchecked ' Clear Condition

   iMode = Ready
   Call SetLocalMode(iMode)
   Call FillData

   mLock.UnlockUI
   If grdData.Visible And grdData.enabled Then
      grdData.SetFocus
      grdData.Row = iRow
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim RowIndex As Integer: RowIndex = grdData.RowIndex(grdData.Row)
   Dim sProductType As String

   Select Case mProductType
      Case PRODUCT_TYPE_OFFICE
         sProductType = PRODUCT_TYPE_OFFICE_DESC
      Case PRODUCT_TYPE_SURVEY
         sProductType = PRODUCT_TYPE_SURVEY_DESC
   End Select

   If ColIndex = (GCOL.C_CHECKBOX + 1) Then
      If Trim(mCArray(RowIndex, GCOL.C_FLAG_CAN_EDIT)) = CAN_EDIT_Y Then
         ' Do Nothing
      Else
         If Trim(mCArray(RowIndex, GCOL.C_DISPOSAL_METHOD_ID)) = "1" Then
            Call GetResMsg(0, "รายการครุภัณฑ์" & sProductType & "นี้ ถูกนำไปประกาศขายทอดตลาดแล้ว", , vbExclamation, MSG_TITLE_EXCLAMATION)
         Else
            Call GetResMsg(0, "รายการครุภัณฑ์" & sProductType & "นี้ ถูกนำไปจำหน่ายโดยวิธีอื่นแล้ว", , vbExclamation, MSG_TITLE_EXCLAMATION)
         End If

         Cancel = True
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_BeforeColEdit")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_Change()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call GrdData_Checkbox_Clicked

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub onOptDisposal_Click(Index As Integer)
On Error GoTo ErrHandle
   Select Case Index

      Case DISPOSAL_TYPE.C_OK

         cboDisposalType.Visible = True
         lblDisposalType.Visible = True
         mskOrg.Visible = True
         cmdFindOrg.Visible = True
         txtDescOrg.Visible = True
         lblOrg.Visible = True

         cboDisposalType.enabled = True
         mskOrg.enabled = True
         cmdFindOrg.enabled = True

         txtREMARK.Locked = False

         cboDisposalType.Visible = True
         lblDisposalType.Visible = True

      Case DISPOSAL_TYPE.C_CANCEL

         cboDisposalType.Visible = False
         lblDisposalType.Visible = False

         mskOrg.Visible = False
         cmdFindOrg.Visible = False
         txtDescOrg.Visible = False
         lblOrg.Visible = False
         mskOrg.Text = gConstOrgAddressFormat
         txtDescOrg.Text = ""

         txtREMARK.Locked = False

   End Select

   txtREMARK.Text = ""
   cboDisposalType.listindex = -1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "onOptDisposal_Click")
   Err.Raise gErrhandler.LastErrNo, "onOptDisposal_Click", gErrhandler.LastErrMsg
End Sub

Private Sub mskOrg_Change()
On Error GoTo ErrHandle

txtDescOrg.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   Err.Raise gErrhandler.LastErrNo, "mskOrg_Change", gErrhandler.LastErrMsg
End Sub

Private Sub mskOrg_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskOrg)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If mskOrg.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(mskOrg, "ศูนย์เครื่องจักรกลที่จำหน่าย", txtDescOrg) Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optDisposal_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call onOptDisposal_Click(Index)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optDisposal_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtDocNo_Change()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mJN5_ID = "" Then
     GoTo BEFORE_EXIT
   End If

   Call ClearScreen(True)
   Call ClearGrid

   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_KeyDown(KeyCode As Integer, Shift As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   'iMode = Add # Just in case
   'If iMode = Add Or iMode = Edit Then GoTo BEFORE_EXIT
   If Not KeyCode = vbKeyReturn Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdLoadData.tag, 13) Then GoTo BEFORE_EXIT
   If Not Validate_DocNo Then GoTo BEFORE_EXIT

   mJN5_DocNo = Trim$(txtDocNo.Text)

   If Not LoadData() Then GoTo BEFORE_EXIT

   iMode = Ready
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

   mLock.UnlockUI
   If grdData.Visible And grdData.enabled Then
      grdData.SetFocus
   End If

   Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ShowPopUpOrg_Addresss(mskOrg, txtDescOrg)
   mLock.UnlockUI
   If mskOrg.enabled Then mskOrg.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox, txtDesc As SmartTextBox)
On Error GoTo ErrHandle
   Dim frm As frmEMSS815
   Dim sOrgCode As String
   Set frm = New frmEMSS815

   frm.gService_Type = gUser.Org_Level
   frm.gService_Option = gOrgIntType.Internal
   frm.gWITH_IN_ORG_LOGIN = FLAG_N
   frm.gINCLUDE_SUB_ORG = FLAG_Y
   frm.gAMPHUR_LEVEL = FLAG_N
   frm.gCase = gConstCaseE8
   frm.gSTATUS = FLAG_Y
   frm.gSCREEN_ID = "EMSS815"
   frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
   frm.show vbModal
   If Not frm.SelectCancel Then
      sOrgCode = frm.gORG_CODE
      sOrgCode = sOrgCode & "-" & frm.gORG_SUBCODE
      mskAd.Text = sOrgCode
      mskAd.tag = frm.gORG_ID
      txtDesc.Text = frm.gOrg_Name
      mLock.UnlockUI
      If mskAd.enabled Then mskAd.SetFocus
   End If

   Unload frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle
   Dim i As Integer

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

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String, txtDesc As SmartTextBox) As Boolean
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
   If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      txtDesc.Text = ""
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
   pData(6) = ""
   pData(7) = ""
   pData(8) = SASDGetValue(gSaSc, rcode, "ORG_PORTION")
   pData(9) = SASDGetValue(gSaSc, rcode, "STATUS")
   pData(10) = SASDGetValue(gSaSc, rcode, "ORG_ID_PARENT")

   mskAd.Text = sOrg_Code & "-" & sOrgSubCode
   mskAd.tag = Trim$(pData(0))
   txtDesc.Text = pData(1)

   GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   Err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function
