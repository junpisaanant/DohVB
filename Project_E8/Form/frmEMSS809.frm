VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS809 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "พิจารณาเสนออนุมัติ"
   ClientHeight    =   7740
   ClientLeft      =   2865
   ClientTop       =   2250
   ClientWidth     =   10590
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7740
   ScaleWidth      =   10590
   Begin VB.Frame fraControl 
      BackColor       =   &H00FFFFFF&
      Height          =   7710
      Left            =   23
      TabIndex        =   16
      Top             =   0
      Width           =   10485
      Begin VB.Frame fraCondition 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ระบุการพิจารณา"
         Height          =   1875
         Left            =   165
         TabIndex        =   19
         Top             =   120
         Width           =   10140
         Begin VB.ComboBox cboReason 
            Height          =   315
            Left            =   1530
            Style           =   2  'Dropdown List
            TabIndex        =   2
            Top             =   615
            Width           =   3285
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Left            =   9495
            Picture         =   "frmEMSS809.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   600
            Width           =   375
         End
         Begin VB.Frame Frame2 
            BackColor       =   &H00FFFFFF&
            Caption         =   "พิจารณา"
            ForeColor       =   &H00C00000&
            Height          =   480
            Left            =   1530
            TabIndex        =   20
            Top             =   105
            Width           =   8385
            Begin VB.OptionButton OptFlag 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ควรระงับ"
               Height          =   240
               Index           =   1
               Left            =   4365
               TabIndex        =   1
               Top             =   180
               Width           =   2445
            End
            Begin VB.OptionButton OptFlag 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ควรจำหน่าย"
               Height          =   240
               Index           =   0
               Left            =   720
               TabIndex        =   0
               Top             =   180
               Width           =   1290
            End
         End
         Begin EMS.SmartTextBox txtcommet 
            Height          =   315
            Left            =   1530
            TabIndex        =   5
            Top             =   1005
            Width           =   6315
            _ExtentX        =   11139
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   100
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
            Height          =   285
            Left            =   8220
            TabIndex        =   3
            Top             =   615
            Width           =   1230
            _ExtentX        =   2170
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtPresentValue2 
            Height          =   315
            Left            =   1875
            TabIndex        =   7
            Top             =   1890
            Visible         =   0   'False
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            InputStyle      =   2
            MaxLength       =   16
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
         Begin EMS.ComboSelect cboOpName 
            Height          =   315
            Left            =   1530
            TabIndex        =   6
            Top             =   1380
            Width           =   3315
            _ExtentX        =   5847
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
         Begin VB.Frame fraOfficer_Aft 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ความเห็นคณะอนุกรรมการฯ "
            ForeColor       =   &H00C00000&
            Height          =   465
            Left            =   5040
            TabIndex        =   26
            Top             =   1320
            Visible         =   0   'False
            Width           =   2805
            Begin VB.OptionButton OptFlagT 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ควรจำหน่าย"
               Height          =   210
               Index           =   0
               Left            =   270
               TabIndex        =   8
               Top             =   210
               Width           =   1290
            End
            Begin VB.OptionButton OptFlagT 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ควรระงับ"
               Height          =   210
               Index           =   1
               Left            =   1710
               TabIndex        =   9
               Top             =   210
               Width           =   975
            End
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "มูลค่าตาม อนุกรรมการ"
            ForeColor       =   &H00C00000&
            Height          =   330
            Index           =   6
            Left            =   210
            TabIndex        =   31
            Top             =   1860
            Width           =   1605
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00C00000&
            Height          =   330
            Index           =   5
            Left            =   3405
            TabIndex        =   30
            Top             =   1875
            Width           =   375
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ความเห็นเพิ่มเติม  "
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   0
            Left            =   45
            TabIndex        =   24
            Top             =   1020
            Width           =   1500
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อเจ้าหน้าที่  "
            ForeColor       =   &H00C00000&
            Height          =   330
            Index           =   2
            Left            =   45
            TabIndex        =   23
            Top             =   1440
            Width           =   1500
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เหตุผลการพิจารณา   "
            ForeColor       =   &H00C00000&
            Height          =   330
            Index           =   1
            Left            =   -45
            TabIndex        =   22
            Top             =   630
            Width           =   1635
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่พิจารณา "
            ForeColor       =   &H00C00000&
            Height          =   330
            Left            =   6990
            TabIndex        =   21
            Top             =   630
            Width           =   1185
         End
      End
      Begin VB.Frame fraButtom 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   510
         Left            =   180
         TabIndex        =   18
         Top             =   7110
         Width           =   10140
         Begin VB.CommandButton cmdOk 
            Caption         =   "ตกลง"
            Height          =   375
            Left            =   0
            TabIndex        =   14
            Top             =   90
            Width           =   1335
         End
         Begin VB.CommandButton cmdExit 
            Caption         =   "ปิด"
            Height          =   375
            Left            =   8775
            TabIndex        =   15
            Top             =   90
            Width           =   1335
         End
      End
      Begin VB.Frame fraGrid 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   5265
         Left            =   120
         TabIndex        =   17
         Top             =   1920
         Width           =   10275
         Begin EMS.SmartTextBox txtPresentValue 
            Height          =   315
            Left            =   6120
            TabIndex        =   12
            Top             =   4770
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            InputStyle      =   2
            MaxLength       =   16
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
         Begin VB.CommandButton cmdEditDtl 
            Caption         =   "แก้ไขรายการ"
            Height          =   375
            Left            =   8820
            TabIndex        =   13
            Top             =   4770
            Width           =   1335
         End
         Begin VB.CheckBox ChkSelect 
            Height          =   225
            Left            =   60
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   120
            Width           =   225
         End
         Begin GridEX20.GridEX grdEX 
            Height          =   4245
            Left            =   30
            TabIndex        =   11
            Top             =   390
            Width           =   10185
            _ExtentX        =   17965
            _ExtentY        =   7488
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
            FormatStyle(1)  =   "frmEMSS809.frx":0700
            FormatStyle(2)  =   "frmEMSS809.frx":085C
            FormatStyle(3)  =   "frmEMSS809.frx":090C
            FormatStyle(4)  =   "frmEMSS809.frx":09C0
            FormatStyle(5)  =   "frmEMSS809.frx":0A98
            FormatStyle(6)  =   "frmEMSS809.frx":0B50
            ImageCount      =   0
            PrinterProperties=   "frmEMSS809.frx":0C30
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "บาท"
            ForeColor       =   &H00C00000&
            Height          =   330
            Index           =   3
            Left            =   7740
            TabIndex        =   29
            Top             =   4815
            Width           =   375
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "มูลค่าตาม อนุกรรมการ"
            ForeColor       =   &H00C00000&
            Height          =   330
            Index           =   4
            Left            =   4455
            TabIndex        =   28
            Top             =   4815
            Width           =   1725
         End
         Begin VB.Label lblDohNo 
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักร :"
            ForeColor       =   &H00C00000&
            Height          =   330
            Left            =   360
            TabIndex        =   27
            Top             =   4815
            Width           =   3570
         End
         Begin VB.Label lblSelect 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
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
            Index           =   1
            Left            =   360
            MouseIcon       =   "frmEMSS809.frx":0E08
            MousePointer    =   99  'Custom
            TabIndex        =   25
            Top             =   120
            Width           =   900
         End
      End
   End
End
Attribute VB_Name = "frmEMSS809"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS809"
Private Const SCREEN_ID = "EMSS809"
Private Const TITLE_NAME = "พิจารณาเสนออนุมัติ"

Private Const FRA_BUTTOM_TOP_NORMAL = 7110
Private Const FRA_BUTTOM_LEFT_NORMAL = 150

Private Const FRA_BUTTOM_TOP_EDIT = 2600
Private Const FRA_BUTTOM_LEFT_EDIT = 150

Private Const FRA_CONTROL_HEIGHT_NORMAL = 7710
Private Const FRA_CONTROL_HEIGHT_EDIT = 3200

Private Const FORM_HEIGHT_NORMAL = 8115
Private Const FORM_HEIGHT_EDIT = 3800

Private mCase As Enum_ScrMode
Private mCancelLoad As Boolean
Private mConfirmOK As Boolean
Private mCGridEx As CGridEX
Private mCArray As CgrdArray

'#################  List  Before  พิจารณา ##########################
Private Const CONST_COL_COUNT_BEFORE = 14
Private Const CONST_CHK_BEFORE = 0  ' เลือก
Private Const CONST_DOH_NO_BEFORE = 1 'รหัสเครื่องจักร
Private Const CONST_DOH_MAKE_MODEL_BEFORE = 2 'ยี่ห้อ + รุ่น
Private Const CONST_CHASSIS_NUM_BEFORE = 3   'คัสซีส์
Private Const CONST_FLAG_EXCEED_NAME_BEFORE = 4   'Y : เกิน  N : ไม่เกิน
Private Const CONST_LIFE_DOH_BEFORE = 5   'อายุใช้งานจริงของเครื่องจักร
Private Const CONST_EXCEED_BEFORE = 6   'จำนวนเท่า
Private Const CONST_ECO_LIFE_DOH_BEFORE = 7   'อายุมาตรฐาน
Private Const CONST_FLAG_EXCEED_BEFORE = 8  'Y : เกิน  N : ไม่เกิน
Private Const CONST_DOH_ID_BEFORE = 9  'ID ของเครื่องจักร
Private Const CONST_JN2_ID_BEFORE = 10  'ID ของ JN2
Private Const CONST_ESTIMATE_VALUE = 11
Private Const CONST_PRESENT_VALUE = 12
Private Const CONST_INCOME_DOH = 13

Private s_FLAG_OFFICER_DISPOSAL As String   ' Y =ควรจำหน่าย  N = ควรระงับ
Private s_OFFICER_OPINION As String    'ความเห็นเพิ่มเติมเจ้าหน้าที่ ที่พิจารณา
Private s_OFFICER_NAME As String   'ชื่อเจ้าหน้าที่ ที่พิจารณา
Private s_OFFICER_DATE  As String    'วันที่เจ้าหน้าที่ พิจารณา
Private s_REASON_DISPOSAL_ID  As String   'Id ของเหตุผลการจำหน่าย
Private s_REASON_DISPOSAL_NAME  As String   'ชื่อของเหตุผลการจำหน่าย
Private s_FLAG_OFFICER_AFT As String  'ความเห็นคณะกรรมการ
Private s_PRESENT_VALUE As String   'มูลค่าตาม อนุกรรมการ

Private Type Reason
    REASON_DISPOSAL_ID As String
    REASON_DISPOSAL_NAME As String
End Type

Private mArReason() As Reason  'เหตุผลควรจำหน่าย
Private mArReasonNot() As Reason ' เหตุผลควรระงับ

Public Property Let gFLAG_OFFICER_AFT(pData As String)
   s_FLAG_OFFICER_AFT = pData
End Property

Public Property Get gFLAG_OFFICER_AFT() As String
   gFLAG_OFFICER_AFT = s_FLAG_OFFICER_AFT
End Property


Public Property Set gArrayAction(pArray As CgrdArray)
   Set mCArray = pArray
End Property

Public Property Get gCanCelLoadForm() As Boolean
   gCanCelLoadForm = mCancelLoad
End Property

Public Property Get gConfirmOK() As Boolean
   gConfirmOK = mConfirmOK
End Property

Public Property Let gREASON_DISPOSAL_NAME(pData As String)
   s_REASON_DISPOSAL_NAME = pData
End Property

Public Property Get gREASON_DISPOSAL_NAME() As String
   gREASON_DISPOSAL_NAME = s_REASON_DISPOSAL_NAME
End Property

Public Property Let gREASON_DISPOSAL_ID(pData As String)
   s_REASON_DISPOSAL_ID = pData
End Property

Public Property Get gREASON_DISPOSAL_ID() As String
   gREASON_DISPOSAL_ID = s_REASON_DISPOSAL_ID
End Property

Public Property Let gOFFICER_DATE(pData As String)
   s_OFFICER_DATE = pData
End Property

Public Property Get gOFFICER_DATE() As String
   gOFFICER_DATE = s_OFFICER_DATE
End Property

Public Property Let gOFFICER_NAME(pData As String)
   s_OFFICER_NAME = pData
End Property

Public Property Get gOFFICER_NAME() As String
   gOFFICER_NAME = s_OFFICER_NAME
End Property

Public Property Let gOFFICER_OPINION(pData As String)
   s_OFFICER_OPINION = pData
End Property

Public Property Get gOFFICER_OPINION() As String
   gOFFICER_OPINION = s_OFFICER_OPINION
End Property

Public Property Let gFLAG_OFFICER_DISPOSAL(pData As String)
   s_FLAG_OFFICER_DISPOSAL = pData
End Property

Public Property Get gFLAG_OFFICER_DISPOSAL() As String
   gFLAG_OFFICER_DISPOSAL = s_FLAG_OFFICER_DISPOSAL
End Property

Public Property Let gPRESENT_VALUE(pData As String)
   s_PRESENT_VALUE = pData
End Property

Public Property Get gPRESENT_VALUE() As String
   gPRESENT_VALUE = s_PRESENT_VALUE
End Property

Public Property Let gCase(pMode As Enum_ScrMode)
   mCase = pMode
End Property

Private Sub SET_UI()
On Error GoTo ErrHandle


If mCase = edit Then
   fraGrid.Visible = False
   fraButtom.Top = FRA_BUTTOM_TOP_EDIT
   fraButtom.Left = FRA_BUTTOM_LEFT_EDIT
   fraControl.Height = FRA_CONTROL_HEIGHT_EDIT
   fraCondition.Height = 2265
   txtPresentValue2.Visible = True
   Me.Height = FORM_HEIGHT_EDIT
Else
   fraGrid.Visible = True
   fraButtom.Top = FRA_BUTTOM_TOP_NORMAL
   fraButtom.Left = FRA_BUTTOM_LEFT_NORMAL
   fraControl.Height = FRA_CONTROL_HEIGHT_NORMAL
   fraCondition.Height = 1815
   txtPresentValue2.Visible = False
   Me.Height = FORM_HEIGHT_NORMAL
End If

Call CenterForm(Me)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   Err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Sub InitialGrid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "เลือก", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ/รุ่น", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขคัชซีส์", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เกิน/ไม่เกิน", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "LIFE_DOH", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EXCEED", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ECO_LIFE_DOH", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_EXCEED", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN2_ID", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มูลค่าตาม จน.2", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มูลค่าตาม อนุกรรมการ", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เครื่องจักรทดแทน", 2, jgexAlignLeft)

m_TotalWidth = 12

Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Call mCArray.init(CONST_COL_COUNT_BEFORE)
Call mCGridEx.InitObject(grdEX, mCArray, , False)
grdEX.AllowEdit = True
Call mCGridEx.Prompt_Add(CONST_CHK_BEFORE + 1)
mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = False
mCGridEx.Rebind
grdEX.ColumnAutoResize = True


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ChkSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If ChkSelect.value Then
   Call ListCheckBox(-1)
Else
   Call ListCheckBox(0)
End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ChkSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ListCheckBox(ByVal mCase As Integer)
On Error GoTo ErrHandle
Dim i As Long
  For i = 1 To mCArray.ItemCount
     mCArray.data(i, 0) = mCase
  Next
  
  mCGridEx.Rebind
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListCheckBox")
   Err.Raise gErrhandler.LastErrNo, "ListCheckBox", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCalen_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClickCalendar(mskDate)
If Not mLock Is Nothing Then mLock.UnlockUI
mskDate.SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditDtl_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim GrdRow As Integer

   GrdRow = grdEX.Row
   
   If mCArray.ItemCount > 0 Then
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PRESENT_VALUE) = Format_Number(txtPresentValue.Text, 2, True)
      grdEX.Rebind
   End If
   
   grdEX.Row = GrdRow
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   mConfirmOK = False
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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim blnNotFlag As Boolean
Dim cls As clsValidateCboOfficer
Set cls = New clsValidateCboOfficer
ValidateData = False
If Not OptFlag(0).value And Not OptFlag(1).value Then
   Call GetResMsg(0, GetMsg(Reguire_OptionButton, "พิจารณา"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If


If UBound(mArReasonNot) > -1 Then
   For i = 0 To UBound(mArReason)
       If Trim$(mArReason(i).REASON_DISPOSAL_NAME) = Trim$(cboReason.Text) Then
            cboReason.listindex = i
            Exit For
       End If
   Next
End If


If cboReason.listindex = -1 Then
   If Trim$(cboReason.Text) = "" Then
      Call GetResMsg(0, GetMsg(Require_Data_Combo, "เหตุผลการพิจารณา"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboReason.enabled Then cboReason.SetFocus
      GoTo BEFORE_EXIT
   Else
      Call GetResMsg(0, GetMsg(Invalid_Data, "เหตุผลการพิจารณา", "กรุณาระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboReason.enabled Then cboReason.SetFocus
      GoTo BEFORE_EXIT
   End If
End If

If Not Validate_Date_MaskEd(mskDate, "วันที่พิจารณา", True) Then
   mLock.UnlockUI
   If mskDate.enabled Then mskDate.SetFocus
   GoTo BEFORE_EXIT
End If

If Trim$(cboOpName.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อเจ้าหน้าที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If cboOpName.enabled Then cboOpName.SetFocus
   GoTo BEFORE_EXIT
End If

If mCase = Add Then
   blnNotFlag = False
   For i = 1 To mCArray.ItemCount
      If val(mCArray.data(i, CONST_CHK_BEFORE)) <> 0 Then
         blnNotFlag = True
         Exit For
      End If
   Next
   
   If Not blnNotFlag Then
      Call GetResMsg(0, GetMsg(Require_Check_InGrid, "เครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If grdEX.enabled Then grdEX.SetFocus
      GoTo BEFORE_EXIT
   End If
   
End If

   Call cls.AddCombo(cboOpName)
   If Not cls.Validate Then
      ValidateData = False
      GoTo BEFORE_EXIT
   End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdOk_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If OptFlag(0).value Then
      s_FLAG_OFFICER_DISPOSAL = FLAG_Y
      If cboReason.listindex <> -1 Then
         s_REASON_DISPOSAL_ID = mArReason(cboReason.listindex).REASON_DISPOSAL_ID
         s_REASON_DISPOSAL_NAME = mArReason(cboReason.listindex).REASON_DISPOSAL_NAME
      End If
   Else
      s_FLAG_OFFICER_DISPOSAL = FLAG_N
      If cboReason.listindex <> -1 Then
         s_REASON_DISPOSAL_ID = mArReasonNot(cboReason.listindex).REASON_DISPOSAL_ID
         s_REASON_DISPOSAL_NAME = mArReasonNot(cboReason.listindex).REASON_DISPOSAL_NAME
      End If
   End If
   s_OFFICER_OPINION = Trim$(txtcommet.Text)
   s_OFFICER_NAME = Trim$(cboOpName.Text)
   s_OFFICER_DATE = Trim$(mskDate.Text)
   s_PRESENT_VALUE = Trim$(txtPresentValue2.Text)
    
   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then 'นอกเงินทุน
      s_FLAG_OFFICER_AFT = s_FLAG_OFFICER_DISPOSAL
   Else
      If OptFlagT(0).value Then
         s_FLAG_OFFICER_AFT = FLAG_Y
      Else
         s_FLAG_OFFICER_AFT = FLAG_N
      End If
   End If
   
   mConfirmOK = True
   Unload Me
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOK_Click")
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

 Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
 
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
   Call SET_UI
   Call InitForm_Style(Me, True, True)
   cboOpName.Clone = gCboOfficer
   cboOpName.LockLevel = cbsOffice
   mCancelLoad = False: mConfirmOK = False
   If Not LoadData_Reason Then mCancelLoad = True: GoTo BEFORE_EXIT
   If Not LoadData_ReasonNot Then mCancelLoad = True: GoTo BEFORE_EXIT
   If mCase = Add Then
      Call InitialGrid
      mLock.UnlockUI
      OptFlag(0).value = True
      fraOfficer_Aft.Visible = False
   Else
      Call DataEdit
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

Private Sub DataEdit()
On Error GoTo ErrHandle
Dim i As Long

If s_FLAG_OFFICER_DISPOSAL = FLAG_Y Then
   OptFlag(0).value = True
   Call LoadArrayInCombo(True)
   Call SetListindex_InComBo(True)
Else
   OptFlag(1).value = True
   Call LoadArrayInCombo(False)
   Call SetListindex_InComBo(False)
End If
txtcommet.Text = s_OFFICER_OPINION
cboOpName.Text = s_OFFICER_NAME
mskDate.Text = s_OFFICER_DATE
cboReason.Text = s_REASON_DISPOSAL_NAME
txtPresentValue2.Text = s_PRESENT_VALUE

If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then 'นอกเงินทุน
   fraOfficer_Aft.Visible = False
   If s_FLAG_OFFICER_DISPOSAL = FLAG_Y Then
      OptFlagT(0).value = True
   Else
      OptFlagT(1).value = True
   End If
   
Else 'ในเงิน
   fraOfficer_Aft.Visible = True
   If s_FLAG_OFFICER_AFT = FLAG_Y Then
      OptFlagT(0).value = True
   Else
      OptFlagT(1).value = True
   End If
End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DataEdit")
   Err.Raise gErrhandler.LastErrNo, "DataEdit", gErrhandler.LastErrMsg
End Sub

Private Sub LoadArrayInCombo(ByVal blnReasonDisposal As Boolean)
On Error GoTo ErrHandle

Dim i As Long
cboReason.Clear
cboReason.listindex = -1
If blnReasonDisposal Then

   If UBound(mArReason) > -1 Then
      For i = 0 To UBound(mArReason)
          cboReason.AddItem mArReason(i).REASON_DISPOSAL_NAME, i
      Next
   End If
   
Else

   If UBound(mArReasonNot) > -1 Then
      For i = 0 To UBound(mArReasonNot)
         cboReason.AddItem mArReasonNot(i).REASON_DISPOSAL_NAME, i
      Next
   End If
   
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadArrayInCombo")
   Err.Raise gErrhandler.LastErrNo, "LoadArrayInCombo", gErrhandler.LastErrMsg
End Sub

Private Sub SetListindex_InComBo(ByVal blnReasonDisposal As Boolean)
On Error GoTo ErrHandle
Dim i As Long

If blnReasonDisposal Then

   If UBound(mArReason) > -1 Then
      For i = 0 To UBound(mArReason)
          If Trim$(mArReason(i).REASON_DISPOSAL_ID) = Trim$(s_REASON_DISPOSAL_ID) Then
               cboReason.listindex = i
               GoTo BEFORE_EXIT
          End If
      Next
   End If
   
Else

   If UBound(mArReasonNot) > -1 Then
      For i = 0 To UBound(mArReasonNot)
          If Trim$(mArReasonNot(i).REASON_DISPOSAL_ID) = Trim$(s_REASON_DISPOSAL_ID) Then
               cboReason.listindex = i
               GoTo BEFORE_EXIT
          End If
      Next
   End If
   
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetListindex_InComBo")
   Err.Raise gErrhandler.LastErrNo, "SetListindex_InComBo", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

If Not mCArray Is Nothing Then Set mCArray = Nothing
If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
If Not mLock Is Nothing Then Set mLock = Nothing
If Not frmEMSS809 Is Nothing Then Set frmEMSS809 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Function LoadData_Reason() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim mServiceName As String, sName As String
Dim pData() As String
Dim blnFlag As Boolean  ' check ดูว่า มี record status Y
Dim i As Long
LoadData_Reason = False
blnFlag = False
cboReason.Clear
sName = "เหตุผลการพิจารณา"
pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "FLAG_DISPOSAL", "Y") Then GoTo BEFORE_EXIT
mServiceName = "E8_LstReasonDisposal"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

If rcode <= 0 Then
   Call GetResMsg(0, "ไม่สามารถแสดงข้อมูล" & vbNewLine & sName & "ได้", mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   Call GetResMsg(0, GetMsg(No_Data_Found, sName), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, "ไม่สามารถแสดงข้อมูล" & vbNewLine & sName & "ได้", sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
Rowcount = val(sData)

ReDim pData(2) As String
ReDim mArReason(0) As Reason

For i = 0 To Rowcount - 1

   pData(2) = gSaSc.SASDGetValue(rcode, "STATUS" & "[" & i & "]")
   If Trim$(pData(2)) = "Y" Then
      If i <> 0 And blnFlag Then    'ไม่ใช่ Record แรก
         ReDim Preserve mArReason(UBound(mArReason) + 1) As Reason
      End If
      pData(0) = gSaSc.SASDGetValue(rcode, "REASON_DISPOSAL_ID" & "[" & i & "]")
      pData(1) = gSaSc.SASDGetValue(rcode, "REASON_DISPOSAL_NAME" & "[" & i & "]")
      mArReason(UBound(mArReason)).REASON_DISPOSAL_ID = pData(0)
      mArReason(UBound(mArReason)).REASON_DISPOSAL_NAME = pData(1)
      'cboReason.AddItem mArReason(UBound(mArReason)).REASON_DISPOSAL_NAME, UBound(mArReason)
      blnFlag = True
   End If
Next

If Not blnFlag Then
   Call GetResMsg(0, "ข้อมูล" & sName & "ทั้งหมดถูกยกเลิก", , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
End If

LoadData_Reason = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_Reason")
   Err.Raise gErrhandler.LastErrNo, "LoadData_Reason", gErrhandler.LastErrMsg
End Function

Private Function LoadData_ReasonNot() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim mServiceName As String, sName As String
Dim pData() As String
Dim blnFlag As Boolean  ' check ดูว่า มี record status Y
Dim i As Long
LoadData_ReasonNot = False
blnFlag = False
cboReason.Clear
sName = "เหตุผลการพิจารณา"
pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "FLAG_DISPOSAL", "N") Then GoTo BEFORE_EXIT
mServiceName = "E8_LstReasonDisposal"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT

If rcode <= 0 Then
   Call GetResMsg(0, "ไม่สามารถแสดงข้อมูล" & vbNewLine & sName & "ได้", mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   Call GetResMsg(0, GetMsg(No_Data_Found, sName), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, "ไม่สามารถแสดงข้อมูล" & vbNewLine & sName & "ได้", sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
Rowcount = val(sData)

ReDim pData(2) As String
ReDim mArReasonNot(0) As Reason

For i = 0 To Rowcount - 1

   pData(2) = gSaSc.SASDGetValue(rcode, "STATUS" & "[" & i & "]")
   If Trim$(pData(2)) = "Y" Then
      If i <> 0 And blnFlag Then    'ไม่ใช่ Record แรก
         ReDim Preserve mArReasonNot(UBound(mArReasonNot) + 1) As Reason
      End If
      pData(0) = gSaSc.SASDGetValue(rcode, "REASON_DISPOSAL_ID" & "[" & i & "]")
      pData(1) = gSaSc.SASDGetValue(rcode, "REASON_DISPOSAL_NAME" & "[" & i & "]")
      mArReasonNot(UBound(mArReasonNot)).REASON_DISPOSAL_ID = pData(0)
      mArReasonNot(UBound(mArReasonNot)).REASON_DISPOSAL_NAME = pData(1)
      'cboReason.AddItem mArReasonNot(UBound(mArReasonNot)).REASON_DISPOSAL_NAME, UBound(mArReasonNot)
      blnFlag = True
   End If
Next

If Not blnFlag Then
   Call GetResMsg(0, "ข้อมูล" & sName & "ทั้งหมดถูกยกเลิก", , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
End If

LoadData_ReasonNot = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_ReasonNot")
   Err.Raise gErrhandler.LastErrNo, "LoadData_ReasonNot", gErrhandler.LastErrMsg
End Function

Private Sub grdEX_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call CheckGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CheckGrid()
On Error GoTo ErrHandle
  Dim i As Long
   Dim lSum As Long
   
   For i = 1 To grdEX.ItemCount
     If i = grdEX.RowIndex(grdEX.Row) Then
          If val(grdEX.value(CONST_CHK_BEFORE + 1)) <> 0 Then
             lSum = lSum + 1
          End If
     Else
         If val(mCArray.data(i, CONST_CHK_BEFORE)) <> 0 Then
            lSum = lSum + 1
         End If
     End If
   Next

     
   
   If lSum = grdEX.ItemCount Then
      ChkSelect.value = 1
   Else
      ChkSelect.value = 0
   End If
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckGrid")
   Err.Raise gErrhandler.LastErrNo, "CheckGrid", gErrhandler.LastErrMsg
End Sub

Private Sub grdEX_Click()
On Error GoTo ErrHandle
   Call FillData
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdEX_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   Call FillData
   
   'If Not mLock.LockUI Then
   '   Exit Sub
   'End If
   'If mCArray.ItemCount > 0 Then
   '   txtPresentValue.Text = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PRESENT_VALUE)
   '   lblDohNo.Caption = "หมายเลขเครื่องจักร : " & mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOH_NO_BEFORE)
   'End If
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

Private Sub FillData()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If mCArray.ItemCount > 0 Then
      txtPresentValue.Text = mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_PRESENT_VALUE)
      lblDohNo.Caption = "หมายเลขเครื่องจักร : " & mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_DOH_NO_BEFORE)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub mskDate_GotFocus()
On Error GoTo ErrHandle


Call SetHighLightMaskEdBox(mskDate)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OptFlag_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If OptFlag(0).value Then
      Call LoadArrayInCombo(True)
   ElseIf OptFlag(1).value Then
      Call LoadArrayInCombo(False)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "OptFlag_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtcommet_GotFocus()
On Error GoTo ErrHandle


Call SetHighLightTextBox(txtcommet)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtcommet_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'Private Sub cboOpName_GotFocus()
'On Error GoTo ErrHandle
'
'Call SetHighLightTextBox(cboOpName)
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "cboOpName_GotFocus")
'   Err.Raise gErrhandler.LastErrNo, "cboOpName_GotFocus", gErrhandler.LastErrMsg
'End Sub
