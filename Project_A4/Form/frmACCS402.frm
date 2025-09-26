VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS402 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7230
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11835
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7230
   ScaleWidth      =   11835
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   15
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   14
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   13
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   12
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   10
      Top             =   6735
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6705
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame5 
         BackColor       =   &H00FFFFFF&
         Height          =   1335
         Left            =   90
         TabIndex        =   31
         Top             =   4860
         Width           =   11535
         Begin VB.CommandButton cmdUnitSelect 
            Caption         =   "..."
            Height          =   315
            Left            =   9120
            TabIndex        =   49
            Top             =   900
            Width           =   405
         End
         Begin VB.ComboBox cboBuildType 
            Height          =   315
            Left            =   2025
            Style           =   2  'Dropdown List
            TabIndex        =   35
            Top             =   180
            Width           =   3100
         End
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   285
            Left            =   10140
            TabIndex        =   34
            Top             =   180
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtBuildNo 
            Height          =   315
            Left            =   7245
            TabIndex        =   36
            Top             =   180
            Width           =   2280
            _extentx        =   4022
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   16777215
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS402.frx":0000
            textfont        =   "frmACCS402.frx":002C
         End
         Begin EMS.SmartTextBox txtBuildName 
            Height          =   315
            Left            =   2025
            TabIndex        =   37
            Top             =   540
            Width           =   7500
            _extentx        =   13229
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   16777215
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS402.frx":0058
            textfont        =   "frmACCS402.frx":0084
         End
         Begin EMS.SmartTextBox txtBuildUsefulLife 
            Height          =   315
            Left            =   2025
            TabIndex        =   38
            Top             =   900
            Width           =   570
            _extentx        =   1005
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   16777215
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS402.frx":00B0
            textfont        =   "frmACCS402.frx":00DC
            alignment       =   1
            alignment       =   1
         End
         Begin EMS.SmartTextBox txtPrice 
            Height          =   315
            Left            =   3480
            TabIndex        =   39
            Top             =   900
            Width           =   1620
            _extentx        =   2858
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   16777215
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS402.frx":0108
            textfont        =   "frmACCS402.frx":0134
            alignment       =   1
            alignment       =   1
         End
         Begin VB.CommandButton cmdDeleteDetail 
            Caption         =   "ลบรายการ"
            Height          =   285
            Left            =   10125
            TabIndex        =   32
            Top             =   840
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtUnitName 
            Height          =   315
            Left            =   7245
            TabIndex        =   50
            TabStop         =   0   'False
            Top             =   900
            Width           =   1820
            _extentx        =   3201
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            enabled         =   0   'False
            maxlength       =   50
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   "หลัง"
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS402.frx":0160
            textfont        =   "frmACCS402.frx":018C
         End
         Begin VB.CommandButton cmdCancelDetail 
            Caption         =   "ยกเลิกรายการ"
            Height          =   285
            Left            =   10125
            TabIndex        =   48
            Top             =   840
            Width           =   1335
         End
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   285
            Left            =   10140
            TabIndex        =   33
            Top             =   510
            Width           =   1335
         End
         Begin VB.CommandButton cmdSaveDetail 
            Caption         =   "บันทึกรายการ"
            Height          =   285
            Left            =   10140
            TabIndex        =   47
            Top             =   510
            Width           =   1335
         End
         Begin VB.Label lblUnitName 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยนับ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6525
            TabIndex        =   51
            Top             =   960
            Width           =   645
         End
         Begin VB.Label lblBuildNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเลขครุภัณฑ์"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5970
            TabIndex        =   44
            Top             =   240
            Width           =   1200
         End
         Begin VB.Label lblBuildType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทครุภัณฑ์"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   840
            TabIndex        =   43
            Top             =   240
            Width           =   1110
         End
         Begin VB.Label lblBuildName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อครุภัณฑ์"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1200
            TabIndex        =   42
            Top             =   600
            Width           =   750
         End
         Begin VB.Label lblPrice 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ราคา"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3060
            TabIndex        =   41
            Top             =   960
            Width           =   345
         End
         Begin VB.Label lblUsefulLife 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "อายุการใช้งาน(ปี)"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   750
            TabIndex        =   40
            Top             =   960
            Width           =   1200
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดเอกสาร"
         Height          =   1380
         Left            =   90
         TabIndex        =   17
         Top             =   120
         Width           =   11535
         Begin VB.ComboBox cboDocType 
            Height          =   315
            Left            =   2250
            Style           =   2  'Dropdown List
            TabIndex        =   21
            Top             =   585
            Width           =   5595
         End
         Begin VB.CommandButton cmdDocDate 
            Height          =   330
            Left            =   7440
            Style           =   1  'Graphical
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   210
            Width           =   375
         End
         Begin VB.CommandButton cmdReceiveDate 
            Height          =   330
            Left            =   10080
            Style           =   1  'Graphical
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   210
            Width           =   375
         End
         Begin VB.CommandButton cmdSearchDoc 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   330
            Left            =   3870
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   210
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   2250
            TabIndex        =   22
            Top             =   218
            Width           =   1590
            _extentx        =   2805
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   16777215
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS402.frx":01B8
            textfont        =   "frmACCS402.frx":01E4
         End
         Begin MSMask.MaskEdBox mskDocDate 
            Height          =   315
            Left            =   6285
            TabIndex        =   23
            Top             =   218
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
            Left            =   8910
            TabIndex        =   24
            Top             =   218
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   2250
            TabIndex        =   25
            Top             =   930
            Width           =   8220
            _extentx        =   14499
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   16777215
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS402.frx":0210
            textfont        =   "frmACCS402.frx":023C
         End
         Begin VB.Label lblDocType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทเอกสาร"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1065
            TabIndex        =   30
            Top             =   645
            Width           =   1080
         End
         Begin VB.Label lblDocNo 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่เอกสารลงทะเบียนคุม"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   300
            TabIndex        =   29
            Top             =   285
            Width           =   1845
         End
         Begin VB.Label lblDocDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เอกสารลงทะเบียนคุม"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4410
            TabIndex        =   28
            Top             =   285
            Width           =   1800
         End
         Begin VB.Label lblReceiveDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ตรวจรับ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7950
            TabIndex        =   27
            Top             =   278
            Width           =   885
         End
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1470
            TabIndex        =   26
            Top             =   990
            Width           =   675
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   495
         Left            =   60
         TabIndex        =   1
         Top             =   6150
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _extentx        =   3519
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   14737632
            disableforecolor=   0
            enabled         =   0   'False
            locked          =   -1  'True
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS402.frx":0268
            textfont        =   "frmACCS402.frx":0294
         End
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3300
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   135
            Width           =   2055
            _extentx        =   3625
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   14737632
            disableforecolor=   0
            enabled         =   0   'False
            locked          =   -1  'True
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS402.frx":02C0
            textfont        =   "frmACCS402.frx":02EC
            alignment       =   2
            alignment       =   2
         End
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6240
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _extentx        =   3519
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   14737632
            disableforecolor=   0
            enabled         =   0   'False
            locked          =   -1  'True
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS402.frx":0318
            textfont        =   "frmACCS402.frx":0344
         End
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9300
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   135
            Width           =   2175
            _extentx        =   3836
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   14737632
            disableforecolor=   0
            enabled         =   0   'False
            locked          =   -1  'True
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS402.frx":0370
            textfont        =   "frmACCS402.frx":039C
            alignment       =   2
            alignment       =   2
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   9
            Top             =   180
            Width           =   555
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   8
            Top             =   180
            Width           =   855
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8340
            TabIndex        =   7
            Top             =   180
            Width           =   915
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   6
            Top             =   180
            Width           =   735
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3315
         Left            =   90
         TabIndex        =   45
         Top             =   1530
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   5847
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HideSelection   =   2
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS402.frx":03C8
         FormatStyle(2)  =   "frmACCS402.frx":0524
         FormatStyle(3)  =   "frmACCS402.frx":05D4
         FormatStyle(4)  =   "frmACCS402.frx":0688
         FormatStyle(5)  =   "frmACCS402.frx":0760
         FormatStyle(6)  =   "frmACCS402.frx":0818
         FormatStyle(7)  =   "frmACCS402.frx":08F8
         ImageCount      =   0
         PrinterProperties=   "frmACCS402.frx":0918
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   16
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   11
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdConfirm 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ยืนยัน"
      Height          =   375
      Left            =   5520
      TabIndex        =   46
      Top             =   6735
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancelConfirm 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ยกเลิกยืนยัน"
      Height          =   375
      Left            =   5520
      TabIndex        =   52
      Top             =   6735
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS402"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS402"
Private Const SCREEN_ID = "ACCS402"
Private Const TITLE_NAME = "ลงทะเบียนคุมสินทรัพย์ กลุ่มอาคารสถานที่"

Private Enum GCOL
   C_REG_BUILD_DOC_D_ID = 0
   C_BUILD_TYPE_ID
   C_ORDER
   C_BUILD_NO
   C_BUILD_NAME
   C_USEFUL_LIFE
   C_UNIT_ID
   C_UNIT_SHORT_NAME
   C_PRICE
   C_COUNT
End Enum

Private mFirstLoad As Boolean

Private MainMode As Enum_ScrMode
Private DetailMode As Enum_ScrMode

Private mRegBuildDocID As String
Private mRegBuildDocNo As String

Private mOrgID As String
Private mDocType As String
Private mDocStatus As String

Dim BuildingType() As BuildingType

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private Const SERVICE_OPTION As String = "B"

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
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "D_D_ID", 1, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "B_ID", 1, jgexAlignCenter, , , False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อครุภัณฑ์", 4, jgexAlignLeft)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อายุการใช้งาน (ปี)", 2, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "U_ID", 1, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา", 3, jgexAlignRight)
   
   m_TotalWidth = 15
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function GetBuildingType(ByRef pBuildingType() As BuildingType, _
                                 ByVal pBuildingTypeID As String, _
                                 Optional ByRef pIndex As Integer) As String
On Error GoTo ErrHandle
Dim i As Integer

   If pBuildingTypeID = "" Then GoTo BEFORE_EXIT

   For i = LBound(pBuildingType) To UBound(pBuildingType)
      If pBuildingType(i).id = pBuildingTypeID Then
         GetBuildingType = pBuildingType(i).name
         GoTo BEFORE_EXIT
      End If
   Next i
   
   pIndex = i

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetBuildingType")
   Err.Raise gErrhandler.LastErrNo, "GetBuildingType", gErrhandler.LastErrMsg
End Function

Private Function InsertToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String

Dim i As Integer
Dim sDocNo As String
Dim sDocDate As String
Dim sReceiveDate As String
Dim sDocType As String
Dim sRemark As String
Dim sRecordCount As String

Dim sBuildTypeID As String
Dim sBuildUsefulLife As String
Dim sPrice As String
Dim sUnitID As String
Dim sBuildNo As String
Dim sBuildName As String

Dim DupField As String

InsertToDB = False

   sServiceName = "A4_InsRegBuildingDoc"
   
   sDocNo = Trim$(txtDocNo.Text)
   sDocDate = DateDMY2YMD(mskDocDate.Text)
   sReceiveDate = DateDMY2YMD(mskReceiveDate.Text)
   sDocType = "0" & Trim$(str$(GetListIndexByText(cboDocType) + 1))
   sRemark = Trim$(txtRemark.Text)
   
   sRecordCount = mCArray.ItemCount
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", sDocDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_DATE", sReceiveDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE", sDocType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", sRemark) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "RECORD_CNT_N", sRecordCount) Then GoTo BEFORE_EXIT

   For i = 1 To mCArray.ItemCount
   
      sBuildTypeID = mCArray(i, GCOL.C_BUILD_TYPE_ID)
      sBuildUsefulLife = mCArray(i, GCOL.C_USEFUL_LIFE)
      sPrice = UnFormat_Number(mCArray(i, GCOL.C_PRICE))
      sUnitID = mCArray(i, GCOL.C_UNIT_ID)
      sBuildNo = Trim$(mCArray(i, GCOL.C_BUILD_NO))
      sBuildName = Trim$(mCArray(i, GCOL.C_BUILD_NAME))
      
      If Not SASDAddVar_Array(gSaSc, pSASD, "BUILD_TYPE_ID", sBuildTypeID, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "BUILD_USEFUL_LIFE", sBuildUsefulLife, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "PRICE", sPrice, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "UNIT_ID", sUnitID, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "BUILD_NO", sBuildNo, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "BUILD_NAME", sBuildName, i - 1) Then GoTo BEFORE_EXIT
      
   Next i
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then
      DupField = SASDGetValue(gSaSc, rcode, "DUPLICATE_FIELD")
      If DupField = "DOC_NO" Then
         mLock.UnlockUI
         If txtDocNo.Visible And txtDocNo.Enabled Then
            txtDocNo.SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   mRegBuildDocID = SASDGetValue(gSaSc, rcode, "REG_BUILD_DOC_ID")
   mRegBuildDocNo = Trim$(txtDocNo.Text)

InsertToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertToDB")
   Err.Raise gErrhandler.LastErrNo, "InsertToDB", gErrhandler.LastErrMsg
End Function

Private Function UpdateToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String

Dim i As Integer
Dim sDocNo As String
Dim sDocDate As String
Dim sReceiveDate As String
Dim sDocType As String
Dim sRemark As String
Dim sRecordCount As String

Dim sBuildTypeID As String
Dim sBuildUsefulLife As String
Dim sPrice As String
Dim sUnitID As String
Dim sBuildNo As String
Dim sBuildName As String

Dim DupField As String

UpdateToDB = False

   sServiceName = "A4_UpdRegBuildingDoc"
   
   sDocNo = Trim$(txtDocNo.Text)
   sDocDate = DateDMY2YMD(mskDocDate.Text)
   sReceiveDate = DateDMY2YMD(mskReceiveDate.Text)
   sDocType = "0" & Trim$(str$(GetListIndexByText(cboDocType) + 1))
   sRemark = Trim$(txtRemark.Text)

   sRecordCount = mCArray.ItemCount
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "REG_BUILD_DOC_ID", mRegBuildDocID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", sDocDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_DATE", sReceiveDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE", sDocType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", sRemark) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "RECORD_CNT_N", sRecordCount) Then GoTo BEFORE_EXIT

   For i = 1 To mCArray.ItemCount
   
      sBuildTypeID = mCArray(i, GCOL.C_BUILD_TYPE_ID)
      sBuildUsefulLife = mCArray(i, GCOL.C_USEFUL_LIFE)
      sPrice = UnFormat_Number(mCArray(i, GCOL.C_PRICE))
      sUnitID = mCArray(i, GCOL.C_UNIT_ID)
      sBuildNo = Trim$(mCArray(i, GCOL.C_BUILD_NO))
      sBuildName = Trim$(mCArray(i, GCOL.C_BUILD_NAME))
      
      If Not SASDAddVar_Array(gSaSc, pSASD, "BUILD_TYPE_ID", sBuildTypeID, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "BUILD_USEFUL_LIFE", sBuildUsefulLife, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "PRICE", sPrice, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "UNIT_ID", sUnitID, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "BUILD_NO", sBuildNo, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "BUILD_NAME", sBuildName, i - 1) Then GoTo BEFORE_EXIT
      
   Next i
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then
      DupField = SASDGetValue(gSaSc, rcode, "DUPLICATE_FIELD")
      If DupField = "DOC_NO" Then
         mLock.UnlockUI
         If txtDocNo.Visible And txtDocNo.Enabled Then
            txtDocNo.SetFocus
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   mRegBuildDocNo = Trim$(txtDocNo.Text)
   
UpdateToDB = True

BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateToDB")
   Err.Raise gErrhandler.LastErrNo, "UpdateToDB", gErrhandler.LastErrMsg
End Function

Private Function DeleteToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String

DeleteToDB = False

   sServiceName = "A4_DelRegBuildingDoc"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "REG_BUILD_DOC_ID", mRegBuildDocID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
DeleteToDB = True

BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteToDB")
   Err.Raise gErrhandler.LastErrNo, "DeleteToDB", gErrhandler.LastErrMsg
End Function

Private Function ConfirmDoc() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String

ConfirmDoc = False

   sServiceName = "A4_ConfRegAssetDoc"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "B") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REG_ASSET_DOC_ID", mRegBuildDocID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

ConfirmDoc = True

BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "ConfirmDoc")
   Err.Raise gErrhandler.LastErrNo, "ConfirmDoc", gErrhandler.LastErrMsg
End Function

Private Function GetRegDocID() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String
Dim Rowcount As Integer
Dim pData() As String
Dim cls As clsPipeData

Dim i As Integer

GetRegDocID = False

Dim sDocNo As String

   sServiceName = "A4_SrhRegDoc"
   
   sDocNo = txtDocNo.Text
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "B") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDocNo) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   
   If Rowcount > 1 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblDocNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDocNo.Visible And txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   mRegBuildDocID = GetParam(SASDGetValue(gSaSc, rcode, "REG_DOC_ID"), 1, False)
   
GetRegDocID = True
BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function GetData() As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim DRowCount As Long
Dim sServiceName As String
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData

GetData = False

   mCArray.Clear
   mCGridEX.Rebind
   
   sServiceName = "A4_GetRegBuildingDoc"
   mRegBuildDocNo = IIf(mRegBuildDocNo = "", Trim$(txtDocNo.Text), mRegBuildDocNo)
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   'If Not SASDAddVar(gSaSc, pSASD, "REG_BUILD_DOC_ID", mRegBuildDocID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", mRegBuildDocNo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mRegBuildDocID = SASDGetValue(gSaSc, rcode, "REG_BUILD_DOC_ID")
   mOrgID = SASDGetValue(gSaSc, rcode, "ORG_ID")

   txtDocNo.Text = SASDGetValue(gSaSc, rcode, "DOC_NO")
   mskDocDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "DOC_DATE"))
   mskReceiveDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "RECEIVE_DATE"))
   mDocType = SASDGetValue(gSaSc, rcode, "DOC_TYPE")
   
   cboDocType.listindex = val(mDocType) - 1
   
   txtRemark.Text = SASDGetValue(gSaSc, rcode, "REMARK")
   mDocStatus = SASDGetValue(gSaSc, rcode, "DOC_STATUS")
   
   txtCreateUser.Text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   txtCreateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   txtUpdateUser.Text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   txtUpdateDate.Text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
   
   DRowCount = SASDGetValue(gSaSc, rcode, "DROW_ROW_COUNT")
   Set cls = New clsPipeData
   ReDim pData(GCOL.C_COUNT) As String
   
   With cls
      Call .init(gSaSc, columnpipe, DRowCount, GCOL.C_COUNT, rcode)
      
      Call .SetValue(GCOL.C_REG_BUILD_DOC_D_ID, "REG_BUILD_DOC_D_ID")
      Call .SetValue(GCOL.C_BUILD_TYPE_ID, "BUILD_TYPE_ID")
      
      Call .SetValue(GCOL.C_BUILD_NO, "BUILD_NO")
      Call .SetValue(GCOL.C_BUILD_NAME, "BUILD_NAME")
      
      Call .SetValue(GCOL.C_USEFUL_LIFE, "BUILD_USEFUL_LIFE")
      
      Call .SetValue(GCOL.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(GCOL.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      
      Call .SetValue(GCOL.C_PRICE, "PRICE")
   
      For i = 0 To DRowCount - 1
         
         pData(GCOL.C_REG_BUILD_DOC_D_ID) = .GetValue(GCOL.C_REG_BUILD_DOC_D_ID)
         pData(GCOL.C_BUILD_TYPE_ID) = .GetValue(GCOL.C_BUILD_TYPE_ID)
         pData(GCOL.C_ORDER) = Trim$(str$(i + 1))
         pData(GCOL.C_BUILD_NO) = .GetValue(GCOL.C_BUILD_NO)
         pData(GCOL.C_BUILD_NAME) = .GetValue(GCOL.C_BUILD_NAME)
         pData(GCOL.C_USEFUL_LIFE) = .GetValue(GCOL.C_USEFUL_LIFE)
         pData(GCOL.C_UNIT_ID) = .GetValue(GCOL.C_UNIT_ID)
         pData(GCOL.C_UNIT_SHORT_NAME) = .GetValue(GCOL.C_UNIT_SHORT_NAME)
         pData(GCOL.C_PRICE) = Format_Number(.GetValue(GCOL.C_PRICE))
         
         mCArray.Add pData
         
      Next i
   End With
   
   mRegBuildDocNo = txtDocNo.Text

   
   Set cls = Nothing
   mCGridEX.Rebind
   
GetData = True

BEFORE_EXIT:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Function validateData() As Boolean
On Error GoTo ErrHandle
validateData = False

   If Trim$(txtDocNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDocNo.Visible And txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskDocDate.Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocDate.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDocDate.Visible And mskDocDate.Enabled Then
         mskDocDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      If Not AccValidate_Date(mskDocDate, lblDocDate.Caption, True, True) Then
         mLock.UnlockUI
         If mskDocDate.Visible And mskDocDate.Enabled Then
            mskDocDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskReceiveDate.Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblReceiveDate.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskReceiveDate.Visible And mskReceiveDate.Enabled Then
         mskReceiveDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   Else
      If Not AccValidate_Date(mskReceiveDate, lblReceiveDate.Caption, True, False) Then
         mLock.UnlockUI
         If mskReceiveDate.Visible And mskReceiveDate.Enabled Then
            mskReceiveDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not AccValidate_Date_Compare(mskReceiveDate.Text, mskDocDate.Text _
                                   , lblReceiveDate.Caption, lblDocDate.Caption _
                                   , DATECMP_LESSER) Then
      mLock.UnlockUI
      If mskReceiveDate.Visible And mskReceiveDate.Enabled Then
         mskReceiveDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboDocType.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Require_Data_Combo, "ประเภทเอกสาร"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDocType.Visible And cboDocType.Enabled Then
         cboDocType.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If mCArray.ItemCount = 0 Then
      Call GetResMsg(0, "กรุณาระบุข้อมูลรายการรายละเอียดครุภัณฑ์อย่างน้อย 1 รายการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cmdAddDetail.Visible And cmdAddDetail.Enabled Then
         cmdAddDetail.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

validateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ValidateDetailData() As Boolean
On Error GoTo ErrHandle
ValidateDetailData = False

   If cboBuildType.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBuildType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboBuildType.Visible And cboBuildType.Enabled Then
         cboBuildType.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtBuildNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBuildNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBuildNo.Visible And txtBuildNo.Enabled Then
         txtBuildNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtBuildName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBuildName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBuildName.Visible And txtBuildName.Enabled Then
         txtBuildName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtBuildUsefulLife.Text) = "" Then
      Call GetResMsg(0, "กรุณากรอกข้อมูลอายุการใช้งาน (ปี)", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBuildUsefulLife.Visible And txtBuildUsefulLife.Enabled Then
         txtBuildUsefulLife.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If Not IsNumeric(txtBuildUsefulLife.Text) Then
      MsgBox GetMsg(Invalid_Data, "อายุการใช้งาน (ปี) ", " ข้อมูลต้องเป็นตัวเลขเท่านั้น"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtBuildUsefulLife.Visible And txtBuildUsefulLife.Enabled Then
         txtBuildUsefulLife.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If val(txtBuildUsefulLife.Text) = 0 Then
      MsgBox GetMsg(Invalid_Data, "อายุการใช้งาน (ปี) ", " ข้อมูลต้องมีค่ามากกว่า 0"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtBuildUsefulLife.Visible And txtBuildUsefulLife.Enabled Then
         txtBuildUsefulLife.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtPrice.Text) = "" Then
      Call GetResMsg(0, "กรุณากรอกข้อมูลราคา", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPrice.Visible And txtPrice.Enabled Then
         txtPrice.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

ValidateDetailData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetailData")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetailData", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case initial
         txtDocNo.Enabled = True
         cmdSearchDoc.Enabled = cBoolTag(cmdSearchDoc.tag)
         
         mskDocDate.Enabled = False
         mskReceiveDate.Enabled = False
         
         cmdDocDate.Enabled = False
         cmdReceiveDate.Enabled = False
         
         cboDocType.Enabled = False
         Call SetEnabledTextBox(txtRemark, False)
         
         grdData.Enabled = False
         
         cmdConfirm.Visible = False
         cmdCancelConfirm.Visible = False
      Case Ready
         txtDocNo.Enabled = True
         cmdSearchDoc.Enabled = cBoolTag(cmdSearch.tag)
         
         mskDocDate.Enabled = False
         mskReceiveDate.Enabled = False
         
         cmdDocDate.Enabled = False
         cmdReceiveDate.Enabled = False
         
         cboDocType.Enabled = False
         Call SetEnabledTextBox(txtRemark, False)
         
         grdData.Enabled = True
         
         If (mDocStatus = "C") Then
            cmdConfirm.Visible = False
            cmdConfirm.Enabled = False
            cmdCancelConfirm.Visible = True
            cmdCancelConfirm.Enabled = cBoolTag(cmdCancelConfirm.tag)
            cmdEdit.Enabled = False
            cmdDelete.Enabled = False
         Else
            cmdConfirm.Visible = True
            cmdConfirm.Enabled = cBoolTag(cmdConfirm.tag)
            cmdCancelConfirm.Visible = False
            cmdCancelConfirm.Enabled = False
            cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
            cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
         End If
         
         mLock.UnlockUI
         If txtDocNo.Visible And txtDocNo.Enabled Then
            txtDocNo.SetFocus
         End If
         
      Case Add
         txtDocNo.Enabled = True
         cmdSearchDoc.Enabled = False
         
         mskDocDate.Enabled = True
         mskReceiveDate.Enabled = True
         
         cmdDocDate.Enabled = True
         cmdReceiveDate.Enabled = True
         
         cboDocType.Enabled = True
         Call SetEnabledTextBox(txtRemark, True)
         
         grdData.Enabled = True
         cmdConfirm.Visible = False
         cmdCancelConfirm.Visible = False
      Case Edit
         txtDocNo.Enabled = True
         cmdSearchDoc.Enabled = False
         
         mskDocDate.Enabled = True
         mskReceiveDate.Enabled = True
         
         cmdDocDate.Enabled = True
         cmdReceiveDate.Enabled = True
         
         cboDocType.Enabled = True
         Call SetEnabledTextBox(txtRemark, True)
         
         grdData.Enabled = True
         cmdConfirm.Visible = False
         cmdCancelConfirm.Visible = False
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim ShowEditDeleteButton As Boolean

   Select Case ScrMode
      Case initial
         cboBuildType.Enabled = False
         
         Call SetEnabledTextBox(txtBuildNo, False)
         Call SetEnabledTextBox(txtBuildName, False)
         Call SetEnabledTextBox(txtBuildUsefulLife, False)
         Call SetEnabledTextBox(txtPrice, False)
         
         cmdUnitSelect.Enabled = False
         
         If MainMode = Add Or MainMode = Edit Then
            cmdAddDetail.Enabled = True
         Else
            cmdAddDetail.Enabled = False
         End If
         
         If mCArray.ItemCount > 0 Then
            ShowEditDeleteButton = True
         Else
            ShowEditDeleteButton = False
         End If
         
         cmdEditDetail.Visible = ShowEditDeleteButton: cmdEditDetail.Enabled = False
         cmdDeleteDetail.Visible = ShowEditDeleteButton: cmdDeleteDetail.Enabled = False
         
         cmdSaveDetail.Visible = False: cmdSaveDetail.Enabled = False
         cmdCancelDetail.Visible = False: cmdCancelDetail.Enabled = False
      Case Ready
         cboBuildType.Enabled = True

         Call SetEnabledTextBox(txtBuildNo, True)
         Call SetEnabledTextBox(txtBuildName, True)
         Call SetEnabledTextBox(txtBuildUsefulLife, True)
         Call SetEnabledTextBox(txtPrice, True)
         
         cmdUnitSelect.Enabled = True
         
         cmdAddDetail.Enabled = True
         
         If mCArray.ItemCount > 0 Then
            cmdEditDetail.Visible = True: cmdEditDetail.Enabled = True
            cmdDeleteDetail.Visible = True: cmdDeleteDetail.Enabled = True
         Else
            cmdEditDetail.Visible = False: cmdEdit.Enabled = False
            cmdDeleteDetail.Visible = False: cmdDeleteDetail.Enabled = False
         End If
         
         cmdSaveDetail.Visible = False: cmdSaveDetail.Enabled = False
         cmdCancelDetail.Visible = False: cmdCancelDetail.Enabled = False
         
         grdData.Enabled = True
         
      Case Add
         cboBuildType.Enabled = True
         
         Call SetEnabledTextBox(txtBuildNo, True)
         Call SetEnabledTextBox(txtBuildName, True)
         Call SetEnabledTextBox(txtBuildUsefulLife, True)
         Call SetEnabledTextBox(txtPrice, True)
      
         cmdUnitSelect.Enabled = True

         cmdAddDetail.Enabled = False
         cmdEditDetail.Visible = False: cmdEditDetail.Enabled = False
         cmdDeleteDetail.Visible = False: cmdDeleteDetail.Enabled = False
         
         cmdSaveDetail.Visible = True: cmdSaveDetail.Enabled = True
         cmdCancelDetail.Visible = True: cmdCancelDetail.Enabled = True
         
         grdData.Enabled = False
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailMode", gErrhandler.LastErrMsg
End Sub

Private Sub LoadDataComboBox()
On Error GoTo ErrHandle

   cboDocType.Clear
   
   cboDocType.AddItem "ใบส่งพัสดุและการโอนย้ายเครื่องจักร - ยานพาหนะ (พ.1-26)"
   cboDocType.AddItem "ใบสั่งซื้อ/สั่งจ้าง (พ.1-28)"
   cboDocType.AddItem "สัญญาซื้อขาย"
   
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

   Call SetSmartTextBoxProperty(txtDocNo, TabIndex, , , gMaxLengthDocNo)
   Call SetCtrlProperty(cmdSearchDoc, TabIndex)
   
   Call SetMskEdBoxProperty(mskDocDate, TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdDocDate, TabIndex)
   
   Call SetMskEdBoxProperty(mskReceiveDate, TabIndex, gConstMskDateFormat)
   Call SetCtrlProperty(cmdReceiveDate, TabIndex)
   
   Call SetCtrlProperty(cboDocType, TabIndex)
   Call SetSmartTextBoxProperty(txtRemark, TabIndex, , , gMaxLengthRemark250)
   
   Call SetCtrlProperty(grdData, TabIndex)
   Call SetCtrlProperty(cboBuildType, TabIndex)
   Call SetSmartTextBoxProperty(txtBuildNo, TabIndex, , , gMaxLengthDocNo)
   Call SetSmartTextBoxProperty(txtBuildName, TabIndex, , , gMaxLengthName)
   
   Call SetSmartTextBoxProperty(txtBuildUsefulLife, TabIndex, , eNumberOnly, gMaxLengthUsefulLifeYear)
   Call SetSmartTextBoxProperty(txtPrice, TabIndex, , eCurrency)
   
   Call SetSmartTextBoxProperty(txtUnitName, TabIndex, True)
   Call SetCtrlProperty(cmdUnitSelect, TabIndex)
   
   Call SetCtrlProperty(cmdAddDetail, TabIndex)
   Call SetCtrlProperty(cmdEditDetail, TabIndex)
   Call SetCtrlProperty(cmdDeleteDetail, TabIndex)
   
   Call SetCtrlProperty(cmdSaveDetail, TabIndex)
   Call SetCtrlProperty(cmdCancelDetail, TabIndex)
   
   Call SetCtrlProperty(cmdAdd, TabIndex)
   Call SetCtrlProperty(cmdEdit, TabIndex)
   Call SetCtrlProperty(cmdDelete, TabIndex)
   Call SetCtrlProperty(cmdSearch, TabIndex)
   Call SetCtrlProperty(cmdConfirm, TabIndex)

   Call SetCtrlProperty(cmdSave, TabIndex)
   Call SetCtrlProperty(cmdCancel, TabIndex)
   Call SetCtrlProperty(cmdExit, TabIndex)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetEnabledTextBox(ByRef ctrlSmartTextBox As control, ByVal bEnabled As Boolean)
On Error GoTo ErrHandle

   ctrlSmartTextBox.Enabled = bEnabled
   ctrlSmartTextBox.TabStop = bEnabled

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnabledTextBox")
   Err.Raise gErrhandler.LastErrNo, "SetEnabledTextBox", gErrhandler.LastErrMsg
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

Private Sub ClearField(Optional ClearByDocNo As Boolean)
On Error GoTo ErrHandle

   mRegBuildDocID = ""
   mRegBuildDocNo = ""
   mOrgID = ""
   mDocStatus = ""
   mDocType = ""

   If Not ClearByDocNo Then
      txtDocNo.Text = ""
   End If
   
   mskDocDate.Text = gConstMskDate
   mskReceiveDate.Text = gConstMskDate
   
   cboDocType.listindex = -1
   
   txtRemark.Text = ""
   
   txtCreateUser.Text = ""
   txtCreateDate.Text = ""
   
   txtUpdateUser.Text = ""
   txtUpdateDate.Text = ""
   
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDetailField()
On Error GoTo ErrHandle
      
   cboBuildType.listindex = -1
   
   txtBuildNo.Text = ""
   txtBuildName.Text = ""
   txtBuildUsefulLife.Text = ""
   txtPrice.Text = ""
   txtUnitName.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetailField")
   Err.Raise gErrhandler.LastErrNo, "ClearDetailField", gErrhandler.LastErrMsg
End Sub

Private Sub FillDetailData()
On Error GoTo ErrHandle
Dim BuildingName As String
Dim UnitName As String
Dim listindex As Integer

   If grdData.row = 0 Then
      grdData.row = 1
      GoTo BEFORE_EXIT
   End If
   
   BuildingName = GetBuildingType(BuildingType, mCArray(grdData.row, GCOL.C_BUILD_TYPE_ID), listindex)

   If Not BuildingName = "" Then
      cboBuildType.Text = BuildingName
   End If
   
   txtBuildNo.Text = mCArray(grdData.row, GCOL.C_BUILD_NO)
   txtBuildName.Text = mCArray(grdData.row, GCOL.C_BUILD_NAME)
   
   txtBuildUsefulLife.Text = mCArray(grdData.row, GCOL.C_USEFUL_LIFE)
   txtPrice.Text = mCArray(grdData.row, GCOL.C_PRICE)
   
   UnitName = mCArray(grdData.row, GCOL.C_UNIT_SHORT_NAME)

   txtUnitName.Text = IIf(UnitName = "", CONST_BUILDING_UNIT_NAME, UnitName)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetailData")
   Err.Raise gErrhandler.LastErrNo, "FillDetailData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCancelConfirm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox("ยืนยันการยกเลิกลงทะเบียนคุมสินทรัพย์ กลุ่มอาคารสถานที่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
      
   '
   'Call service to cancel confirm
   '
   If Not CancelConfirmDoc Then GoTo BEFORE_EXIT
   If Not GetData Then GoTo BEFORE_EXIT
   Call FillDetailData
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelConfirm_Click")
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

Private Sub cmdDocDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDocDate)
   mLock.UnlockUI
   If mskDocDate.Visible And mskDocDate.Enabled Then
      mskDocDate.SetFocus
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

Private Sub cmdReceiveDate_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskReceiveDate)
   mLock.UnlockUI
   If mskReceiveDate.Visible And mskReceiveDate.Enabled Then
      mskReceiveDate.SetFocus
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

Private Sub cmdUnitSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim frm As frmUnit
Set frm = New frmUnit

   frm.show vbModal
   
   If frm.Choose Then
      txtUnitName.Text = frm.UnitName
   End If

Set frm = Nothing
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdUnitSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If grdData.row = 0 Then GoTo BEFORE_EXIT
      
   Call FillDetailData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDocDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDocDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDocDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskReceiveDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskReceiveDate)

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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not (MainMode = Ready Or MainMode = initial) Then GoTo BEFORE_EXIT
   
   Call ClearField(True)
   Call ClearDetailField
   
   MainMode = initial
   DetailMode = initial
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)
   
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

Private Sub txtDocNo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not KeyAscii = 13 Then GoTo BEFORE_EXIT
   If Not CheckKeyPress_Permission(cmdSearch.tag, 13) Then GoTo BEFORE_EXIT
   If txtDocNo.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblDocNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDocNo.Visible And txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If MainMode = Add Or MainMode = Edit Then GoTo BEFORE_EXIT
   
   'If Not GetRegDocID Then GoTo BEFORE_EXIT
   If Not GetData Then
      mLock.UnlockUI
      If txtDocNo.Visible And txtDocNo.Enabled Then
         txtDocNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Call FillDetailData
   
   MainMode = Ready
   DetailMode = initial
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearchDoc_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not DoSearchJob Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearchDoc_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################
'#                                                                #
'#                    FORM TRANSACTION ZONE                       #
'#                                                                #
'##################################################################

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   Call ClearField
   Call ClearDetailField

   MainMode = Add
   DetailMode = initial
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)
   
   txtDocNo.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, TITLE_NAME), _
      vbYesNo + vbQuestion + vbDefaultButton2, _
      MSG_TITLE_QUESTION) = vbNo _
      Then GoTo BEFORE_EXIT
      
   If Not DeleteToDB Then GoTo BEFORE_EXIT

   Call ClearField
   Call ClearDetailField

   MainMode = initial
   DetailMode = initial
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   MainMode = Edit
   DetailMode = Ready
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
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

   If Not DoSearchJob Then GoTo BEFORE_EXIT
   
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

Private Function DoSearchJob() As Boolean
On Error GoTo ErrHandle
Dim frm As frmACCS402s
Set frm = New frmACCS402s
   
   frm.show vbModal
   
   If frm.P_SELECTED Then
   
      MainMode = initial
      DetailMode = initial
      
      Call SetMode(Me, MainMode)
      Call SetLocalMode(MainMode)
      Call SetDetailMode(DetailMode)
      
      Call ClearField
      Call ClearGrid
      Call ClearDetailField
   
      mRegBuildDocID = frm.P_REG_DOC_ID
      txtDocNo.Text = frm.P_REG_DOC_NO
      
      mRegBuildDocNo = txtDocNo.Text

      If GetData Then
         Call FillDetailData
         MainMode = Ready
      End If
      
   End If
   
   DetailMode = initial
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)

BEFORE_EXIT:
   Set frm = Nothing
   Exit Function
ErrHandle:
   Set frm = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "DoSearchJob")
   Err.Raise gErrhandler.LastErrNo, "DoSearchJob", gErrhandler.LastErrMsg
End Function

Private Sub cmdConfirm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox(("ต้องการ ยืนยัน" & "ข้อมูล" & TITLE_NAME & "หรือไม่"), _
      vbYesNo + vbQuestion + vbDefaultButton2, _
      MSG_TITLE_QUESTION) = vbNo _
      Then GoTo BEFORE_EXIT

   If Not ConfirmDoc Then GoTo BEFORE_EXIT
   If Not GetData Then GoTo BEFORE_EXIT
   Call FillDetailData
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConfirm_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not validateData Then GoTo BEFORE_EXIT
   
   If MainMode = Add Then
      If Not InsertToDB Then GoTo BEFORE_EXIT
   ElseIf MainMode = Edit Then
      If Not UpdateToDB Then GoTo BEFORE_EXIT
   End If
   
   If Not GetData Then GoTo BEFORE_EXIT
   Call FillDetailData
   
   MainMode = Ready
   DetailMode = initial
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)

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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MainMode = Add Then
      MainMode = initial
      DetailMode = initial
      Call ClearField
      Call ClearDetailField
      
   ElseIf MainMode = Edit Then
      If Not GetData Then GoTo BEFORE_EXIT
      Call FillDetailData
      
      MainMode = Ready
      DetailMode = initial
      
   End If
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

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

Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle

   Call ClearDetailField

   DetailMode = Add
   Call SetDetailMode(DetailMode)
   
   txtUnitName.Text = CONST_BUILDING_UNIT_NAME
   
   cboBuildType.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim TempGridRow As Integer

   TempGridRow = grdData.row

   If Not ValidateDetailData Then GoTo BEFORE_EXIT
   If Not UpdateToGrid Then GoTo BEFORE_EXIT
   
   grdData.row = TempGridRow
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDeleteDetail_Click()
On Error GoTo ErrHandle

   If MsgBox(GetMsg(Delete_Data_Confirm, " รายการสินทรัพย์ กลุ่มอาคารสถานที่ "), _
         vbYesNo + vbQuestion + vbDefaultButton2, _
         MSG_TITLE_QUESTION) = vbNo _
         Then GoTo BEFORE_EXIT
   
   mCArray.Remove grdData.row
   mCGridEX.Rebind
   
   Call ReAssignOrderNo
   
   If mCArray.ItemCount > 0 Then
      DetailMode = Ready
   Else
      DetailMode = initial
   End If
   
   Call SetDetailMode(DetailMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function InsertToGrid() As Boolean
On Error GoTo ErrHandle
Dim pData() As String
ReDim pData(GCOL.C_COUNT) As String

Dim UnitID As String

InsertToGrid = False

   If Not ChkDupGridData(mCArray, txtBuildNo.Text, grdData.ItemCount + 1, GCOL.C_BUILD_NO) Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, lblBuildNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBuildNo.Visible And txtBuildNo.Enabled Then
         txtBuildNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ChkDupGridData(mCArray, txtBuildName.Text, grdData.ItemCount + 1, GCOL.C_BUILD_NAME) Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, lblBuildName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBuildName.Visible And txtBuildName.Enabled Then
         txtBuildName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not A4_GetUnit("", "", CONST_BUILDING_UNIT_NAME, UnitID) Then GoTo BEFORE_EXIT
   
   pData(GCOL.C_BUILD_TYPE_ID) = BuildingType(GetListIndexByText(cboBuildType)).id
   pData(GCOL.C_BUILD_NO) = Trim$(txtBuildNo.Text)
   pData(GCOL.C_BUILD_NAME) = Trim$(txtBuildName.Text)
   
   pData(GCOL.C_USEFUL_LIFE) = Trim$(txtBuildUsefulLife.Text)
   pData(GCOL.C_UNIT_ID) = UnitID
   pData(GCOL.C_UNIT_SHORT_NAME) = txtUnitName.Text
   pData(GCOL.C_PRICE) = txtPrice.Text
   
   mCArray.Add pData
   
   Call ReAssignOrderNo
   
   mCGridEX.Rebind
   grdData.row = grdData.ItemCount

InsertToGrid = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertToGrid")
   Err.Raise gErrhandler.LastErrNo, "InsertToGrid", gErrhandler.LastErrMsg
End Function

Private Function UpdateToGrid() As Boolean
On Error GoTo ErrHandle
Dim UnitID As String
Dim pData() As String
ReDim pData(GCOL.C_COUNT) As String

UpdateToGrid = False

   If Not ChkDupGridData(mCArray, txtBuildNo.Text, grdData.row, GCOL.C_BUILD_NO) Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, lblBuildNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBuildNo.Visible And txtBuildNo.Enabled Then
         txtBuildNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not ChkDupGridData(mCArray, txtBuildName.Text, grdData.row, GCOL.C_BUILD_NAME) Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, lblBuildName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBuildName.Visible And txtBuildName.Enabled Then
         txtBuildName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not A4_GetUnit("", "", CONST_BUILDING_UNIT_NAME, UnitID) Then GoTo BEFORE_EXIT
   
   mCArray(grdData.row, GCOL.C_BUILD_TYPE_ID) = BuildingType(GetListIndexByText(cboBuildType)).id
   mCArray(grdData.row, GCOL.C_BUILD_NO) = Trim$(txtBuildNo.Text)
   mCArray(grdData.row, GCOL.C_BUILD_NAME) = Trim$(txtBuildName.Text)
   
   mCArray(grdData.row, GCOL.C_USEFUL_LIFE) = Trim$(txtBuildUsefulLife.Text)
   mCArray(grdData.row, GCOL.C_UNIT_ID) = UnitID
   mCArray(grdData.row, GCOL.C_UNIT_SHORT_NAME) = txtUnitName.Text
   mCArray(grdData.row, GCOL.C_PRICE) = txtPrice.Text
   
   Call ReAssignOrderNo
   
   mCGridEX.Rebind

UpdateToGrid = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateToGrid")
   Err.Raise gErrhandler.LastErrNo, "UpdateToGrid", gErrhandler.LastErrMsg
End Function


Private Sub ReAssignOrderNo()
On Error GoTo ErrHandle
Dim i As String
Dim Index As Integer

   For Index = 1 To mCArray.ItemCount
      mCArray(Index, GCOL.C_ORDER) = Trim$(str$(Index))
   Next Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ReAssignOrderNo")
   Err.Raise gErrhandler.LastErrNo, "ReAssignOrderNo", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSaveDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateDetailData Then GoTo BEFORE_EXIT
   If Not InsertToGrid Then GoTo BEFORE_EXIT
   
   Call ClearDetailField
   mLock.UnlockUI
   
   txtUnitName.Text = CONST_BUILDING_UNIT_NAME
   cboBuildType.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelDetail_Click()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      DetailMode = Ready
      grdData.row = 1
      Call FillDetailData
   Else
      DetailMode = initial
      Call ClearDetailField
   End If
   
   Call SetDetailMode(DetailMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelDetail_Click")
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

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   
   If Not mFirstLoad Then
      mFirstLoad = True
      If Not LoadCboBuildingType(cboBuildType, BuildingType, , "Y") Then GoTo BEFORE_EXIT
   End If
   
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
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   
   cmdConfirm.tag = "APPROVE"
   cmdSearchDoc.tag = "SEARCH"
   
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call InitCtrlProperty
   Call LoadDataComboBox
   
   Call ClearField
   Call ClearDetailField
   
   MainMode = initial
   DetailMode = initial
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)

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
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS402 = Nothing
   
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

Private Function CancelConfirmDoc() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sServiceName As String

   CancelConfirmDoc = False

   sServiceName = "A4_CancelRegAssetDoc"
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", SERVICE_OPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REG_ASSET_DOC_ID", mRegBuildDocID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

   CancelConfirmDoc = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CancelConfirmDoc")
   Err.Raise gErrhandler.LastErrNo, "CancelConfirmDoc", gErrhandler.LastErrMsg
End Function
