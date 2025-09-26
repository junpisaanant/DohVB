VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS131 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7305
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11760
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7305
   ScaleWidth      =   11760
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDeleteHide 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2730
      TabIndex        =   11
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   12
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1365
      TabIndex        =   10
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   9
      Top             =   6690
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6705
      Left            =   0
      TabIndex        =   15
      Top             =   -90
      Width           =   11715
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Left            =   4755
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   270
         Width           =   375
      End
      Begin VB.CommandButton cmdExportData 
         Caption         =   "Export ข้อมูลจัดสรร ฯ"
         Enabled         =   0   'False
         Height          =   375
         Left            =   3928
         TabIndex        =   7
         Top             =   5820
         Width           =   1935
      End
      Begin VB.CommandButton cmdImportData 
         Caption         =   "Import ข้อมูลจัดสรร ฯ"
         Enabled         =   0   'False
         Height          =   375
         Left            =   5897
         TabIndex        =   8
         Top             =   5820
         Width           =   1935
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Height          =   675
         Left            =   90
         TabIndex        =   26
         Top             =   5070
         Width           =   11535
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   375
            Left            =   7350
            TabIndex        =   4
            Top             =   180
            Width           =   1335
         End
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   375
            Left            =   8730
            TabIndex        =   5
            Top             =   180
            Width           =   1335
         End
         Begin VB.CommandButton cmdDeleteDetail 
            Caption         =   "ลบรายการ"
            Height          =   375
            Left            =   10110
            TabIndex        =   6
            Top             =   180
            Width           =   1335
         End
      End
      Begin VB.ComboBox cboBudgetYear 
         Height          =   315
         ItemData        =   "frmACCS131.frx":0000
         Left            =   1110
         List            =   "frmACCS131.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   270
         Width           =   1215
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   375
         Left            =   120
         TabIndex        =   16
         Top             =   6240
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6420
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9600
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.Label Label38 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   24
            Top             =   60
            Width           =   735
         End
         Begin VB.Label Label25 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   23
            Top             =   60
            Width           =   915
         End
         Begin VB.Label Label48 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   22
            Top             =   60
            Width           =   855
         End
         Begin VB.Label Label49 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   21
            Top             =   60
            Width           =   555
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4305
         Left            =   90
         TabIndex        =   3
         Top             =   720
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   7594
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS131.frx":0004
         FormatStyle(2)  =   "frmACCS131.frx":0160
         FormatStyle(3)  =   "frmACCS131.frx":0210
         FormatStyle(4)  =   "frmACCS131.frx":02C4
         FormatStyle(5)  =   "frmACCS131.frx":039C
         FormatStyle(6)  =   "frmACCS131.frx":0454
         FormatStyle(7)  =   "frmACCS131.frx":0534
         ImageCount      =   0
         PrinterProperties=   "frmACCS131.frx":0554
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Left            =   3585
         TabIndex        =   1
         Top             =   270
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่จัดทำ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2820
         TabIndex        =   27
         Top             =   330
         Width           =   690
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   315
         Left            =   120
         TabIndex        =   25
         Top             =   285
         Width           =   885
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   13
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   14
      Top             =   6690
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS131"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS131"
Private Const SCREEN_ID = "ACCS131"
Private Const TITLE_NAME = "จัดสรรเงินงบประมาณหน่วยงานส่วนกลาง"

Private Const TEXT_STAGE_S = "ส่งให้ภูมิภาค"
Private Const TEXT_STAGE_D = "ร่าง"

Private Const GRID_TEXT_ALIGN_CENTER = 0
Private Const GRID_TEXT_ALIGN_LEFT = 1
Private Const GRID_TEXT_ALIGN_RIGHT = 2

Private Const COL_TOTAL_AMT = 0
Private Const END_GRDCOL_CNT = 4

Private Const ODD_ROW As String = "O"
Private Const EVEN_ROW As String = "E"

Private Const ORG_ROW_TYPE As String = "R"
Private Const ORG_COLUMN_TYPE As String = "C"

Private Enum MASSEQ
   MS_EXP_ID = 0
   MS_EXP_CODE
   MS_EXP_NAME
   MS_EXP_NAME_ABBR
   MS_BUDGET_TYPE
   MS_MASTER_COUNT
End Enum

Private Enum DTLSEQ
   DS_CENTER_BUDGET_ID = 0
   DS_ORG_ID
   DS_ORG_FULLCODE
   DS_ORG_NAME
   DS_BUDGET_DATE
   DS_TOTAL_AMT
   DS_BUDGET_TYPE
   DS_EXP_CODE
   DS_EXP_AMT
   
   DS_CRE_USER
   DS_CRE_DATE
   
   DS_UPD_USER
   DS_UPD_DATE
   
   DS_COUNT
End Enum

Private Enum GRDCOL
   C_CEN_BUDGET_ID = 0
   C_ORG_ID
   C_ORG_CODE_NAME
   C_ORG_TOTAL_AMT
   C_ROW_FLAG
   C_COUNT
End Enum

Private Enum ENDGRD
   C_CREATE_USER = 0
   C_CREATE_DATE
   C_UPDATE_USER
   C_UPDATE_DATE
   C_COUNT
End Enum

Private Enum S133_EXP_DATA
   E_EXP_CODE = 0
   E_EXP_NAME
   E_EXP_AMT
   E_COUNT
End Enum

Private ExpItemCount As Integer

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private clsExpItem As clsExpense
Private clsExpDat As clsExpenseData

Private mBudgetTypeInRowPipe As String
Private mBudgetTypeParamIndex As Long

Private mFirstLoad As Boolean

Private mPipeMExpID As String
Private mlngPipeMExpID As Long

Private mBudgetType() As String
Private mExpGroupID() As String
Private mExpGroupName() As String
Private mFromMisFlag() As String

'3 Item of EXP ->
'1. EXP_CODE Keep in grdData.Columns(i).Tag
'2. EXP_NAME Keep in grdData.Columns(i).Caption
'3. BUDGET_TYPE Keep in Variable RowPipe Form

' REMEMBER COLUMN OF CgrdArray Start @ 0 but grdData.Columns Start @ 1

Private MainMode As Enum_ScrMode
Private DetailMode As Enum_ScrMode
Private blnEOF As Boolean

Public Property Get P_BUDGET_YEAR() As String
   P_BUDGET_YEAR = cboBudgetYear.text
End Property

'##################################################################
'#                                                                #
'#                        FUNCTION ZONE                           #
'#                                                                #
'##################################################################

Private Sub SetLocalMode(LocalMode As Enum_ScrMode)
On Error GoTo ErrHandle

   If grdData.ItemCount > 0 Or clsExpDat.DataCount = 0 Then
      cmdAdd.Visible = False
   End If

   Select Case LocalMode
      Case initial
         cboBudgetYear.Enabled = True
         mskDate.Enabled = False
         cmdCalen.Enabled = False
         grdData.Enabled = False
         
         cmdImportData.Enabled = False
         cmdExportData.Enabled = False
         
         If cboBudgetYear.text = "" Then
            cmdAdd.Enabled = False
         Else
            cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         End If
         
      Case Ready
         cboBudgetYear.Enabled = True
         mskDate.Enabled = False
         cmdCalen.Enabled = False
         grdData.Enabled = True
         
         cmdImportData.Enabled = False
         cmdExportData.Enabled = cBoolTag(cmdExportData.tag)
      Case Add
         cboBudgetYear.Enabled = False
         mskDate.Enabled = True
         cmdCalen.Enabled = True
         grdData.Enabled = True
         
         cmdImportData.Enabled = cBoolTag(cmdImportData.tag)
         cmdExportData.Enabled = False
         
      Case edit
         cboBudgetYear.Enabled = False
         mskDate.Enabled = True
         cmdCalen.Enabled = True
         grdData.Enabled = True
         
         cmdImportData.Enabled = False
         cmdExportData.Enabled = False
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ReCalculateTotalAmount() As Boolean
On Error GoTo ErrHandle
Dim TotalAmtByExp() As Double
Dim TotalAmtByOrg() As Double
Dim TotalAmtAllOrg As Double
Dim lastRow As Integer
Dim iCol As Integer
Dim iRow As Integer

Dim i As Integer

   ReCalculateTotalAmount = False

   ReDim TotalAmtByExp(mCArray.ColumnCount - GRDCOL.C_COUNT) As Double
   ReDim TotalAmtByOrg(mCArray.ItemCount) As Double
   
'Reset Value
   For i = 0 To UBound(TotalAmtByExp)
      TotalAmtByExp(i) = 0#
   Next i
   
   For i = 0 To UBound(TotalAmtByOrg)
      TotalAmtByOrg(i) = 0#
   Next i
   
   TotalAmtAllOrg = 0#

'Sum Amount
   For iRow = 1 To (mCArray.ItemCount - 1)
      For iCol = 1 To (mCArray.ColumnCount - GRDCOL.C_COUNT - ENDGRD.C_COUNT)
         TotalAmtByExp(iCol) = TotalAmtByExp(iCol) + Unformat_Money(mCArray(iRow, (iCol + GRDCOL.C_COUNT - 1)))
         TotalAmtByOrg(iRow) = TotalAmtByOrg(iRow) + Unformat_Money(mCArray(iRow, (iCol + GRDCOL.C_COUNT - 1)))
      Next iCol
      
      TotalAmtAllOrg = TotalAmtAllOrg + TotalAmtByOrg(iRow)
   Next iRow
  
   lastRow = mCArray.ItemCount
   
   For iCol = GRDCOL.C_COUNT To mCArray.ColumnCount
      mCArray(lastRow, iCol - 1) = Format_Money(str(TotalAmtByExp(iCol - GRDCOL.C_COUNT)))
   Next iCol
   
   For iRow = 1 To mCArray.ItemCount
      mCArray(iRow, GRDCOL.C_ORG_TOTAL_AMT) = Format_Money(str(TotalAmtByOrg(iRow)))
   Next iRow
   
   mCArray(lastRow, GRDCOL.C_ORG_TOTAL_AMT) = Format_Money(str(TotalAmtAllOrg))
   
   For i = 1 To mCArray.ItemCount
      If i Mod 2 = 0 Then
         mCArray(i, GRDCOL.C_ROW_FLAG) = EVEN_ROW
      Else
         mCArray(i, GRDCOL.C_ROW_FLAG) = ODD_ROW
      End If
   Next i

   mCGridEX.Rebind

   ReCalculateTotalAmount = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ReCalculateTotalAmount")
   Err.Raise gErrhandler.LastErrNo, "ReCalculateTotalAmount", gErrhandler.LastErrMsg
End Function

Private Sub SetDetailMode(Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case (Mode)
      Case initial
         cmdAddDetail.Enabled = False
         cmdEditDetail.Enabled = False
         cmdDeleteDetail.Enabled = False
      Case Ready
         cmdAddDetail.Enabled = True
         cmdEditDetail.Enabled = True
         cmdDeleteDetail.Enabled = True
      Case Add
         cmdAddDetail.Enabled = True
         cmdEditDetail.Enabled = False
         cmdDeleteDetail.Enabled = False
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailMode", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField(Optional ByVal ExceptBudgetYear As Boolean = True)
On Error GoTo ErrHandle

'CboBudgetYear
   If Not ExceptBudgetYear Then
      If cboBudgetYear.ListCount > 0 Then
         cboBudgetYear.listindex = 0
      Else
         cboBudgetYear.listindex = -1
      End If
   End If

'GrdData
   mCArray.Clear
   mCGridEX.Rebind
   mskDate.text = gConstMskDate

'->>>
   txtCreateUser.text = ""
   txtCreateDate.text = ""
   txtUpdateUser.text = ""
   txtUpdateDate.text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function InitDynamicGrid(Optional ByVal ExpCode As String, _
                                 Optional ByVal ExpName As String, _
                                 Optional ByVal ExpItemCnt As Integer) As Boolean
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Dim i As Integer

Dim sEXPNAME As String
Dim lExpName As Long

Dim sExpCode As String
Dim lExpCode As Long

Dim bNoExpData As Boolean
Dim fmtCon As JSFmtCondition


InitDynamicGrid = False

Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CENTER_BUDGET_ID", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_ID", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงาน", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินรวม", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ROW_FLAG", 0, jgexAlignRight, , , False)

   If clsExpDat.DataCount = 0 Then
      bNoExpData = True
      If Not mFirstLoad Then GoTo NOT_CREATE_EXP_COLUMN
      MsgBox "ไม่พบรายการค่าใช้จ่ายของปีงบประมาณ " & cboBudgetYear.text & " กรุณาจัดทำ รายการค่าใช้จ่ายก่อน", _
             vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo NOT_CREATE_EXP_COLUMN
   End If

   If (ExpCode <> "" And ExpName <> "" And ExpItemCnt <> 0) Then
      lExpName = 1
   
      For i = 0 To ExpItemCnt - 1
         sEXPNAME = GetParam(ExpName, lExpName, blnEOF)
         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, sEXPNAME, 3, jgexAlignRight)
      Next i
   Else
      For i = 0 To clsExpDat.DataCount - 1
         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, clsExpDat.EXP_NAME(i), 3, jgexAlignRight)
      Next i
   End If
   
NOT_CREATE_EXP_COLUMN:

   m_TotalWidth = 9
   
   If clsExpDat.DataCount > 6 Then
      m_TotalWidth = m_TotalWidth + 18
   ElseIf clsExpDat.DataCount > 0 Then
      m_TotalWidth = m_TotalWidth + (clsExpDat.DataCount * 3)
   Else
   End If
   

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.init(GRDCOL.C_COUNT + (IIf(ExpItemCnt = 0, clsExpDat.DataCount, ExpItemCnt)) + END_GRDCOL_CNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   If (ExpCode <> "" And ExpName <> "" And ExpItemCnt <> 0) Then
      lExpCode = 1
      For i = GRDCOL.C_COUNT + 1 To grdData.Columns.count
         sExpCode = GetParam(ExpCode, lExpCode, blnEOF)
         grdData.Columns(i).tag = sExpCode
      Next i
   Else
      lExpCode = 0
      ReDim mBudgetType(grdData.Columns.count) As String
      ReDim mExpGroupID(grdData.Columns.count) As String
      ReDim mExpGroupName(grdData.Columns.count) As String
      ReDim mFromMisFlag(grdData.Columns.count) As String
      
      For i = GRDCOL.C_COUNT + 1 To grdData.Columns.count
         sExpCode = clsExpDat.EXP_CODE(CInt(lExpCode))
         grdData.Columns(i).tag = sExpCode
         mBudgetType(i) = clsExpDat.EXP_BUDGET_TYPE(CInt(lExpCode))
         mExpGroupID(i) = clsExpDat.EXP_GROUP_ID(CInt(lExpCode))
         mExpGroupName(i) = clsExpDat.EXP_GROUP_NAME(CInt(lExpCode))
         mFromMisFlag(i) = clsExpDat.EXP_FROM_MIS_FLAG(CInt(lExpCode))
         lExpCode = lExpCode + 1
      Next i
   End If

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
   grdData.FrozenColumns = 3
   grdData.FrozenColumns = 4
   
   Set fmtCon = grdData.FmtConditions.Add(GRDCOL.C_ROW_FLAG + 1, jgexEqual, EVEN_ROW)
   fmtCon.FormatStyle.BackColor = &HBFFFFF

If bNoExpData Then GoTo BEFORE_EXIT

InitDynamicGrid = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Function

Private Function EXPItemsCounter(ByVal iRow As Integer, _
                                 Optional ByVal startCol As Integer = GRDCOL.C_COUNT, _
                                 Optional ByVal endCol As Integer = 0) As Integer
On Error GoTo ErrHandle
Dim i As Integer
Dim Cnt As Integer

   If endCol = 0 Then endCol = mCArray.ColumnCount - ENDGRD.C_COUNT - 1

   For i = startCol To endCol
      If Unformat_Money(mCArray(iRow, i)) <> 0 Then Cnt = Cnt + 1
   Next i
   
   EXPItemsCounter = Cnt

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EXPCounter")
   Err.Raise gErrhandler.LastErrNo, "EXPCounter", gErrhandler.LastErrMsg
End Function

Private Function UpdateToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowIndex As Long
Dim ColIndex As Long
Dim ExpColIndex As Long
Dim sServiceName As String

Dim inORGCount As String

'-> In Loop [i]
Dim inORGID As String
Dim inTotalAmt As String
Dim inEXPCount As String

'-> In Loop [j]
Dim inBudgetType As String
Dim inEXPID As String
Dim inEXPAmt As String

'-> Service Array Index
Dim ArrColIndex As Integer
Dim strRow As String

UpdateToDB = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   sServiceName = "A1_UpdCenterBudget"
      
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT
   
   inORGCount = IIf(mCArray.ItemCount = 0, 0, mCArray.ItemCount - 1)
   
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_COUNT", inORGCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID_OPERATE", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   
   For RowIndex = 1 To mCArray.ItemCount - 1 'Minus Total Row
   
      inORGID = mCArray(RowIndex, GRDCOL.C_ORG_ID)
      inTotalAmt = Unformat_Money(mCArray(RowIndex, GRDCOL.C_ORG_TOTAL_AMT))
      inEXPCount = Trim$(str$(EXPItemsCounter(RowIndex)))
      
      If Not SASDAddVar_Array(gSaSc, pSASD, "ORG_ID", inORGID, RowIndex - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "BUDGET_DATE", DateDMY2YMD(mskDate.text), RowIndex - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "TOTAL_AMT", inTotalAmt, RowIndex - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_COUNT", inEXPCount, RowIndex - 1) Then GoTo BEFORE_EXIT
      
      mBudgetTypeParamIndex = 1
      ArrColIndex = 0
      mlngPipeMExpID = 1
      For ColIndex = GRDCOL.C_COUNT To mCArray.ColumnCount - ENDGRD.C_COUNT - 1 'Start With 0

         inEXPAmt = Unformat_Money(mCArray(RowIndex, ColIndex))
         
         If val(inEXPAmt) = 0 Then
            inBudgetType = GetParam(mBudgetTypeInRowPipe, mBudgetTypeParamIndex, blnEOF)
            GoTo NEXT_LOOP
         End If
         
         inBudgetType = GetParam(mBudgetTypeInRowPipe, mBudgetTypeParamIndex, blnEOF)
         inEXPID = clsExpDat.EXP_ID(ColIndex - GRDCOL.C_COUNT) 'GetParam(mPipeMExpID, mlngPipeMExpID, blnEOF) 'grdData.Columns(ColIndex + 1).Tag
         
         strRow = Trim$(str$(RowIndex - 1))

         If Not SASDAddVar_Array_2D(gSaSc, pSASD, "BUDGET_TYPE", inBudgetType, RowIndex - 1, ArrColIndex) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array_2D(gSaSc, pSASD, "EXP_ID", inEXPID, RowIndex - 1, ArrColIndex) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array_2D(gSaSc, pSASD, "EXP_AMT", inEXPAmt, RowIndex - 1, ArrColIndex) Then GoTo BEFORE_EXIT
      
         ArrColIndex = ArrColIndex + 1
NEXT_LOOP:
         
      Next ColIndex
   Next RowIndex
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
UpdateToDB = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateToDB")
   Err.Raise gErrhandler.LastErrNo, "UpdateToDB", gErrhandler.LastErrMsg
End Function

Private Function DeleteToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowIndex As Long
Dim ColIndex As Long
Dim ExpColIndex As Long
Dim sServiceName As String

Dim inORGCount As String

'-> In Loop [i]
Dim inORGID As String
Dim inTotalAmt As String
Dim inEXPCount As String

'-> In Loop [j]
Dim inBudgetType As String
Dim inEXPID As String
Dim inEXPAmt As String

'-> Service Array Index
Dim ArrColIndex As Integer
Dim strRow As String

DeleteToDB = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   sServiceName = "A1_UpdCenterBudget"
      
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT
   
   inORGCount = 0
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_COUNT", inORGCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID_OPERATE", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   
   For RowIndex = 1 To mCArray.ItemCount - 1 'Minus Total Row
   
      inORGID = mCArray(RowIndex, GRDCOL.C_ORG_ID)
      inTotalAmt = Unformat_Money(mCArray(RowIndex, GRDCOL.C_ORG_TOTAL_AMT))
      inEXPCount = Trim$(str$(EXPItemsCounter(RowIndex)))
      
      If Not SASDAddVar_Array(gSaSc, pSASD, "ORG_ID", inORGID, RowIndex - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "TOTAL_AMT", inTotalAmt, RowIndex - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_COUNT", inEXPCount, RowIndex - 1) Then GoTo BEFORE_EXIT
      
      mBudgetTypeParamIndex = 1
      ArrColIndex = 0
      mlngPipeMExpID = 1
      For ColIndex = GRDCOL.C_COUNT To mCArray.ColumnCount - ENDGRD.C_COUNT - 1 'Start With 0

         inEXPAmt = Unformat_Money(mCArray(RowIndex, ColIndex))
         
         If val(inEXPAmt) = 0 Then
            inBudgetType = GetParam(mBudgetTypeInRowPipe, mBudgetTypeParamIndex, blnEOF)
            GoTo NEXT_LOOP
         End If
         
         inBudgetType = GetParam(mBudgetTypeInRowPipe, mBudgetTypeParamIndex, blnEOF)
         inEXPID = clsExpDat.EXP_ID(ColIndex - GRDCOL.C_COUNT) 'GetParam(mPipeMExpID, mlngPipeMExpID, blnEOF) 'grdData.Columns(ColIndex + 1).Tag
         
         strRow = Trim$(str$(RowIndex - 1))

         If Not SASDAddVar_Array_2D(gSaSc, pSASD, "BUDGET_TYPE", inBudgetType, RowIndex - 1, ArrColIndex) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array_2D(gSaSc, pSASD, "EXP_ID", inEXPID, RowIndex - 1, ArrColIndex) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array_2D(gSaSc, pSASD, "EXP_AMT", inEXPAmt, RowIndex - 1, ArrColIndex) Then GoTo BEFORE_EXIT
      
         ArrColIndex = ArrColIndex + 1
NEXT_LOOP:
         
      Next ColIndex
   Next RowIndex
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
DeleteToDB = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteToDB")
   Err.Raise gErrhandler.LastErrNo, "DeleteToDB", gErrhandler.LastErrMsg
End Function


Private Function InsertToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowIndex As Long
Dim ColIndex As Long
Dim ExpColIndex As Long
Dim sServiceName As String

Dim inORGCount As String
Dim inSendDate As String

'-> In Loop [i]
Dim inORGID As String
Dim inTotalAmt As String
Dim inEXPCount As String

'-> In Loop [j]
Dim inBudgetType As String
Dim inEXPID As String
Dim inEXPAmt As String

'-> Service Array Index
Dim iArrIndex As Integer
Dim strRow As String

Dim ArrColIndex As Integer

InsertToDB = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   sServiceName = "A1_InsCenterBudget"

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", cboBudgetYear.text) Then GoTo BEFORE_EXIT
   
   inORGCount = mCArray.ItemCount - 1
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_COUNT", inORGCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID_OPERATE", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   
   For RowIndex = 1 To mCArray.ItemCount 'Minus Total Row
   
      inORGID = mCArray(RowIndex, GRDCOL.C_ORG_ID)
      inTotalAmt = Unformat_Money(mCArray(RowIndex, GRDCOL.C_ORG_TOTAL_AMT))
      inEXPCount = Trim$(str$(EXPItemsCounter(RowIndex)))
      
      If Not SASDAddVar_Array(gSaSc, pSASD, "ORG_ID", inORGID, RowIndex - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "TOTAL_AMT", inTotalAmt, RowIndex - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "BUDGET_DATE", DateDMY2YMD(mskDate.text), RowIndex - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_COUNT", inEXPCount, RowIndex - 1) Then GoTo BEFORE_EXIT
      
      mBudgetTypeParamIndex = 1
      mlngPipeMExpID = 1
      ArrColIndex = 0
      For ColIndex = GRDCOL.C_COUNT To mCArray.ColumnCount - 1 'Start With 0

         inEXPAmt = Unformat_Money(mCArray(RowIndex, ColIndex))
         
         If val(inEXPAmt) = 0 Then
            inBudgetType = GetParam(mBudgetTypeInRowPipe, mBudgetTypeParamIndex, blnEOF)
            GoTo NEXT_LOOP
         End If
         
         inBudgetType = GetParam(mBudgetTypeInRowPipe, mBudgetTypeParamIndex, blnEOF)
         inEXPID = clsExpDat.EXP_ID(ColIndex - GRDCOL.C_COUNT) 'GetParam(mPipeMExpID, mlngPipeMExpID, blnEOF) 'grdData.Columns(ColIndex + 1).Tag
         
         strRow = Trim$(str$(RowIndex - 1))

         If Not SASDAddVar_Array_2D(gSaSc, pSASD, "BUDGET_TYPE", inBudgetType, RowIndex - 1, ArrColIndex) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array_2D(gSaSc, pSASD, "EXP_ID", inEXPID, RowIndex - 1, ArrColIndex) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array_2D(gSaSc, pSASD, "EXP_AMT", inEXPAmt, RowIndex - 1, ArrColIndex) Then GoTo BEFORE_EXIT
      
         ArrColIndex = ArrColIndex + 1
NEXT_LOOP:
         
      Next ColIndex
   Next RowIndex
   
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
         
InsertToDB = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertToDB")
   Err.Raise gErrhandler.LastErrNo, "InsertToDB", gErrhandler.LastErrMsg
End Function

Private Function FoundTextInCbo(ByVal pCbo As ComboBox, ByVal pStr As String) As Boolean
On Error GoTo ErrHandle
Dim i As Integer

FoundTextInCbo = False

   For i = 0 To pCbo.ListCount
      If (pCbo.List(i) = pStr) Then
         FoundTextInCbo = True
         GoTo BEFORE_EXIT
      End If
   Next i

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FindTextInCbo")
   Err.Raise gErrhandler.LastErrNo, "FindTextInCbo", gErrhandler.LastErrMsg
End Function

Private Sub FillData()
On Error GoTo ErrHandle
Dim DataColCnt As Integer

   If grdData.row <= 0 Then GoTo BEFORE_EXIT
   
DataColCnt = mCArray.ColumnCount
   
   txtUpdateDate.text = ThaiDate(mCArray(grdData.row, DataColCnt - 1)): DataColCnt = DataColCnt - 1
   txtUpdateUser.text = mCArray(grdData.row, DataColCnt - 1): DataColCnt = DataColCnt - 1
   txtCreateDate.text = ThaiDate(mCArray(grdData.row, DataColCnt - 1)): DataColCnt = DataColCnt - 1
   txtCreateUser.text = mCArray(grdData.row, DataColCnt - 1): DataColCnt = DataColCnt - 1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Function LoadCenterBudgetData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim pDataDetail() As String
Dim i As Long

Dim row As Integer
Dim ExpCol As Integer

Dim MColCnt As String
Dim MRowCnt As String

Dim DRowCnt As String
Dim DColCnt As String

Dim sBudgetYear As String
Dim sSendNo As String

Dim sServiceName As String

Dim M_ExpCode As String
Dim D_ExpCode As String

Dim DynamicCol As Integer

Dim clsDtl As clsPipeData
Dim clsMas As clsPipeData

Dim CurrOrgID As String
Dim LastOrgID As String
   
Dim CurrCenterID As String
Dim CurrOrgName As String
Dim CurrOrgCode As String
Dim CurrTotalAmt As String
   
Dim CurrCreateUser As String
Dim CurrCreateDate As String
Dim CurrUpdateUser As String
Dim CurrUpdateDate As String

'Variable of Master EXP_DATA by Budget_year
Dim out_exp_code_fr_master As String
Dim lng_exp_code_fr_master As Long

'Variable of Detail EXP_DATA by ORG_ID
Dim out_budget_type As String

Dim out_exp_name As String

Dim pTotalAmt() As Double

LoadCenterBudgetData = False

   mCArray.Clear
   mCGridEX.Rebind

   sServiceName = "A1_GetCenterBudget"
   
   sBudgetYear = cboBudgetYear.text
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, pSASD) Then GoTo BEFORE_EXIT

'HEADER DATA ------------>
   If (cboBudgetYear.text = "") Then
      sBudgetYear = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
      If Not sBudgetYear = "" Then
         cboBudgetYear.text = sBudgetYear
      Else
         GoTo BEFORE_EXIT
      End If
   End If
   
   MColCnt = SASDGetValue(gSaSc, rcode, "MCOL_CNT")
   MRowCnt = SASDGetValue(gSaSc, rcode, "MROW_CNT") 'Counter of EXP_ITEM
   
   If val(MRowCnt) = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   
'Keep Master Data in ClspipeData
   Set clsMas = New clsPipeData
   Call clsMas.init(gSaSc, columnpipe, MRowCnt, MASSEQ.MS_MASTER_COUNT, rcode)
   Call clsMas.SetValue(MASSEQ.MS_EXP_CODE, "M_EXP_CODE")
   Call clsMas.SetValue(MASSEQ.MS_EXP_NAME, "M_EXP_NAME")
   Call clsMas.SetValue(MASSEQ.MS_BUDGET_TYPE, "M_BUDGET_TYPE")
   
'Redraw grid Everytime after LoadBranch Data
   out_exp_code_fr_master = SASDGetValue(gSaSc, rcode, "M_EXP_CODE")
   mPipeMExpID = SASDGetValue(gSaSc, rcode, "M_EXP_ID")
   out_exp_name = SASDGetValue(gSaSc, rcode, "M_EXP_NAME")
   lng_exp_code_fr_master = 1
   
   If Not InitDynamicGrid(out_exp_code_fr_master, out_exp_name, val(MRowCnt)) Then GoTo BEFORE_EXIT
   
'DETAIL PART ------------>
   DRowCnt = SASDGetValue(gSaSc, rcode, "DROW_CNT")
   DColCnt = SASDGetValue(gSaSc, rcode, "DCOL_CNT")
   
   mBudgetTypeInRowPipe = SASDGetValue(gSaSc, rcode, "M_BUDGET_TYPE")
   
   For i = (GRDCOL.C_COUNT + 1) To grdData.Columns.count 'ADD EXP_CODE in Columns Tag
      grdData.Columns(i).tag = clsMas.GetValue(MASSEQ.MS_EXP_CODE)
   Next i
   
   mskDate.text = gConstMskDate
   If val(DRowCnt) = 0 And val(MRowCnt) = 0 Then
      LoadCenterBudgetData = True
      GoTo BEFORE_EXIT
   ElseIf val(DRowCnt) = 0 Then
      LoadCenterBudgetData = False
      GoTo BEFORE_EXIT
   End If
      
   'Receive Grid Data
   Set clsDtl = New clsPipeData
   Call clsDtl.init(gSaSc, columnpipe, DRowCnt, DTLSEQ.DS_COUNT, rcode)
   Call clsDtl.SetValue(DTLSEQ.DS_CENTER_BUDGET_ID, "CENTER_BUDGET_ID")
   Call clsDtl.SetValue(DTLSEQ.DS_ORG_ID, "ORG_ID")
   Call clsDtl.SetValue(DTLSEQ.DS_ORG_FULLCODE, "ORG_FULLCODE")
   Call clsDtl.SetValue(DTLSEQ.DS_ORG_NAME, "ORG_NAME")
   Call clsDtl.SetValue(DTLSEQ.DS_BUDGET_DATE, "BUDGET_DATE")
   Call clsDtl.SetValue(DTLSEQ.DS_TOTAL_AMT, "TOTAL_AMT")
   Call clsDtl.SetValue(DTLSEQ.DS_EXP_CODE, "EXP_CODE")
   Call clsDtl.SetValue(DTLSEQ.DS_EXP_AMT, "EXP_AMT")
   
   Call clsDtl.SetValue(DTLSEQ.DS_CRE_USER, "CREATE_USER")
   Call clsDtl.SetValue(DTLSEQ.DS_CRE_DATE, "CREATE_DATETIME")
   Call clsDtl.SetValue(DTLSEQ.DS_UPD_USER, "UPDATE_USER")
   Call clsDtl.SetValue(DTLSEQ.DS_UPD_DATE, "UPDATE_DATETIME")
   
   ReDim pTotalAmt(val(MRowCnt) + 1) As Double '+1 คือ จำนวนเงินรวมแต่ละประเภทค่าใช้จ่าย
   ReDim pDataDetail(GRDCOL.C_COUNT + val(MRowCnt) + END_GRDCOL_CNT) As String
   
   For row = 0 To (val(DRowCnt) - 1)
      If row = 0 Then
         D_ExpCode = clsDtl.GetValue(DTLSEQ.DS_EXP_CODE)
         pDataDetail(GRDCOL.C_CEN_BUDGET_ID) = clsDtl.GetValue(DTLSEQ.DS_CENTER_BUDGET_ID)
         pDataDetail(GRDCOL.C_ORG_ID) = clsDtl.GetValue(DTLSEQ.DS_ORG_ID)
         pDataDetail(GRDCOL.C_ORG_CODE_NAME) = Format_OrgAddress(clsDtl.GetValue(DTLSEQ.DS_ORG_FULLCODE)) & _
                                               Space(2) & _
                                               clsDtl.GetValue(DTLSEQ.DS_ORG_NAME)
         pDataDetail(GRDCOL.C_ORG_TOTAL_AMT) = Format_Money(clsDtl.GetValue(DTLSEQ.DS_TOTAL_AMT))
         CurrOrgID = pDataDetail(GRDCOL.C_ORG_ID)
         
         pDataDetail(GRDCOL.C_COUNT + val(MRowCnt) + ENDGRD.C_CREATE_USER) = _
                                       clsDtl.GetValue(DTLSEQ.DS_CRE_USER)
         pDataDetail(GRDCOL.C_COUNT + val(MRowCnt) + ENDGRD.C_CREATE_DATE) = _
                                       clsDtl.GetValue(DTLSEQ.DS_CRE_DATE)
         pDataDetail(GRDCOL.C_COUNT + val(MRowCnt) + ENDGRD.C_UPDATE_USER) = _
                                       clsDtl.GetValue(DTLSEQ.DS_UPD_USER)
         pDataDetail(GRDCOL.C_COUNT + val(MRowCnt) + ENDGRD.C_UPDATE_DATE) = _
                                       clsDtl.GetValue(DTLSEQ.DS_UPD_DATE)
      Else
         pDataDetail(GRDCOL.C_CEN_BUDGET_ID) = CurrCenterID
         pDataDetail(GRDCOL.C_ORG_ID) = CurrOrgID
         pDataDetail(GRDCOL.C_ORG_CODE_NAME) = Format_OrgAddress(CurrOrgCode) & Space(3) & CurrOrgName
         pDataDetail(GRDCOL.C_ORG_TOTAL_AMT) = Format_Money(CurrTotalAmt)
         
         pDataDetail(GRDCOL.C_COUNT + val(MRowCnt) + ENDGRD.C_CREATE_USER) = CurrCreateUser
         pDataDetail(GRDCOL.C_COUNT + val(MRowCnt) + ENDGRD.C_CREATE_DATE) = CurrCreateDate
         pDataDetail(GRDCOL.C_COUNT + val(MRowCnt) + ENDGRD.C_UPDATE_USER) = CurrUpdateUser
         pDataDetail(GRDCOL.C_COUNT + val(MRowCnt) + ENDGRD.C_UPDATE_DATE) = CurrUpdateDate
      End If
      
      LastOrgID = pDataDetail(GRDCOL.C_ORG_ID)
      
      pTotalAmt(COL_TOTAL_AMT) = pTotalAmt(COL_TOTAL_AMT) + val(Unformat_Money(pDataDetail(GRDCOL.C_ORG_TOTAL_AMT)))

      DynamicCol = GRDCOL.C_COUNT
      For ExpCol = 0 To (val(MRowCnt) - 1) ' Continue Count From HeaderGrid
         M_ExpCode = GetParam(out_exp_code_fr_master, lng_exp_code_fr_master, blnEOF)
         
         If M_ExpCode = D_ExpCode And LastOrgID = CurrOrgID Then
            pDataDetail(DynamicCol) = Format_Money(clsDtl.GetValue(DTLSEQ.DS_EXP_AMT))
            
            CurrCenterID = clsDtl.GetValue(DTLSEQ.DS_CENTER_BUDGET_ID)
            CurrOrgID = clsDtl.GetValue(DTLSEQ.DS_ORG_ID)
            CurrOrgCode = clsDtl.GetValue(DTLSEQ.DS_ORG_FULLCODE)
            CurrOrgName = clsDtl.GetValue(DTLSEQ.DS_ORG_NAME)
            CurrTotalAmt = clsDtl.GetValue(DTLSEQ.DS_TOTAL_AMT)
            
            CurrCreateUser = clsDtl.GetValue(DTLSEQ.DS_CRE_USER)
            CurrCreateDate = clsDtl.GetValue(DTLSEQ.DS_CRE_DATE)
            CurrUpdateUser = clsDtl.GetValue(DTLSEQ.DS_UPD_USER)
            CurrUpdateDate = clsDtl.GetValue(DTLSEQ.DS_UPD_DATE)

            D_ExpCode = clsDtl.GetValue(DTLSEQ.DS_EXP_CODE)
            
            If LastOrgID = CurrOrgID Then
               row = row + 1 'Shift i Loop
            End If
         Else
            pDataDetail(DynamicCol) = Format_Money("0")
         End If
         
         pTotalAmt(DynamicCol - (GRDCOL.C_COUNT - 1)) = pTotalAmt(DynamicCol - (GRDCOL.C_COUNT - 1)) + val(Unformat_Money(pDataDetail(DynamicCol)))
         DynamicCol = DynamicCol + 1 'Next Column
      Next ExpCol

      lng_exp_code_fr_master = 1 'Reset EXP_CODE from Master
            
      mCArray.Add pDataDetail

      mskDate.text = ThaiDate(clsDtl.GetValue(DTLSEQ.DS_BUDGET_DATE))
   Next row
   
   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   'pDataDetail(GRDCOL.C_ORG_ID) = ""
   ReDim pDataDetail(GRDCOL.C_COUNT + val(MRowCnt) + ENDGRD.C_COUNT) As String
   
   pDataDetail(GRDCOL.C_ORG_CODE_NAME) = SetGridTextAlign("รวม", grdData.Columns(GRDCOL.C_ORG_CODE_NAME + 1).Width, GRID_TEXT_ALIGN_CENTER)
   pDataDetail(GRDCOL.C_ORG_TOTAL_AMT) = Format_Money(str$(pTotalAmt(COL_TOTAL_AMT)))
   'Loops
   For i = 1 To MRowCnt 'Included Column -> "จำนวนเงินรวม"
      pDataDetail(GRDCOL.C_COUNT + (i - 1)) = Format_Money(str$(pTotalAmt(i)))
   Next i
   
   mCArray.Add pDataDetail ' บรรทัดสุดท้าย "รวม"
   
   For i = 1 To mCArray.ItemCount
      If i Mod 2 = 0 Then
         mCArray(i, GRDCOL.C_ROW_FLAG) = EVEN_ROW
      Else
         mCArray(i, GRDCOL.C_ROW_FLAG) = ODD_ROW
      End If
   Next i

   mCGridEX.Rebind

NOT_FOUND_DTL:

LoadCenterBudgetData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadCenterBudgetData")
   Err.Raise gErrhandler.LastErrNo, "LoadCenterBudgetData", gErrhandler.LastErrMsg
End Function

Private Function SetGridTextAlign(text As String, ColumnWidth As Integer, AlignStyle As Integer) As String
On Error GoTo ErrHandle
Dim WidthPerLetter As Integer
Dim SpaceTime As Integer
WidthPerLetter = 95 'Twip // Adjusted

   SpaceTime = Round((ColumnWidth - (Len(text) * WidthPerLetter)), 0) / WidthPerLetter
   
   Select Case (AlignStyle)
      Case GRID_TEXT_ALIGN_CENTER: 'Center
         SetGridTextAlign = Space(SpaceTime) + text
      Case GRID_TEXT_ALIGN_LEFT: 'left
         SetGridTextAlign = text
      Case GRID_TEXT_ALIGN_RIGHT: 'Right
         SetGridTextAlign = Space(SpaceTime) + Space(SpaceTime) + text
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetGridRowAlign")
   Err.Raise gErrhandler.LastErrNo, "SetGridRowAlign", gErrhandler.LastErrMsg
End Function

Private Function ValidateCenterData() As Boolean
On Error GoTo ErrHandle

ValidateCenterData = False

   If cboBudgetYear.text > gUser.Default_Budget_Year + 1 Then
      Call GetResMsg(0, "ไม่สามารถทำรายการจัดสรรเงินงบประมาณหน่วยงานส่วนกลางได้ เนื่องจากยังไม่ถึงปีงบประมาณ " & cboBudgetYear.text, , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboBudgetYear.Visible = True And cboBudgetYear.Enabled = True Then
         cboBudgetYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not (MainMode = edit And grdData.ItemCount <= 0) Then
      If Not Validate_Date(mskDate.text, True, , lblDate.Caption) Then
         mLock.UnlockUI
         If mskDate.Visible And mskDate.Enabled Then mskDate.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If MainMode = Add Then
      If grdData.ItemCount <= 0 Then
         Call GetResMsg(0, GetMsg(Missing_Data, " จัดสรรเงินงบประมาณส่วนกลาง "), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cmdAddDetail.Visible = True And cmdAddDetail.Enabled = True Then
            cmdAddDetail.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

ValidateCenterData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateBranchData")
   Err.Raise gErrhandler.LastErrNo, "ValidateBranchData", gErrhandler.LastErrMsg
End Function

'##################################################################
'#                                                                #
'#                      CONTROL EVENT ZONE                        #
'#                                                                #
'##################################################################

'------------------- TOP CONTROL -------------------

Private Function cboBudgetYearJob() As Boolean
On Error GoTo ErrHandle

   Call ClearField(True)
   
   Call clsExpItem.init("", cboBudgetYear.text, Exp_All)
   Call clsExpDat.Initialize
   Call clsExpItem.LoadData_ExpenseData(clsExpDat)

   If Not InitDynamicGrid Then
      MainMode = initial
      DetailMode = initial
      
      Call SetMode(Me, MainMode)
      Call SetLocalMode(MainMode)
      Call SetDetailMode(DetailMode)
      
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadCenterBudgetData Then
      MainMode = initial
      DetailMode = initial
   Else
      MainMode = Ready
      DetailMode = initial
      Call FillData
   End If
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYearJob")
   Err.Raise gErrhandler.LastErrNo, "cboBudgetYearJob", gErrhandler.LastErrMsg
End Function

Private Sub cboBudgetYear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call cboBudgetYearJob

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBudgetYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call cboBudgetYearJob

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'------------------ BUTTOM CONTROL ------------------

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   Call ClearField

   MainMode = Add
   DetailMode = Add

   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)
   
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

   If MsgBox(GetMsg(Delete_Data_Confirm, " ข้อมูลจัดสรรเงินโอนขายบิล "), _
            vbYesNo + vbQuestion + vbDefaultButton2, _
            MSG_TITLE_QUESTION) = vbNo _
            Then GoTo BEFORE_EXIT
   
   If Not DeleteToDB Then GoTo BEFORE_EXIT
   
   Call ClearField
   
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

Private Sub cmdCalen_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate)
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate.Enabled Then mskDate.SetFocus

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

Private Sub cmdDeleteDetail_Click()
On Error GoTo ErrHandle

   Dim i As Long
   Dim strAlert As String
   
   If grdData.ItemCount <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   strAlert = " ของหน่วยงาน " & mCArray(grdData.row, GRDCOL.C_ORG_CODE_NAME) & " "
   If MsgBox(GetMsg(Delete_Data_Confirm, strAlert), _
            vbYesNo + vbQuestion + vbDefaultButton2, _
            MSG_TITLE_QUESTION) = vbNo _
            Then GoTo BEFORE_EXIT

   If Not (grdData.row < 0) And Not (grdData.row > grdData.ItemCount - 1) Then
      mCArray.Remove (grdData.row)
   End If
   
   If Trim$(mCArray(1, GRDCOL.C_ORG_CODE_NAME)) = "รวม" Then
      mCArray.Clear
   End If
   
   For i = 1 To mCArray.ItemCount
      If i Mod 2 = 0 Then
         mCArray(i, GRDCOL.C_ROW_FLAG) = EVEN_ROW
      Else
         mCArray(i, GRDCOL.C_ROW_FLAG) = ODD_ROW
      End If
   Next i
      
   Call ReCalculateTotalAmount
   
   If grdData.ItemCount > 0 Then
      DetailMode = Ready
   Else
      DetailMode = Add
   End If
   
   Call SetDetailMode(DetailMode)
   mLock.UnlockUI
   If cmdAddDetail.Visible And cmdAddDetail.Enabled And DetailMode = Add Then cmdAddDetail.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   MainMode = edit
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

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
   Dim frm As frmACCS133a
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS133a
   
   frm.P_ORG_ID = mCArray(grdData.row, GRDCOL.C_ORG_ID)
   frm.P_ORG_CODE = Mid$(mCArray(grdData.row, GRDCOL.C_ORG_CODE_NAME), 1, 6)
   frm.P_BUDGET_YEAR = cboBudgetYear.text
   frm.P_FROM_PAGE = SCREEN_ID
   frm.P_PAGE_MODE = "EDIT"
   frm.P_TITLE_NAME = "ข้อมูลรายการ จัดสรรเงินงบประมาณส่วนกลาง ตามหน่วยงาน"
   frm.Show vbModal
   
   If grdData.ItemCount > 0 Then
      DetailMode = Ready
   Else
      DetailMode = Add
   End If
   
   Call SetDetailMode(DetailMode)

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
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

   If Not ValidateCenterData Then GoTo BEFORE_EXIT

   If MainMode = edit Then
      If Not UpdateToDB Then GoTo BEFORE_EXIT
   ElseIf MainMode = Add Then
      If Not InsertToDB Then GoTo BEFORE_EXIT
   End If
   
   If Not LoadCenterBudgetData Then
      MainMode = initial
      DetailMode = initial
   Else
      MainMode = Ready
      DetailMode = initial
      Call FillData
   End If
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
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
      Call ClearField
      MainMode = initial
   ElseIf MainMode = edit Then
      MainMode = Ready
      If Not LoadCenterBudgetData Then GoTo BEFORE_EXIT
   End If

   DetailMode = initial
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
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

'---------------- IN FRAME CONTROL ----------------

Private Sub cmdExportData_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frmExport As frmACCS115Dialog
   Set frmExport = New frmACCS115Dialog
   
   'PrepairData
   Dim sColumnTag() As String
   Dim sColumnCaption() As String
   Dim i As Integer
   Dim sType As String
   
   Dim outArray As CgrdArray
   Set outArray = New CgrdArray

   If Not SelectExportType(sType) Then
      GoTo BEFORE_EXIT
   End If

   If sType = ORG_ROW_TYPE Then
      ReDim sColumnTag(grdData.Columns.count - 1) As String
      ReDim sColumnCaption(grdData.Columns.count - 1) As String
      
      For i = 0 To grdData.Columns.count - 1
         sColumnTag(i) = grdData.Columns(i + 1).tag
         sColumnCaption(i) = grdData.Columns(i + 1).Caption
      Next i
   
      frmExport.P_GRD_DATA = mCArray
   ElseIf sType = ORG_COLUMN_TYPE Then
      ReDim sColumnTag(mCArray.ItemCount) As String
      ReDim sColumnCaption(mCArray.ItemCount) As String

      sColumnCaption(0) = ""
      For i = 1 To mCArray.ItemCount - 1 'minus sum row
         sColumnCaption(i) = mCArray(i, GRDCOL.C_ORG_CODE_NAME)
      Next i
      
      Call ExportOrgColumn(mCArray, outArray)
      frmExport.P_GRD_DATA = outArray
   End If

   frmExport.P_COLUMN_TAG = sColumnTag
   frmExport.P_COLUMN_CAPTION = sColumnCaption
   frmExport.P_EXPORT_TYPE = sType
   frmExport.P_FROM_CENTER_BUDGET = True
   frmExport.P_BUDGET_YEAR = cboBudgetYear.text
   
   frmExport.Show vbModal
   
   If frmExport.isExportSuccess Then
      Call GetResMsg(0, GetMsg(Export_Complete), "", vbInformation, MSG_TITLE_INFORMATION)
   End If
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExportData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdImportData_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frmImport As frmACCS116Dialog
   Set frmImport = New frmACCS116Dialog

   frmImport.P_SET_OWNER = Me
   frmImport.Show vbModal

   If frmImport.P_IMPORTED Then
      If grdData.ItemCount > 0 Then
         DetailMode = Ready
      Else
         DetailMode = Add
      End If
      
      Call SetDetailMode(DetailMode)
   End If

BEFORE_EXIT:
   If Not frmImport Is Nothing Then Set frmImport = Nothing
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdImportData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

' ---------------- Detail Control Button --------------------

Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmACCS133a
   Set frm = New frmACCS133a
   
   frm.P_BUDGET_YEAR = cboBudgetYear.text
   frm.P_FROM_PAGE = SCREEN_ID
   frm.P_PAGE_MODE = "ADD"
   frm.P_TITLE_NAME = "ข้อมูลรายการ จัดสรรเงินงบประมาณส่วนกลาง ตามหน่วยงาน"
   frm.Show vbModal
   
   If grdData.ItemCount > 0 Then
      DetailMode = Ready
   Else
      DetailMode = Add
   End If
   
   Call SetDetailMode(DetailMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'---------- Do EXIT --------------

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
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
      
      Call InitDynamicGrid
      
      If LoadCenterBudgetData Then
         MainMode = Ready
         DetailMode = initial
      End If
      
      Call FillData

      Call SetMode(Me, MainMode)
      Call SetLocalMode(MainMode)
      Call SetDetailMode(DetailMode)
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
   Set clsExpItem = New clsExpense
   Set clsExpDat = New clsExpenseData
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDeleteHide.tag = "DELETE": cmdDeleteHide.Visible = False
   
   cmdImportData.tag = "IMPORT"
   cmdExportData.tag = "EXPORT"
   
   cmdCalen.Picture = LoadResPicture("CALENDAR", 0)

   Call LoadDataCBO_BudgetYear(cboBudgetYear, B_YEARLY_BUDGET)
   Call clsExpItem.init("", cboBudgetYear.text, Exp_All)
   Call clsExpDat.Initialize
   Call clsExpItem.LoadData_ExpenseData(clsExpDat)
   
   Call InitForm_Style(Me, True, True)
   Call InitDynamicGrid
   
   MainMode = initial
   DetailMode = initial
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   Call SetDetailMode(DetailMode)
   
   If Not cboBudgetYear.ListCount > 0 Then
      cmdAdd.Enabled = False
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

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS131 = Nothing
   Set clsExpItem = Nothing
   Set clsExpDat = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################
'#                                                                #
'#                    FORM TRANSCEIVER ZONE                       #
'#                                                                #
'##################################################################

Public Function Tx_GRID_DATA(orgId As String, ByRef OUT_ArrLinkData_RowFormat As CgrdArray) As Boolean
On Error GoTo ErrHandle
Dim i As Integer
Dim row As Integer
Dim pData() As String

Tx_GRID_DATA = False
   
   If mCArray Is Nothing Then GoTo BEFORE_EXIT
   
   row = mCArray.FindItem(GRDCOL.C_ORG_ID, orgId)
   
   If row = 0 Then GoTo BEFORE_EXIT
   Call OUT_ArrLinkData_RowFormat.Clear
   ReDim pData(0 To 2) As String
   
   'Change Column Format to Row Format
   For i = GRDCOL.C_COUNT + 1 To mCArray.ColumnCount - ENDGRD.C_COUNT
   
      If mCArray(row, i - 1) <> "-" Then
         pData(S133_EXP_DATA.E_EXP_CODE) = grdData.Columns(i).tag
         pData(S133_EXP_DATA.E_EXP_NAME) = grdData.Columns(i).Caption
         pData(S133_EXP_DATA.E_EXP_AMT) = mCArray(row, i - 1)
         
         OUT_ArrLinkData_RowFormat.Add pData
      End If
      
   Next i
      
Tx_GRID_DATA = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_P_GET_GRID_DATA")
   Err.Raise gErrhandler.LastErrNo, "PropGet_P_GET_GRID_DATA", gErrhandler.LastErrMsg
End Function

Public Function Rx_GRID_DATA(ByVal orgId As String, _
                             ByVal IN_ArrLinkData_ColFormat As CgrdArray, _
                             Optional ByVal OrgCodeFormated As String, _
                             Optional ByVal OrgName As String) As Boolean
On Error GoTo ErrHandle

Dim RowIndex As Integer
Dim ArrayRowIndex As Integer
Dim GridColIndex As Integer
Dim pData() As String

Dim TotalAmt As Double
Dim i As Long

Rx_GRID_DATA = False

   'Find Data In mCArray
   RowIndex = mCArray.FindItem(GRDCOL.C_ORG_ID, orgId)
   
   If IN_ArrLinkData_ColFormat.ItemCount > (grdData.Columns.count - GRDCOL.C_COUNT) Then
      GoTo BEFORE_EXIT
   End If
   
   If RowIndex = 0 Then
      ReDim pData(grdData.Columns.count + ENDGRD.C_COUNT) As String
      
      pData(GRDCOL.C_ORG_ID) = orgId
      pData(GRDCOL.C_ORG_CODE_NAME) = OrgCodeFormated & " " & OrgName
      
      For ArrayRowIndex = 1 To IN_ArrLinkData_ColFormat.ItemCount
         For GridColIndex = GRDCOL.C_COUNT To mCArray.ColumnCount - ENDGRD.C_COUNT
            If IN_ArrLinkData_ColFormat(ArrayRowIndex, S133_EXP_DATA.E_EXP_CODE) = grdData.Columns(GridColIndex).tag Then
               pData(GridColIndex - 1) = IN_ArrLinkData_ColFormat(ArrayRowIndex, S133_EXP_DATA.E_EXP_AMT)
            End If
         Next GridColIndex
      Next ArrayRowIndex
      
      For GridColIndex = GRDCOL.C_COUNT To mCArray.ColumnCount - ENDGRD.C_COUNT - 1
         TotalAmt = Unformat_Money(pData(GridColIndex))
         If pData(GridColIndex) = "" Then pData(GridColIndex) = "-"
      Next GridColIndex
      
      pData(GRDCOL.C_ORG_TOTAL_AMT) = Format_Money(str(TotalAmt))
      
      mCArray.Add pData
      Call mCArray.MoveRow(mCArray.ItemCount, mCArray.ItemCount - 1)
      
      If Trim$(mCArray(mCArray.ItemCount, GRDCOL.C_ORG_CODE_NAME)) <> "รวม" Then
         For GridColIndex = 0 To grdData.Columns.count - 1
            pData(GridColIndex) = ""
            
            If GridColIndex = GRDCOL.C_ORG_CODE_NAME Then
               pData(GridColIndex) = SetGridTextAlign("รวม", grdData.Columns(GRDCOL.C_ORG_CODE_NAME + 1).Width, 0)
            End If
            
         Next GridColIndex
         mCArray.Add pData
      End If
      
      Call ReCalculateTotalAmount
   Else
   
      For GridColIndex = GRDCOL.C_COUNT To grdData.Columns.count - 1
         mCArray(RowIndex, GridColIndex) = "-"
      Next GridColIndex
         
      For ArrayRowIndex = 1 To IN_ArrLinkData_ColFormat.ItemCount
         For GridColIndex = GRDCOL.C_COUNT To mCArray.ColumnCount
            If IN_ArrLinkData_ColFormat(ArrayRowIndex, S133_EXP_DATA.E_EXP_CODE) <> grdData.Columns(GridColIndex).tag Then GoTo CONTINUE
            
            mCArray(RowIndex, GridColIndex - 1) = Format_Money(Unformat_Money(IN_ArrLinkData_ColFormat(ArrayRowIndex, S133_EXP_DATA.E_EXP_AMT)))
            GoTo INLOOP_BREAK
            
CONTINUE:
         Next GridColIndex
INLOOP_BREAK:
      Next ArrayRowIndex
   End If
   
   
   For i = 1 To mCArray.ItemCount
      If i Mod 2 = 0 Then
         mCArray(i, GRDCOL.C_ROW_FLAG) = EVEN_ROW
      Else
         mCArray(i, GRDCOL.C_ROW_FLAG) = ODD_ROW
      End If
   Next i

   If Not ReCalculateTotalAmount Then GoTo BEFORE_EXIT
   Rx_GRID_DATA = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropLet_P_SET_GRID_DATA")
   Err.Raise gErrhandler.LastErrNo, "PropLet_P_SET_GRID_DATA", gErrhandler.LastErrMsg
End Function

Public Function ChangeBudgetYear(sBudgetYear) As Boolean
On Error GoTo ErrHandle

   If Not FoundTextInCbo(cboBudgetYear, sBudgetYear) Then GoTo BEFORE_EXIT

   cboBudgetYear.text = sBudgetYear
   
   Call cboBudgetYearJob

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChangeBudgetYear")
   Err.Raise gErrhandler.LastErrNo, "ChangeBudgetYear", gErrhandler.LastErrMsg
End Function

Private Sub grdData_RowColChange(ByVal lastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If grdData.row = grdData.ItemCount Then
      grdData.row = grdData.ItemCount - 1
   End If
   
   Call FillData

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectExportType(ByRef sType As String) As Boolean
On Error GoTo ErrHandle

   Dim frm As frmACCS189
   Set frm = New frmACCS189
   
   SelectExportType = False
   
   frm.P_IMPORT_NAME = cmdImportData.Caption
   
   frm.Show vbModal
   
   If Not frm.P_SELECT Then
      GoTo BEFORE_EXIT
   End If
   
   sType = frm.P_EXPORT_TYPE
   
   Unload frm
   
   SelectExportType = True
BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectExportType")
   Err.Raise gErrhandler.LastErrNo, "SelectExportType", gErrhandler.LastErrMsg
End Function

'แก้อะไร ให้ไปแก้ที่หน้า ACCS133 ด้วย
Private Sub ExportOrgColumn(ByRef inArray As CgrdArray, outArray As CgrdArray)
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim j As Long
   Dim k As Long
   Dim intSpace As Integer
   Dim tmpBudgetType As String
   Dim tmpExpGroupID As String
   Dim dblTotalBudgetAmt() As Double
   Dim dblTotalGroupAmt() As Double
   Dim pData() As String
   Dim cntFromMis As Integer
   
   Set outArray = New CgrdArray
   Call outArray.init(inArray.ItemCount)
   
   intSpace = 6
   
   ReDim dblTotalBudgetAmt(inArray.ItemCount) As Double
   ReDim dblTotalGroupAmt(inArray.ItemCount) As Double
   ReDim pData(inArray.ItemCount) As String

   
   For i = GRDCOL.C_COUNT + 1 To grdData.Columns.count
      If mBudgetType(i) <> tmpBudgetType Then ' add budget_type row
            If tmpExpGroupID <> "" Then
               cntFromMis = 1
               
               For k = GRDCOL.C_COUNT + 1 To grdData.Columns.count
                  If mExpGroupID(k) = tmpExpGroupID And mFromMisFlag(k) = ACTIVE_CODE Then
                     If cntFromMis = 1 Then
                        ReDim pData(inArray.ItemCount) As String
                        pData(0) = Space$(intSpace * 2) & "ค่าวัสดุเครื่องจักรกล"
                        outArray.Add pData
                     End If
                  
                     ReDim pData(inArray.ItemCount) As String
                     pData(0) = Space$(intSpace * 3) & str(cntFromMis) & ". " & grdData.Columns(k).Caption
                     
                     For j = 1 To inArray.ItemCount
                        pData(j) = inArray(j, k - 1)
                     Next j
                     
                     outArray.Add pData
                     cntFromMis = cntFromMis + 1
                  End If
               Next k
               
               tmpExpGroupID = ""
            End If
      
      
         ReDim pData(inArray.ItemCount) As String
         
         tmpBudgetType = mBudgetType(i)
         If tmpExpGroupID <> "" Then
            tmpExpGroupID = mExpGroupID(i)
         End If
         
         pData(0) = GetBudgetTypeName(mBudgetType(i))
         
         ReDim dblTotalBudgetAmt(inArray.ItemCount) As Double
         
         For j = 1 To inArray.ItemCount
            For k = GRDCOL.C_COUNT + 1 To grdData.Columns.count
               If mBudgetType(k) = tmpBudgetType Then
                  dblTotalBudgetAmt(j) = dblTotalBudgetAmt(j) + CDbl(Unformat_Money(inArray(j, k - 1)))
               End If
            Next k
            pData(j) = Format_Money(str(dblTotalBudgetAmt(j)))
         Next j
         
         outArray.Add pData
      End If
      
      If (mBudgetType(i) = tmpBudgetType) And (mExpGroupID(i) <> tmpExpGroupID) Then ' add budget_type row
         If tmpExpGroupID <> "" Then
            cntFromMis = 1
            
            For k = GRDCOL.C_COUNT + 1 To grdData.Columns.count
               If mExpGroupID(k) = tmpExpGroupID And mFromMisFlag(k) = ACTIVE_CODE Then
                  If cntFromMis = 1 Then
                     ReDim pData(inArray.ItemCount) As String
                     pData(0) = Space$(intSpace * 2) & "ค่าวัสดุเครื่องจักรกล"
                     outArray.Add pData
                  End If
               
                  ReDim pData(inArray.ItemCount) As String
                  pData(0) = Space$(intSpace * 3) & str(cntFromMis) & ". " & grdData.Columns(k).Caption
                  
                  For j = 1 To inArray.ItemCount
                     pData(j) = inArray(j, k - 1)
                  Next j
                  
                  outArray.Add pData
                  cntFromMis = cntFromMis + 1
               End If
            Next k
         End If
      
         ReDim pData(inArray.ItemCount) As String
         
         tmpExpGroupID = mExpGroupID(i)
         
         pData(0) = Space$(intSpace) & mExpGroupName(i)
         
         ReDim dblTotalGroupAmt(inArray.ItemCount) As Double
         
         For j = 1 To inArray.ItemCount
            For k = GRDCOL.C_COUNT + 1 To grdData.Columns.count
               If mExpGroupID(k) = tmpExpGroupID Then
                  dblTotalGroupAmt(j) = dblTotalGroupAmt(j) + CDbl(Unformat_Money(inArray(j, k - 1)))
               End If
            Next k
            pData(j) = Format_Money(str(dblTotalGroupAmt(j)))
         Next j
         
         outArray.Add pData
         
         If mFromMisFlag(i) <> ACTIVE_CODE Then
            ReDim pData(inArray.ItemCount) As String
            
            pData(0) = Space$(intSpace * 2) & grdData.Columns(i).Caption
            For j = 1 To inArray.ItemCount
               pData(j) = inArray(j, i - 1)
            Next j
            outArray.Add pData
         End If
      Else
         If mFromMisFlag(i) <> ACTIVE_CODE Then
            ReDim pData(inArray.ItemCount) As String
            
            pData(0) = Space$(intSpace * 2) & grdData.Columns(i).Caption
            For j = 1 To inArray.ItemCount
               pData(j) = inArray(j, i - 1)
            Next j
            outArray.Add pData
         End If
      End If
   Next i
   
   cntFromMis = 1
   For k = GRDCOL.C_COUNT + 1 To grdData.Columns.count
      If mExpGroupID(k) = tmpExpGroupID And mFromMisFlag(k) = ACTIVE_CODE Then
         If cntFromMis = 1 Then
            ReDim pData(inArray.ItemCount) As String
            pData(0) = Space$(intSpace * 2) & "ค่าวัสดุเครื่องจักรกล"
            outArray.Add pData
         End If
         
         ReDim pData(inArray.ItemCount) As String
         pData(0) = Space$(intSpace * 3) & str(cntFromMis) & ". " & grdData.Columns(k).Caption
         For j = 1 To inArray.ItemCount
            pData(j) = inArray(j, k - 1)
         Next j
         
         outArray.Add pData
         cntFromMis = cntFromMis + 1
      End If
   Next k

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExportOrgColumn")
   Err.Raise gErrhandler.LastErrNo, "ExportOrgColumn", gErrhandler.LastErrMsg
End Sub

Private Sub mskDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Mskdate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
