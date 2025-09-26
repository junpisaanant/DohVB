VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS109s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลใบสำคัญจ่าย [ACCS109s]"
   ClientHeight    =   7170
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8640
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7170
   ScaleWidth      =   8640
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   90
      TabIndex        =   15
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7230
      TabIndex        =   16
      Top             =   6740
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   90
      TabIndex        =   0
      Top             =   -90
      Width           =   8475
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1935
         Left            =   120
         TabIndex        =   17
         Top             =   120
         Width           =   8265
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   345
            Left            =   2310
            TabIndex        =   2
            Top             =   353
            Width           =   375
         End
         Begin VB.OptionButton op4 
            BackColor       =   &H00FFFFFF&
            Caption         =   "อื่น ๆ"
            Height          =   315
            Left            =   5670
            TabIndex        =   11
            Top             =   1545
            Width           =   825
         End
         Begin VB.OptionButton op3 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เงินค่าจ้างฯ"
            Height          =   315
            Left            =   4410
            TabIndex        =   10
            Top             =   1545
            Width           =   1395
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   285
            Left            =   6780
            TabIndex        =   13
            Top             =   285
            Width           =   1335
         End
         Begin VB.CommandButton cmdCalen_To 
            Height          =   315
            Left            =   4935
            Style           =   1  'Graphical
            TabIndex        =   7
            Top             =   742
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Left            =   2730
            Style           =   1  'Graphical
            TabIndex        =   5
            Top             =   742
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   285
            Left            =   6780
            TabIndex        =   14
            Top             =   660
            Width           =   1335
         End
         Begin VB.OptionButton op1 
            BackColor       =   &H00FFFFFF&
            Caption         =   "รวม พ.1-28 เป็นใบสำคัญจ่าย"
            Height          =   315
            Left            =   765
            TabIndex        =   8
            Top             =   1545
            Width           =   2325
         End
         Begin VB.OptionButton op2 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เงินยืมฯ"
            Height          =   315
            Left            =   3300
            TabIndex        =   9
            Top             =   1545
            Width           =   1395
         End
         Begin VB.OptionButton opAll 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ทั้งหมด"
            Height          =   315
            Left            =   6510
            TabIndex        =   12
            Top             =   1545
            Value           =   -1  'True
            Width           =   885
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Left            =   1545
            TabIndex        =   4
            Top             =   742
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate_To 
            Height          =   315
            Left            =   3735
            TabIndex        =   6
            Top             =   742
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2730
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   368
            Width           =   3810
            _ExtentX        =   6720
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "สำนักเครื่องกลและสื่อสาร"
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
            Left            =   1545
            TabIndex        =   1
            Top             =   368
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtPV 
            Height          =   315
            Left            =   1545
            TabIndex        =   22
            Top             =   1110
            Width           =   3795
            _ExtentX        =   6694
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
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
         Begin VB.Label lblPV 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ใบสำคัญจ่าย"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   120
            TabIndex        =   23
            Top             =   1155
            Width           =   1335
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   735
            TabIndex        =   20
            Top             =   420
            Width           =   720
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   3195
            TabIndex        =   19
            Top             =   780
            Width           =   450
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ใบสำคัญจ่าย"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   195
            TabIndex        =   18
            Top             =   772
            Width           =   1260
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4560
         Left            =   120
         TabIndex        =   21
         Top             =   2115
         Width           =   8235
         _ExtentX        =   14526
         _ExtentY        =   8043
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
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
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS109s.frx":0000
         FormatStyle(2)  =   "frmACCS109s.frx":015C
         FormatStyle(3)  =   "frmACCS109s.frx":020C
         FormatStyle(4)  =   "frmACCS109s.frx":02C0
         FormatStyle(5)  =   "frmACCS109s.frx":0398
         FormatStyle(6)  =   "frmACCS109s.frx":0450
         FormatStyle(7)  =   "frmACCS109s.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS109s.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS109s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS109s"
Private Const SCREEN_ID = "ACCS109s"
Private Const TITLE_NAME = "ข้อมูลใบสำคัญจ่าย"
Private CountAct As Long
Private m_Org_ID As String
Private m_PV_TYPE As String
Private s_PV_ID As String

Private Enum COL
      C_PV_DATE = 0
      C_PV_NO
      C_TOTAL_AMT
      C_TYPE
      C_PV_ID
      C_CREATE_USER
      C_CREATE_DATETIME
      C_UPDATE_USER
      C_UPDATE_DATETIME
      C_COUNT
End Enum

Private mOrgFullCode As String

Private mClsOrg As clsOrg
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private engine As String
Dim blnEOF As Boolean
Dim m_Cancel As Boolean

Public Property Let P_ORG_FULL_CODE(pValue As String)
   mOrgFullCode = pValue
End Property

Public Property Get g_PV_ID() As String
      g_PV_ID = s_PV_ID
End Property

Public Property Get SelectCancel() As Boolean
      SelectCancel = m_Cancel
End Property

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   Call ClearField
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   m_Cancel = True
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

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

      Set mClsOrg = New clsOrg
      Call OnCmdOrgClick(mskOrg, txtOrgName, mClsOrg, ONLY_CENTER_ORG)
      m_Org_ID = mClsOrg.ORG_ID
      
      mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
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

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   If mCArray.ItemCount <= 0 Then
      cmdSelect.Enabled = False
      grdData.Enabled = False
   Else
      cmdSelect.Enabled = True
      grdData.Enabled = True
   End If
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   s_PV_ID = mCArray(grdData.row, COL.C_PV_ID)
   m_Cancel = False
   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   cmdCalen.Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen.Visible = True
   cmdCalen_To.Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen_To.Visible = True
   
   If (mOrgFullCode <> "") Then
      mskOrg.text = mOrgFullCode
      If Not GetOrg_Acc(mClsOrg, mskOrg, ALL_ORG) Then
         txtOrgName.text = mClsOrg.Org_name
      End If
   Else
      mskOrg.text = Format_Org(gUser.ORG_FULLCODE)
      txtOrgName.text = gUser.Org_name
      m_Org_ID = gUser.ORG_ID
   End If

   Me.tag = SCREEN_ID
   Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)

   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call setEnable
   cmdSelect.Enabled = False
   grdData.Enabled = False
   
   m_Cancel = True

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

Private Sub CmdCalen_To_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Call ClickCalendar(mskDate_To)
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
Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
m_TotalWidth = 16
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบสำคัญจ่าย", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบสำคัญจ่าย", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท", 5, jgexAlignLeft)
    
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.Init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)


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
Dim rowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
   LoadData = True
   mCArray.Clear
   mCGridEX.Rebind
   If op1.value = True Then
      m_PV_TYPE = "1"
   ElseIf op2.value = True Then
      m_PV_TYPE = "2"
   ElseIf op3.value = True Then
      m_PV_TYPE = "3"
   ElseIf op4.value = True Then
      m_PV_TYPE = "4"
   ElseIf opAll.value = True Then
      m_PV_TYPE = "A"
   End If

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
  
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", m_Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PV_DATE_FR", DateDMY2YMD(Trim$(mskDate.text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PV_DATE_TO", DateDMY2YMD(Trim$(mskDate_To.text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PV_TYPE", m_PV_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PV_NO", Trim$(txtPV.text)) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A1_LstPV", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
  
   rowCount = Val(SASDGetValue(gSaSc, rcode, row_count))

   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, rowCount, COL.C_COUNT, rcode)
   Call cls.SetValue(COL.C_PV_ID, "PV_ID")
   Call cls.SetValue(COL.C_PV_DATE, "PV_DATE")
   Call cls.SetValue(COL.C_PV_NO, "PV_NO")
   Call cls.SetValue(COL.C_TOTAL_AMT, "TOTAL_AMT")
   Call cls.SetValue(COL.C_TYPE, "TYPE")
   Call cls.SetValue(COL.C_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(COL.C_CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(COL.C_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(COL.C_UPDATE_DATETIME, "UPDATE_DATETIME")
   mCArray.Clear
   ReDim pData(COL.C_COUNT) As String
   For i = 0 To rowCount - 1
      pData(COL.C_PV_ID) = cls.GetValue(COL.C_PV_ID)
      pData(COL.C_PV_DATE) = ThaiDate(cls.GetValue(COL.C_PV_DATE))
      pData(COL.C_PV_NO) = cls.GetValue(COL.C_PV_NO)
      pData(COL.C_TOTAL_AMT) = Format_Money(cls.GetValue(COL.C_TOTAL_AMT))
      pData(COL.C_TYPE) = cls.GetValue(COL.C_TYPE)
      
      If pData(COL.C_TYPE) = "1" Then
         pData(COL.C_TYPE) = "รวม พ.1-28 เป็นใบสำคัญจ่าย"
      ElseIf pData(COL.C_TYPE) = "2" Then
         pData(COL.C_TYPE) = "เงินยืมฯ"
      ElseIf pData(COL.C_TYPE) = "3" Then
         pData(COL.C_TYPE) = "เงินค่าจ้างฯ"
      ElseIf pData(COL.C_TYPE) = "4" Then
         pData(COL.C_TYPE) = "อื่น ๆ"
      End If
      
      pData(COL.C_CREATE_USER) = cls.GetValue(COL.C_CREATE_USER)
      pData(COL.C_CREATE_DATETIME) = cls.GetValue(COL.C_CREATE_DATETIME)
      pData(COL.C_UPDATE_USER) = cls.GetValue(COL.C_UPDATE_USER)
      pData(COL.C_UPDATE_DATETIME) = cls.GetValue(COL.C_UPDATE_DATETIME)
      mCArray.Add pData
   Next i

   mCGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS109s = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   
   s_PV_ID = mCArray(grdData.row, COL.C_PV_ID)
   m_Cancel = False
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

Private Sub mskDate_Change()
On Error GoTo ErrHandle
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   HaveData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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

Private Sub mskDate_To_Change()
On Error GoTo ErrHandle
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   HaveData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_To_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate_To)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_To_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   txtOrgName.text = ""

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   HaveData
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mClsOrg = New clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not Trim$(mskOrg) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrg, ONLY_CENTER_ORG) Then
         txtOrgName.text = mClsOrg.Org_name
         mskOrg.text = mClsOrg.ORG_FULLCODE
         m_Org_ID = mClsOrg.ORG_ID
      Else
         mClsOrg.ORG_ID = ""
         mskOrg.text = gConstOrgFormat
      End If
   End If

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

Dim WhichErr As Enum_ErrorType

   ValidateData = False
   
   If Not AccValidate_Org_Ex(mskOrg, txtOrgName, lblOrg.Caption, , mClsOrg) Then
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then mskOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
   
  If Not Trim$(mskOrg.text) = gConstOrgFormat Then
     If gUser.ORG_CENTER = "Y" Then
          If GetOrg_Acc(mClsOrg, mskOrg, ONLY_CENTER_ORG) Then
             m_Org_ID = mClsOrg.ORG_ID
             txtOrgName.text = mClsOrg.Org_name
             mskOrg.text = mClsOrg.ORG_FULLCODE
          Else
              m_Org_ID = ""
             mskOrg.text = gConstOrgFormat
             txtOrgName.text = ""
             Set mClsOrg = New clsOrg
             GoTo BEFORE_EXIT
          End If
     Else
          If GetOrg_Acc(mClsOrg, mskOrg, ONLY_NOT_CENTER_ORG) Then
             m_Org_ID = mClsOrg.ORG_ID
             txtOrgName.text = mClsOrg.Org_name
             mskOrg.text = mClsOrg.ORG_FULLCODE
          Else
              m_Org_ID = ""
             mskOrg.text = gConstOrgFormat
             txtOrgName.text = ""
             Set mClsOrg = New clsOrg
             GoTo BEFORE_EXIT
          End If
     End If
   End If
   
'   If Not AccValidate_Date(mskDate.text, "วันที่ใบสำคัญ(จาก) ", True, True) Then
'      mLock.UnlockUI
'      If mskDate.Visible And mskDate.Enabled Then mskDate.SetFocus
'      GoTo BEFORE_EXIT
'   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate, mskDate_To, "วันที่ใบสำคัญ(จาก) ", "วันที่ใบสำคัญ (ถึง) ", False, False, , WhichErr) Then
      Select Case WhichErr
         Case ERR_TYPE_FROM
            mLock.UnlockUI
            If mskDate.Visible And mskDate.Enabled Then mskDate.SetFocus
            GoTo BEFORE_EXIT
         Case ERR_TYPE_TO
            mLock.UnlockUI
            If mskDate_To.Visible And mskDate_To.Enabled Then mskDate_To.SetFocus
            GoTo BEFORE_EXIT
      End Select
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
Private Sub setEnable()
On Error GoTo ErrHandle
   If gUser.ORG_CENTER = "N" Then
      mskOrg.Enabled = False
      cmdFind.Enabled = False
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setEnable")
   Err.Raise gErrhandler.LastErrNo, "setEnable", gErrhandler.LastErrMsg
End Sub
Private Sub op1_Click()
On Error GoTo ErrHandle
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   HaveData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "op1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub op2_Click()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   HaveData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "op2_Click")
   Err.Raise gErrhandler.LastErrNo, "op2_Click", gErrhandler.LastErrMsg
End Sub

Private Sub op3_Click()
On Error GoTo ErrHandle
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   HaveData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "op3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub op4_Click()
On Error GoTo ErrHandle
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   HaveData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "op4_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub opAll_Click()
On Error GoTo ErrHandle
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   HaveData
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "opAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   
   For Each obj In Me
      If obj.Enabled Then
         If TypeOf obj Is SmartTextBox And obj.name <> "txtOrgName" Then
            obj.text = ""
         ElseIf TypeOf obj Is MaskEdBox And obj.name <> "mskOrg" Then
            obj.text = ClearMskEd(obj)
         End If
      End If
   Next

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   cmdSelect.Enabled = False
   grdData.Enabled = False
   mLock.UnlockUI: If mskOrg.Enabled Then mskOrg.SetFocus
   
   opAll.value = True
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub txtPV_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   HaveData
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPV_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub HaveData()
   If grdData.rowCount > 0 Then
      cmdSelect.Enabled = True
   Else
      cmdSelect.Enabled = False
   End If
End Sub
