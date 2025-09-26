VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS521 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลรหัสบัญชี GFMIS [ACCS521]"
   ClientHeight    =   6030
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9315
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6030
   ScaleWidth      =   9315
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   5895
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   9300
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1725
         Left            =   225
         TabIndex        =   9
         Top             =   90
         Width           =   8895
         Begin VB.ComboBox cboGroup 
            Appearance      =   0  'Flat
            Height          =   315
            ItemData        =   "frmACCS521.frx":0000
            Left            =   1680
            List            =   "frmACCS521.frx":0002
            TabIndex        =   2
            Top             =   1080
            Width           =   2175
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   7335
            TabIndex        =   3
            Top             =   240
            Width           =   1320
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   7335
            TabIndex        =   4
            Top             =   720
            Width           =   1320
         End
         Begin EMS.SmartTextBox txtCode 
            Height          =   315
            Left            =   1680
            TabIndex        =   0
            Top             =   360
            Width           =   1620
            _ExtentX        =   2858
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   10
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
         Begin EMS.SmartTextBox txtName 
            Height          =   315
            Left            =   1680
            TabIndex        =   1
            Top             =   720
            Width           =   4995
            _ExtentX        =   8811
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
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
         Begin VB.Label lblGroup 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมวดบัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   840
            TabIndex        =   12
            Top             =   1140
            Width           =   750
         End
         Begin VB.Label lblName 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อบัญชี GFMIS"
            Height          =   195
            Left            =   480
            TabIndex        =   11
            Top             =   780
            Width           =   1080
         End
         Begin VB.Label lblCode 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสบัญชี GFMIS"
            Height          =   195
            Left            =   360
            TabIndex        =   10
            Top             =   420
            Width           =   1170
         End
      End
      Begin VB.CommandButton cmdSelect 
         Caption         =   "เลือก"
         Height          =   375
         Left            =   225
         TabIndex        =   6
         Top             =   5490
         Width           =   1320
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ปิด"
         Height          =   375
         Left            =   7785
         TabIndex        =   7
         Top             =   5490
         Width           =   1320
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3420
         Left            =   240
         TabIndex        =   5
         Top             =   1995
         Width           =   8880
         _ExtentX        =   15663
         _ExtentY        =   6033
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS521.frx":0004
         FormatStyle(2)  =   "frmACCS521.frx":00E4
         FormatStyle(3)  =   "frmACCS521.frx":0240
         FormatStyle(4)  =   "frmACCS521.frx":02F0
         FormatStyle(5)  =   "frmACCS521.frx":03A4
         FormatStyle(6)  =   "frmACCS521.frx":047C
         FormatStyle(7)  =   "frmACCS521.frx":0534
         ImageCount      =   0
         PrinterProperties=   "frmACCS521.frx":0554
      End
   End
End
Attribute VB_Name = "frmACCS521"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS521"
Private Const SCREEN_ID = "ACCS521"
Private Const TITLE_NAME = "ข้อมูลรหัสบัญชี GFMIS"

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private mLock As clsLockUI

Private Const CONST_COL_COUNT = 3

Private Enum col
   GFMIS_ACC_ID = 0
   GFMIS_ACC_CODE = 1
   GFMIS_ACC_NAME = 2
End Enum


Private mGFMIS_ACC_ID As String
Private mGFMIS_ACC_CODE As String
Private mGFMIS_ACC_NAME As String

Dim mRowCount As Long

Private m_Cancel As Boolean


Private m_OPTION_STATUS As Boolean

Public Property Get SelectCancel() As Boolean
      SelectCancel = m_Cancel
End Property
Public Property Get gGFMIS_ACC_ID() As Long
   gGFMIS_ACC_ID = mGFMIS_ACC_ID
End Property

Public Property Get gGFMIS_ACC_CODE() As String
   gGFMIS_ACC_CODE = mGFMIS_ACC_CODE
End Property

Public Property Get gGFMIS_ACC_NAME() As String
   gGFMIS_ACC_NAME = mGFMIS_ACC_NAME
End Property

Public Property Let gOPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property


Private Function MySearchClick() As Boolean
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim sData As String

Dim sCode As String
Dim sName As String
Dim sGroupID As String

Dim out_GfmisAccID As String
Dim out_GfmisAccCode As String
Dim out_GfmisAccName As String

Dim lng_GfmisAccID As Long
Dim lng_GfmisAccCode As Long
Dim lng_GfmisAccName As Long

Dim rowCount As Long
Dim pData(CONST_COL_COUNT) As String
Dim i As Long

Dim blnEOF As Boolean

   MySearchClick = False
   
   sCode = Trim$(txtCode.Text)
   sName = Trim$(txtName.Text)
   sGroupID = cboGroup.listindex + 1
     
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then Call MsgBox("SASD Clear Fail", vbExclamation, "Error"): GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GFMIS_ACC_CODE", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GFMIS_ACC_NAME", sName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_CATEGORY_ID", GetCategoryId(cboGroup)) Then GoTo BEFORE_EXIT
   
   
   If Not CallService(gSaSc, "A5_LstGFMISAccLookup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mCArray.Clear
   out_GfmisAccID = SASDGetValue(gSaSc, rcode, "GFMIS_ACC_ID")
   out_GfmisAccCode = SASDGetValue(gSaSc, rcode, "GFMIS_ACC_CODE")
   out_GfmisAccName = SASDGetValue(gSaSc, rcode, "GFMIS_ACC_NAME")
   rowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))

   lng_GfmisAccID = 1
   lng_GfmisAccCode = 1
   lng_GfmisAccName = 1

   For i = 0 To rowCount - 1
   
      pData(col.GFMIS_ACC_ID) = Trim$(GetParam(out_GfmisAccID, lng_GfmisAccID, blnEOF))
      pData(col.GFMIS_ACC_CODE) = Trim$(GetParam(out_GfmisAccCode, lng_GfmisAccCode, blnEOF))
      pData(col.GFMIS_ACC_NAME) = Trim$(GetParam(out_GfmisAccName, lng_GfmisAccName, blnEOF))
      
      mCArray.Add pData
   Next i
   mCGridEX.Rebind
   
MySearchClick = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "MySearchClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function
Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle


   MyChooseClick = False
   If mCArray.ItemCount <> 0 Then
   
      mGFMIS_ACC_ID = mCArray.data(grdData.RowIndex(grdData.row), col.GFMIS_ACC_ID)
      mGFMIS_ACC_CODE = mCArray.data(grdData.RowIndex(grdData.row), col.GFMIS_ACC_CODE)
      mGFMIS_ACC_NAME = mCArray.data(grdData.RowIndex(grdData.row), col.GFMIS_ACC_NAME)
      
      MyChooseClick = True
      m_Cancel = False
      Call ClearField
      Call initGrid
      Me.Hide
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function LoadComboData() As Boolean
On Error GoTo ErrHandle

   LoadComboData = False

   cboGroup.AddItem ("")
   cboGroup.AddItem ("สินทรัพย์")
   cboGroup.AddItem ("หนี้สิน")
   cboGroup.AddItem ("ทุน")
   cboGroup.AddItem ("รายได้")
   cboGroup.AddItem ("ค่าใช้จ่าย")

   LoadComboData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadComboData")
   Err.Raise gErrhandler.LastErrNo, "LoadComboData", gErrhandler.LastErrMsg
End Function
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
       Call ClearControlData(obj)
   Next obj
   
   mLock.UnlockUI
   txtCode.SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub


Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงหมวดบัญชี", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชี GFMIS", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อบัญชี GFMIS", 9, jgexAlignLeft)
   
   m_TotalWidth = 12
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.init(CONST_COL_COUNT)
   
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   grdData.Columns(3).Width = 6135
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub




Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)

   m_Cancel = True

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Call initGrid
   Call LoadComboData

   Screen.MousePointer = vbDefault
   cmdSelect.Enabled = False
   Call CenterForm(Me)
   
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

   Set mCArray = Nothing
   Set mCGridEX = Nothing
   Set mLock = Nothing
   Set frmACCS521 = Nothing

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
           
      Call MyChooseClick
      
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      
   Screen.MousePointer = vbHourglass
   

   If Not MySearchClick Then
     ' Call ClearField
      cmdSelect.Enabled = False
      mCArray.Clear
      mCGridEX.Rebind
      txtCode.SetFocus
      GoTo BEFORE_EXIT
   Else
      cmdSelect.Enabled = True
      If grdData.Enabled Then
         If grdData.ItemCount > 0 Then
            If grdData.Enabled Then
               mLock.UnlockUI
               grdData.SetFocus
               grdData.row = 1
            End If
         End If
      End If
   End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEX.Rebind
   Call ClearField
   cmdSelect.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   Call MyChooseClick

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCode_Change()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEX.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCode_Change")
   MsgBox gErrhandler.LastErrMsg

End Sub

Private Sub txtName_change()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEX.Rebind
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtName_change")
   MsgBox gErrhandler.LastErrMsg

End Sub
Private Sub cboGroup_Click()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEX.Rebind
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboGroup_Click")
   MsgBox gErrhandler.LastErrMsg

End Sub

