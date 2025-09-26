VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS412a 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "สำเนารูปแบบการซ่อมบำรุง"
   ClientHeight    =   4935
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5775
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4935
   ScaleWidth      =   5775
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   4560
      TabIndex        =   7
      Top             =   4560
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "สำเนา"
      Height          =   300
      Left            =   120
      TabIndex        =   6
      Top             =   4560
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "สำเนารูปแบบการซ่อมบำรุงจาก"
      Height          =   1095
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5535
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   4320
         TabIndex        =   9
         Top             =   600
         Width           =   1100
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   4320
         TabIndex        =   8
         Top             =   240
         Width           =   1100
      End
      Begin EMS.SmartTextBox txtModel_code 
         Height          =   315
         Left            =   1860
         TabIndex        =   1
         Top             =   240
         Width           =   2115
         _ExtentX        =   3731
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   10
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtModel_name 
         Height          =   315
         Left            =   1860
         TabIndex        =   2
         Top             =   600
         Width           =   2115
         _ExtentX        =   3731
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   100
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
      Begin VB.Label Label10 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อ"
         Height          =   375
         Left            =   120
         TabIndex        =   4
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label8 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสรูปแบบการซ่อมบำรุง"
         Height          =   375
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Width           =   1755
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3135
      Left            =   120
      TabIndex        =   5
      Top             =   1320
      Width           =   5565
      _ExtentX        =   9816
      _ExtentY        =   5530
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmEMSS412a.frx":0000
      Column(2)       =   "frmEMSS412a.frx":0140
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS412a.frx":025C
      FormatStyle(2)  =   "frmEMSS412a.frx":03B8
      FormatStyle(3)  =   "frmEMSS412a.frx":0468
      FormatStyle(4)  =   "frmEMSS412a.frx":051C
      FormatStyle(5)  =   "frmEMSS412a.frx":05F4
      FormatStyle(6)  =   "frmEMSS412a.frx":06AC
      ImageCount      =   0
      PrinterProperties=   "frmEMSS412a.frx":078C
   End
End
Attribute VB_Name = "frmEMSS412a"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS412a"
Private Const SCREEN_ID = "EMSS412a"
Private Const TITLE_NAME = "สำเนารูปแบบการซ่อมบำรุง"

Private Const CONST_COL_COUNT = 3
Private Const CONST_MODEL_ID = 0
Private Const CONST_MODEL_CODE = 1
Private Const CONST_MODEL_NAME = 2

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mModel_code As String
Private m_Cancel As Boolean

Public Property Get SelectCancel() As Boolean
On Error GoTo ErrHandle

   SelectCancel = m_Cancel

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_SelectCancel")
   err.Raise gErrhandler.LastErrNo, "PropGet_SelectCancel", gErrhandler.LastErrMsg
End Property

Public Property Get Model_code() As String
On Error GoTo ErrHandle

   Model_code = mModel_code

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_MODEL_CODE")
   err.Raise gErrhandler.LastErrNo, "PropGet_MODEL_CODE", gErrhandler.LastErrMsg
End Property

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearField
   cmdAdd.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next obj
   Call GridRebind(0)

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub GridRebind(Item As Long)
On Error GoTo ErrHandle

   grdData.ItemCount = Item
   grdData.Rebind

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridRebind")
   err.Raise gErrhandler.LastErrNo, "GridRebind", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   m_Cancel = True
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

   If Not ValidateData Then
      Call ClearField
      mCArray.Clear
      mCGridEx.Rebind
      txtModel_code.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not MySearchClick Then
      Call ClearField
      cmdAdd.Enabled = False
      mCArray.Clear
      mCGridEx.Rebind
      txtModel_code.SetFocus
   Else
      If grdData.ItemCount > 0 Then
         cmdAdd.Enabled = True
      Else
         cmdAdd.Enabled = False
      End If
   End If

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

Private Function MySearchClick() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngSout As Long
Dim Rowcount As Long
Dim sData As String
Dim sModel_id As String
Dim sModel_name As String
Dim sModel_type As String
Dim pData() As String
Dim lngRetCode As Long
Dim strRetMsg As String
Dim i As Long
   MySearchClick = False

   sModel_id = Trim$(txtModel_code.Text)
   sModel_name = Replace(Trim$(txtModel_name.Text), "*", "%")
   If InStr(1, sModel_name, "%") > 0 Then
      sModel_type = "Y"
   Else
      sModel_type = "N"
   End If
   mCArray.Clear
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      Call MsgBox("SASD Clear Fail", vbCritical, "Error")
      GoTo BEFORE_EXIT
   End If
   If Not SASDClear(gSASc, pSASD) Then Call MsgBox("SASD Clear Fail", vbCritical, "Error"): GoTo BEFORE_EXIT

   If Len(sModel_id) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "MODEL_CODE", sModel_id) Then Call MsgBox("SASD AddVar Fail [MODEL_CODE]", vbCritical, "Error"): GoTo BEFORE_EXIT
   End If

   If Len(sModel_name) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "MODEL_NAME", sModel_name) Then Call MsgBox("SASD AddVar Fail [EQ_MAKE_CODE]", vbCritical, "Error"): GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, pSASD, "MODEL_NAME_LIKE", sModel_type) Then Call MsgBox("SASD AddVar Fail [EQ_CAP_CODE]", vbCritical, "Error"): GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E4_SrhModel", pSASD, lngSout) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   sData = gSASc.SASDGetValue(lngSout, "ROW_COUNT")
   Rowcount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To Rowcount - 1
      pData(CONST_MODEL_ID) = gSASc.SASDGetValue(lngSout, "MODEL_ID" & "[" & i & "]")
      pData(CONST_MODEL_CODE) = gSASc.SASDGetValue(lngSout, "MODEL_CODE" & "[" & i & "]")
      pData(CONST_MODEL_NAME) = gSASc.SASDGetValue(lngSout, "MODEL_NAME" & "[" & i & "]")
      mCArray.Add pData
   Next i

   mCGridEx.Rebind
   MySearchClick = True

   If Not gSASc.SASDFree(pSASD) Then
      MsgBox "SASD Free Error : " & gSASc.GetLastError
   End If

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "MySearchClick")
   err.Raise gErrhandler.LastErrNo, "MySearchClick", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False

   If Len(Trim$(txtModel_code.Text)) = 0 And Len(Trim$(txtModel_name.Text)) = 0 Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtModel_code.SetFocus
      GoTo BEFORE_EXIT
   End If

   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   If mCArray.ItemCount <> 0 Then
      mModel_code = mCArray.data(grdData.RowIndex(grdData.Row), 1)
      m_Cancel = False
      Unload Me
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   err.Raise gErrhandler.LastErrNo, "cmdAdd_Click", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, True, True, True)
   Call CenterForm(Me)
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Me.Caption = TITLE_NAME & space(1) & "[" & SCREEN_ID & "]"
   Call InitGrid
   cmdAdd.Enabled = False
   m_Cancel = True
   Screen.MousePointer = vbDefault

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

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสรูปแบบการซ่อมบำรุง", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อรูปแบบการซ่อมบำรุง", 6, jgexAlignLeft)

   m_TotalWidth = 12

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)

   Call mCArray.init(3)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.ColumnFormat(1) = cfNone
   mCGridEx.ColumnFormat(2) = cfNone
   mCGridEx.ColumnFormat(3) = cfNone

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   If mCArray.ItemCount <> 0 Then
      mModel_code = mCArray.data(grdData.RowIndex(grdData.Row), 1)
      m_Cancel = False
      Unload Me
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   err.Raise gErrhandler.LastErrNo, "grdData_DblClick", gErrhandler.LastErrMsg
End Sub



