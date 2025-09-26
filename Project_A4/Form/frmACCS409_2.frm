VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS409_2 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "รายละเอียดหมายเลขครุภัณฑ์ [ACCS409_2]"
   ClientHeight    =   6825
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6390
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6825
   ScaleWidth      =   6390
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   1095
      Left            =   90
      TabIndex        =   1
      Top             =   0
      Width           =   6200
      Begin EMS.SmartTextBox txtAssetName 
         Height          =   315
         Left            =   1440
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   600
         Width           =   4500
         _ExtentX        =   7938
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin EMS.SmartTextBox txtAssetTypeName 
         Height          =   315
         Left            =   1440
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   240
         Width           =   4500
         _ExtentX        =   7938
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin VB.Label lblAdjName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อครุภัณฑ์"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   600
         TabIndex        =   6
         Top             =   660
         Width           =   750
      End
      Begin VB.Label lblAdjType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทครุภัณฑ์"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   240
         TabIndex        =   2
         Top             =   300
         Width           =   1110
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   5060
      TabIndex        =   0
      Top             =   6370
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5235
      Left            =   90
      TabIndex        =   3
      Top             =   1110
      Width           =   6200
      _ExtentX        =   10927
      _ExtentY        =   9234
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
      FormatStyle(1)  =   "frmACCS409_2.frx":0000
      FormatStyle(2)  =   "frmACCS409_2.frx":015C
      FormatStyle(3)  =   "frmACCS409_2.frx":020C
      FormatStyle(4)  =   "frmACCS409_2.frx":02C0
      FormatStyle(5)  =   "frmACCS409_2.frx":0398
      FormatStyle(6)  =   "frmACCS409_2.frx":0450
      FormatStyle(7)  =   "frmACCS409_2.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS409_2.frx":0550
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Caption         =   "-"
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   0
      TabIndex        =   4
      Top             =   30
      Width           =   105
   End
End
Attribute VB_Name = "frmACCS409_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS409_2"
Private Const SCREEN_ID = "ACCS409_2"
Private Const TITLE_NAME = "รายละเอียดหมายเลขครุภัณฑ์"

Private Enum COL
   C_NO
   C_ASSET_TYPE_CODE
   C_SERIAL_NO
   C_ASSET_TYPE_NAME
   C_ASSET_NAME
   C_COUNT
End Enum

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private m_Cancel As Boolean
Private mServiceOption As String
Private mRegDocID As String
Private mAssetID As String
Private mPrice As String

Public Property Let P_SERVICE_OPTION(value As String)
   mServiceOption = value
End Property

Public Property Let P_REG_DOC_ID(value As String)
   mRegDocID = value
End Property

Public Property Let P_ASSET_ID(value As String)
   mAssetID = value
End Property

Public Property Let P_ADJ_NAME(value As String)
   txtAssetName = value
End Property

Public Property Let P_ADJ_TYPE(value As String)
   txtAssetTypeName = value
End Property

Public Property Let P_PRICE(value As String)
   mPrice = value
End Property

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Dim Errcode As Long
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)
   
   m_Cancel = True
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Call InitGrid

   Screen.MousePointer = vbDefault
   
   Call CenterForm(Me)
   
   If Not LoadData Then
      mCArray.Clear
      mCGridEX.Rebind
   Else
      mLock.UnlockUI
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

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdData, False, True, True)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทครุภัณฑ์", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขครุภัณฑ์", 4, jgexAlignCenter)
grdData.AllowEdit = True
m_TotalWidth = 11
   
Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

Call mCArray.init(3)
Call mCGridEX.InitObject(grdData, mCArray, , True)

mCGridEX.AutoSortColumn = False
mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS409_2 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim pData() As String
Dim cls As clsPipeData
Dim i As Long
   LoadData = False
   mCArray.Clear
   mCGridEX.Rebind
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mServiceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REG_DOC_ID", mRegDocID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ASSET_ID", mAssetID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PRICE", mPrice) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A4_LstAssetNum", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   Set cls = New clsPipeData
   ReDim pData(COL.C_COUNT) As String
   
   With cls
      Call .init(gSaSc, columnpipe, RowCount, COL.C_COUNT, rcode)
      Call .SetValue(COL.C_ASSET_TYPE_CODE, "ASSET_TYPE_CODE")
      Call .SetValue(COL.C_ASSET_TYPE_NAME, "ASSET_TYPE_NAME")
      Call .SetValue(COL.C_ASSET_NAME, "ASSET_NAME")
      Call .SetValue(COL.C_SERIAL_NO, "SERIAL_NO")
      
      For i = 0 To RowCount - 1
         pData(COL.C_NO) = i + 1
         pData(COL.C_SERIAL_NO) = .GetValue(COL.C_SERIAL_NO)
         pData(COL.C_ASSET_TYPE_NAME) = .GetValue(COL.C_ASSET_TYPE_NAME)
         pData(COL.C_ASSET_TYPE_CODE) = .GetValue(COL.C_ASSET_TYPE_CODE)
         pData(COL.C_ASSET_NAME) = .GetValue(COL.C_ASSET_NAME)
         mCArray.Add pData
      Next i
      
      txtAssetTypeName.Text = pData(COL.C_ASSET_TYPE_NAME)
      txtAssetName.Text = pData(COL.C_ASSET_NAME)
      
   End With
   
   mCGridEX.Rebind
   LoadData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
