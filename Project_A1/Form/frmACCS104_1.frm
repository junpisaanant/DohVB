VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS104_1 
   BackColor       =   &H00FFFFFF&
   Caption         =   "Form1"
   ClientHeight    =   5745
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7485
   LinkTopic       =   "Form1"
   ScaleHeight     =   5745
   ScaleWidth      =   7485
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   6120
      TabIndex        =   2
      Top             =   5340
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   5355
      Left            =   -30
      TabIndex        =   0
      Top             =   -60
      Width           =   7605
      Begin GridEX20.GridEX grdData 
         Height          =   5175
         Left            =   60
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   120
         Width           =   7425
         _ExtentX        =   13097
         _ExtentY        =   9128
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         ContScroll      =   -1  'True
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
         FormatStyle(1)  =   "frmACCS104_1.frx":0000
         FormatStyle(2)  =   "frmACCS104_1.frx":015C
         FormatStyle(3)  =   "frmACCS104_1.frx":020C
         FormatStyle(4)  =   "frmACCS104_1.frx":02C0
         FormatStyle(5)  =   "frmACCS104_1.frx":0398
         FormatStyle(6)  =   "frmACCS104_1.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmACCS104_1.frx":0530
      End
   End
End
Attribute VB_Name = "frmACCS104_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS104_1"
Private Const SCREEN_ID = "ACCS104_1"
Private Const TITLE_NAME = "ข้อมูลราคาของ พ.1-01 ตามประเภทพัสดุ"

Private mCArray As CgrdArray
Private mCGridEX As CGridEX

Private Enum COL
   C_PART_TYPE_NAME = 0
   C_PRICE
   C_PART_NAME
   C_COUNT
End Enum

Private mServiceOption As String
Private mF101ID As String

Public Property Let P_SERVICE_OPTION(val As String)
   mServiceOption = val
End Property

Public Property Let P_F101_ID(val As String)
   mF101ID = val
End Property

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Dim i As String

Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 5, jgexAlignLeft)

   m_TotalWidth = 10
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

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
   Dim Rowcount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData

   LoadData = False

   mCArray.Clear

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mServiceOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F101_ID", mF101ID) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_LstPartTypePrice", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))

   Set cls = New clsPipeData
   If Not cls.init(gSaSc, columnpipe, Rowcount, COL.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If

   Call cls.SetValue(COL.C_PART_TYPE_NAME, "PART_TYPE_NAME")
   Call cls.SetValue(COL.C_PRICE, "PRICE")
   Call cls.SetValue(COL.C_PART_NAME, "PART_NAME")

   For i = 1 To Rowcount
      pData(COL.C_PART_TYPE_NAME) = cls.GetValue(COL.C_PART_TYPE_NAME)
      pData(COL.C_PRICE) = Format_Money(cls.GetValue(COL.C_PRICE))
      pData(COL.C_PART_NAME) = cls.GetValue(COL.C_PART_NAME)

      mCArray.Add pData
   Next i

   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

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

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"

   Call initGrid
   Call CenterForm(Me)

   If Not LoadData Then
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

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub
