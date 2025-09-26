VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS752 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "รายการพัสดุที่ไม่พอจ่าย"
   ClientHeight    =   5265
   ClientLeft      =   2985
   ClientTop       =   2220
   ClientWidth     =   10815
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5265
   ScaleWidth      =   10815
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdConfirm 
      Caption         =   "ยืนยันจ่ายตามยอดคงเหลือ"
      Height          =   375
      Left            =   100
      TabIndex        =   2
      Top             =   4815
      Width           =   2070
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "รายการพัสดุที่ไม่พอจ่าย"
      Height          =   4665
      Left            =   70
      TabIndex        =   0
      Top             =   60
      Width           =   10725
      Begin GridEX20.GridEX grdData 
         Height          =   4170
         Left            =   120
         TabIndex        =   1
         Top             =   360
         Width           =   10500
         _ExtentX        =   18521
         _ExtentY        =   7355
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
         FormatStyle(1)  =   "frmEMSS752.frx":0000
         FormatStyle(2)  =   "frmEMSS752.frx":015C
         FormatStyle(3)  =   "frmEMSS752.frx":020C
         FormatStyle(4)  =   "frmEMSS752.frx":02C0
         FormatStyle(5)  =   "frmEMSS752.frx":0398
         FormatStyle(6)  =   "frmEMSS752.frx":0450
         FormatStyle(7)  =   "frmEMSS752.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS752.frx":0550
      End
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9525
      TabIndex        =   3
      Top             =   4815
      Width           =   1230
   End
End
Attribute VB_Name = "frmEMSS752"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS752"
Private Const TITLE_NAME = "รายการพัสดุที่ไม่พอจ่าย"
Private Const SCREEN_ID = "frmEMSS752"

Private Const CONST_SEQ = 0
Private Const CONST_MAKE_CODE = 1
Private Const CONST_MAKE_NAME = 2
Private Const CONST_PART_CODE = 3
Private Const CONST_PART_NAME = 4
Private Const CONST_QUANTITY = 5
Private Const CONST_REMAIN_PAY = 6
Private Const CONST_REMAIN_QUANTITY = 7
Private Const CONST_COL_COUNT = 8

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mParentForm As Form
Private mParentName As String
Private mBlnConAppr As Boolean

Public Property Let ParentForm(pFrm As Form)
   Set mParentForm = pFrm
End Property

Public Property Let ParentName(pData As String)
   mParentName = pData
End Property

Public Property Let ConfirmApprove(pData As Boolean)
   mBlnConAppr = pData
End Property


Public Function Init(pSASD_OUT As Long) As Boolean
On Error GoTo ErrHandle
Dim lngROW_COUNT As Long
Dim pMAKE_CODE As String, lngMAKE_CODE As Long
Dim pMAKE_NAME As String, lngMAKE_NAME As Long
Dim pPART_CODE As String, lngPART_CODE As Long
Dim pPART_NAME As String, lngPART_NAME As Long
Dim pQuantity As String, lngQUANTITY As Long
Dim pREMAIN_PAY As String, lngREMAIN_PAY As Long
Dim pREMAIN_QUANTITY As String, lngREMAIN_QUANTITY As Long
Dim pData(CONST_COL_COUNT - 1) As String
Dim blnEOF As Boolean
Dim i As Long

   lngROW_COUNT = val(gSASc.SASDGetValue(pSASD_OUT, "ROW_COUNT"))
   If lngROW_COUNT > 0 Then
      pMAKE_CODE = gSASc.SASDGetValue(pSASD_OUT, "MAKE_CODE")
      pMAKE_NAME = gSASc.SASDGetValue(pSASD_OUT, "MAKE_NAME")
      pPART_CODE = gSASc.SASDGetValue(pSASD_OUT, "PART_CODE")
      pPART_NAME = gSASc.SASDGetValue(pSASD_OUT, "PART_NAME")
      pQuantity = gSASc.SASDGetValue(pSASD_OUT, "QUANTITY")
      pREMAIN_PAY = gSASc.SASDGetValue(pSASD_OUT, "REMAIN_PAY")
      pREMAIN_QUANTITY = gSASc.SASDGetValue(pSASD_OUT, "REMAIN_QUANTITY")
      
      lngMAKE_CODE = 1
      lngMAKE_NAME = 1
      lngPART_CODE = 1
      lngPART_NAME = 1
      lngQUANTITY = 1
      lngREMAIN_PAY = 1
      lngREMAIN_QUANTITY = 1
      
      For i = 0 To lngROW_COUNT - 1
         pData(CONST_SEQ) = i + 1
         pData(CONST_MAKE_CODE) = Trim$(GetParam(pMAKE_CODE, lngMAKE_CODE, blnEOF))
         pData(CONST_MAKE_NAME) = Trim$(GetParam(pMAKE_NAME, lngMAKE_NAME, blnEOF))
         pData(CONST_PART_CODE) = Trim$(GetParam(pPART_CODE, lngPART_CODE, blnEOF))
         pData(CONST_PART_NAME) = Trim$(GetParam(pPART_NAME, lngPART_NAME, blnEOF))
         pData(CONST_QUANTITY) = Trim$(GetParam(pQuantity, lngQUANTITY, blnEOF))
         pData(CONST_REMAIN_PAY) = Trim$(GetParam(pREMAIN_PAY, lngREMAIN_PAY, blnEOF))
         pData(CONST_REMAIN_QUANTITY) = Trim$(GetParam(pREMAIN_QUANTITY, lngREMAIN_QUANTITY, blnEOF))
         Call mCArray.Add(pData)
      Next
   End If
   mCGridEx.Rebind

   Screen.MousePointer = vbDefault
   Init = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Init")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub cmdConfirm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox("ยืนยันการจ่าย หรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not mParentForm Is Nothing Then
      mParentForm.ConfirmAgain = True
   End If
   
   Unload Me
   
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   
   cmdConfirm.Visible = mBlnConAppr
   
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
   Set frmEMSS752 = Nothing
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_GXColumns() As GXColumn
   Dim m_ColCount As Long
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 4, jgexAlignLeft)
   If mParentName = "EMSS741" Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่จ่าย", 3, jgexAlignRight)
   Else
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่ขอเบิก", 3, jgexAlignRight)
   End If
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่ค้างจ่าย", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือที่จ่ายได้", 4, jgexAlignRight)
   m_TotalWidth = 25
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Call mCArray.Init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
  
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
