VERSION 5.00
Begin VB.Form frmACCS306_2 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "กำหนดรายละเอียดการพิมพ์เช็ค [ACCS306_2]"
   ClientHeight    =   2970
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5385
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2970
   ScaleWidth      =   5385
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   825
      Left            =   60
      TabIndex        =   8
      Top             =   1590
      Width           =   5235
      Begin VB.ComboBox cboPrinter 
         Height          =   315
         Left            =   1260
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   270
         Width           =   3615
      End
      Begin VB.Label lblPrinter 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เครื่องพิมพ์"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   300
         TabIndex        =   9
         Top             =   330
         Width           =   780
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ยกเลิก"
      Height          =   315
      Left            =   2850
      TabIndex        =   3
      Top             =   2520
      Width           =   1100
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์เช็ค"
      Height          =   315
      Left            =   1620
      TabIndex        =   2
      Top             =   2520
      Width           =   1100
   End
   Begin VB.Frame fraCondition 
      BackColor       =   &H00FFFFFF&
      Height          =   1485
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   5235
      Begin VB.OptionButton OptChequeOnly 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เช็ค"
         Height          =   405
         Left            =   3030
         TabIndex        =   7
         Top             =   210
         Width           =   855
      End
      Begin VB.OptionButton OptChequeAndHeader 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เช็คพร้อมต้นขั้ว"
         Height          =   285
         Left            =   1380
         TabIndex        =   6
         Top             =   270
         Value           =   -1  'True
         Width           =   1545
      End
      Begin VB.CheckBox chkPrintSlash 
         BackColor       =   &H00FFFFFF&
         Caption         =   "พิมพ์ขีดฆ่า ""หรือผู้ถือ"""
         Height          =   315
         Left            =   1410
         TabIndex        =   5
         Top             =   1050
         Value           =   1  'Checked
         Width           =   2805
      End
      Begin VB.CheckBox chkPrintHeader 
         BackColor       =   &H00FFFFFF&
         Caption         =   "พิมพ์รายละเอียดต้นขั้ว"
         Height          =   315
         Left            =   1410
         TabIndex        =   4
         Top             =   690
         Value           =   1  'Checked
         Width           =   1905
      End
      Begin VB.Label lblReqNo 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "พิมพ์"
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   240
         TabIndex        =   1
         Top             =   270
         Width           =   810
      End
   End
End
Attribute VB_Name = "frmACCS306_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS306_2"
Private Const SCREEN_ID = "ACCS306_2"
Private Const TITLE_NAME = "กำหนดรายละเอียดการพิมพ์เช็ค"

Private mCArray As CgrdArray
Private mCArrayPrinter As CgrdArray
Private mCancel As Boolean
Private mSlash As Boolean
Private mPrintStub As Boolean
Private mHeader As Boolean
Private mPrinterSettingId As String
Private Enum COL
   C_BF_AMT
   C_CF_AMT
   C_CHEQUE_AMT
   C_CHEQUE_DATE
   C_CHEQUE_NO
   C_PAYEE
   C_UPDATE_DATETIME
   C_UPDATE_USER
   C_COUNT
End Enum

Private mCGridEX As CGridEX

Private mCHEQUE_ID As String
Public Property Get Cancel() As Boolean
   Cancel = mCancel
End Property

Public Property Get Slash() As Boolean
   Slash = mSlash
End Property

Public Property Get Header() As Boolean
   Header = mHeader
End Property

Public Property Get PrintWithStub() As Boolean
   PrintWithStub = mPrintStub
End Property

Public Property Get PrinterSettingId() As String
   PrinterSettingId = mPrinterSettingId
End Property

Public Property Let P_CHEQUE_ID(value As String)
   mCHEQUE_ID = value
End Property

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   
   If chkPrintSlash.value = 1 Then
      mSlash = True
   Else
      mSlash = False
   End If
   
   If chkPrintHeader.value = 1 Then
      mHeader = True
   Else
      mHeader = False
   End If
   
   If cboPrinter.listindex > 0 And cboPrinter.Text <> "" Then
      mPrinterSettingId = mCArrayPrinter(cboPrinter.listindex + 1, COL_PRINT_CQ_SETTING.C_PRINT_SETTING_ID)
   Else
      MsgBox GetMsg(Missing_Data, "เครื่องพิมพ์"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      With cboPrinter
        If .Visible And .Enabled Then .SetFocus
      End With
      GoTo BEFORE_EXIT
   End If
   
   mCancel = False
   mPrintStub = OptChequeAndHeader.value
   
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdPrint_Click", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
    
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.lockUI Then Exit Sub

   mCancel = True
   Call InitForm_Style(Me, frmSearch:=False)

   Call LoadCboPrintChequeSetting(cboPrinter, mCArrayPrinter, gUser.ORG_ID)
   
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

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim i As Long
   Dim cls As clsPipeData
   
   LoadData = False
   Set mCArray = New CgrdArray
   Call mCArray.Init(COL.C_COUNT)


   mCArray.Clear
   

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHEQUE_ID", mCHEQUE_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A3_UpdPrintCheque", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   
   '   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, Rowcount, COL.C_COUNT, rcode)
   Call cls.SetValue(COL.C_BF_AMT, "C_BF_AMT")
   Call cls.SetValue(COL.C_CF_AMT, "C_CF_AMT")
   Call cls.SetValue(COL.C_CHEQUE_AMT, "C_CHEQUE_AMT")
   Call cls.SetValue(COL.C_CHEQUE_DATE, "C_CHEQUE_DATE")
   Call cls.SetValue(COL.C_CHEQUE_NO, "C_CHEQUE_NO")
   Call cls.SetValue(COL.C_PAYEE, "C_PAYEE")
   Call cls.SetValue(COL.C_UPDATE_DATETIME, "C_UPDATE_DATETIME")
   Call cls.SetValue(COL.C_UPDATE_USER, "C_UPDATE_USER")
   
'    'Output
   For i = 0 To Rowcount - 1
      ReDim pData(COL.C_COUNT) As String
      ReDim pData(0 To COL.C_COUNT) As String
      pData(COL.C_BF_AMT) = cls.GetValue(COL.C_BF_AMT)
      pData(COL.C_CF_AMT) = cls.GetValue(COL.C_CF_AMT)
      pData(COL.C_CHEQUE_AMT) = cls.GetValue(COL.C_CHEQUE_AMT)
      pData(COL.C_CHEQUE_DATE) = cls.GetValue(COL.C_CHEQUE_DATE)
      pData(COL.C_CHEQUE_NO) = cls.GetValue(COL.C_CHEQUE_NO)
      pData(COL.C_PAYEE) = cls.GetValue(COL.C_PAYEE)
      pData(COL.C_UPDATE_DATETIME) = cls.GetValue(COL.C_UPDATE_DATETIME)
      pData(COL.C_UPDATE_USER) = cls.GetValue(COL.C_UPDATE_USER)
      mCArray.Add pData
   Next i
   
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub OptChequeAndHeader_Click()
On Error GoTo ErrHandle

chkPrintHeader.Enabled = True
chkPrintHeader.value = vbChecked

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OptChequeAndHeader_Click")
   Err.Raise gErrhandler.LastErrNo, "OptChequeAndHeader_Click", gErrhandler.LastErrMsg
End Sub

Private Sub OptChequeOnly_Click()
On Error GoTo ErrHandle

chkPrintHeader.Enabled = False
chkPrintHeader.value = vbUnchecked

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OptChequeOnly_Click")
   Err.Raise gErrhandler.LastErrNo, "OptChequeOnly_Click", gErrhandler.LastErrMsg
End Sub
