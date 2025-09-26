VERSION 5.00
Begin VB.Form frmEMSS351a 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   1440
   ClientLeft      =   5250
   ClientTop       =   4785
   ClientWidth     =   4500
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1440
   ScaleWidth      =   4500
   Begin VB.ComboBox cboServiceCar 
      Height          =   315
      Left            =   2130
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   510
      Width           =   1875
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   300
      Left            =   120
      TabIndex        =   1
      Top             =   1020
      Width           =   1100
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   3240
      TabIndex        =   2
      Top             =   1020
      Width           =   1100
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "หมายเลขรถบริการหล่อลื่น"
      Height          =   255
      Left            =   300
      TabIndex        =   4
      Top             =   540
      Width           =   1845
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "เลือกรถบริการหล่อลื่น ที่ต้องการโอนไป"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   3
      Top             =   120
      Width           =   3225
   End
End
Attribute VB_Name = "frmEMSS351a"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mMP As Long
Private mSelect As Boolean
Private mDohId As String
Private mDohNo As String
Private maDohCarId() As String
Private mRecordCount As Long

Private Const TITLE_NAME As String = "เลือกรถบริการหล่อลื่น"
Private Const MODULE_NAME As String = "frmEMSS351a"
Private mLock As clsLockUI

Private Sub cmdClose_Click()
On Error GoTo ErrHandle

   Me.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   Dim lngSelect As Long

   lngSelect = cboServiceCar.listindex

   mSelect = True
   mDohId = maDohCarId(lngSelect)
   mDohNo = cboServiceCar.List(lngSelect)
   Me.Hide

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
   Call mLock.init(Me)
   
   mMP = Screen.MousePointer
   Screen.MousePointer = vbDefault

   Call InitForm_Style(Me, True, True)
   Call CenterForm(Me)

   Me.Caption = TITLE_NAME & " [" & SCREENNO(MODULE_NAME) & "]"
   
   cmdSelect.enabled = False
   If Not ListLubricateCar Then
      GoTo BEFORE_EXIT
   End If
   If mRecordCount > 1 Then
      cmdSelect.enabled = True
   Else
      cmdSelect.enabled = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ListLubricateCar() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strServiceType As String
   Dim strDohNo As String
   Dim strDohId As String

   ListLubricateCar = False
   
   strServiceName = "E3_LstLubricateCar"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "1") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   mRecordCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT"))
   ReDim maDohCarId(mRecordCount) As String

   cboServiceCar.Clear
   lngRow = 0
   For i = 0 To mRecordCount - 1
     
      If mDohId <> SASDGetValue_Array(gSASc, lngSout, "DOH_ID", i) Then
         maDohCarId(lngRow) = SASDGetValue_Array(gSASc, lngSout, "DOH_ID", i)
         strDohNo = SASDGetValue_Array(gSASc, lngSout, "DOH_NO", i)
         If Len(strDohNo) = gBudgetEquipType.Gov_DOH_NO_Lenght Then
            strDohNo = FormatMask(strDohNo, gConstMachineMask8)
         Else
            strDohNo = FormatMask(strDohNo, gConstMachineMask9)
         End If
         strServiceType = SASDGetValue_Array(gSASc, lngSout, "SERVICE_TYPE", i)
         cboServiceCar.AddItem strDohNo
         
         lngRow = lngRow + 1
      End If
   Next i
   
   If cboServiceCar.ListCount > 0 Then
      cboServiceCar.listindex = 0
   End If
   
   ListLubricateCar = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListLubricateCar")
   err.Raise gErrhandler.LastErrNo, "ListLubricateCar", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Screen.MousePointer = mMP
   Set frmEMSS351a = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Property Let DohId(id As String)
   mDohId = id
End Property

Public Property Get DohId() As String
   DohId = mDohId
End Property

Public Property Get DohNo() As String
   DohNo = mDohNo
End Property

Public Property Get Selected() As Boolean
   Selected = mSelect
End Property
