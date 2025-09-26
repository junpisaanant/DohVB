VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsValidateCboOfficerAcc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'   ' *************** brief  *************** '
'   ใน ComboSelect มี Property ที่ class จะสนใจนำมาใช้ดังนี้
'     # RoleName = ชื่อตำแหน่ง (สำหรับแจ้งเตือนชื่อตำแหน่ง)
'     # ValidateData = Flag ให้เลือกว่าจะ Validate หรือไม่ ถ้า set เป็น false จะไม่ validate ข้อมูลให้
'
'   Output
'     # True กรณี Validate ข้อมูลผ่าน หรือ User ตกลงทำงานต่อโดยไม่สนใจ
'     # False กรณี Validate ไม่ผ่านและ User ไม่ยอมทำงานต่อ
'
'   ' *************** how to *************** '
'   Dim cls As clsValidateCboOfficerAcc
'   Set cls = New clsValidateCboOfficerAcc
'
'   Call cls.AddCombo(cboCommittee_min1)
'   Call cls.AddCombo(cboCommittee_min2)
'   Call cls.AddCombo(cboCommittee_min3)
'
'   If Not cls.Validate() Then
'      Set cls = Nothing
'      GoTo BEFORE_EXIT
'   End If
'
'   Set cls = Nothing
'
'   ' *************************************** '
'   ' *************************************** '

Const MODULE_NAME As String = "clsValidateCboOfficerAcc"

Private mCbo As Collection
Private mCboCnt As Integer
Private mMsg() As String
Private mMsgCnt As Integer
Private mShowMsg As Boolean
Private s As String

Private Sub Class_Initialize()
   mCboCnt = 0
   Set mCbo = New Collection
   mMsgCnt = 0
   ReDim mMsg(mMsgCnt)
   mShowMsg = True
End Sub

Private Sub Class_Terminate()
   Set mCbo = Nothing
End Sub

Public Function AddCombo(cbo As ComboSelect) As Boolean
On Error GoTo ErrHandle

   mCbo.Add cbo
   mCboCnt = mCboCnt + 1
   
   AddCombo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddCombo")
   Err.Raise gErrhandler.LastErrNo, "AddCombo", gErrhandler.LastErrMsg
End Function

Public Function Validate() As Boolean
On Error GoTo ErrHandle

   Dim obj As ComboSelect
   
   For Each obj In mCbo
      If Not obj.ValidateData Then
         GoTo NEXT_LOOP
      End If
      
      If obj.listindex < 0 And obj.Text <> "" Then
         Call WriteMsg(obj.RoleName, obj.Text)
      End If
      
NEXT_LOOP:
   Next
   
   Validate = ShowMsg()

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate")
   Err.Raise gErrhandler.LastErrNo, "Validate", gErrhandler.LastErrMsg
End Function

Private Sub WriteMsg(tag As String, value As String)
On Error GoTo ErrHandle

   s = ""
   s = CStr(mMsgCnt + 1) + ". " + tag + " " + value
   ReDim Preserve mMsg(mMsgCnt)
   mMsg(mMsgCnt) = s
   mMsgCnt = mMsgCnt + 1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "WriteMsg")
   Err.Raise gErrhandler.LastErrNo, "WriteMsg", gErrhandler.LastErrMsg
End Sub

Private Function ShowMsg() As Boolean
On Error GoTo ErrHandle
   ShowMsg = False

   If Not mShowMsg Then
      ShowMsg = True
      GoTo BEFORE_EXIT
   End If

   If mMsgCnt <= 0 Then
      ShowMsg = True
      GoTo BEFORE_EXIT
   End If

   Dim i As Integer

   s = "รายชื่อไม่อยู่ในทะเบียนเจ้าหน้าที่"
   
   For i = 0 To mMsgCnt - 1
      s = s & vbCrLf & mMsg(i)
   Next
   
   s = s & vbCrLf & "ต้องการดำเนินการต่อหรือไม่"

   If MsgBox(s, vbOKCancel, "รายชื่อไม่อยู่ในทะเบียน") = vbCancel Then
      GoTo BEFORE_EXIT
   End If
   
   ShowMsg = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetMsg")
   Err.Raise gErrhandler.LastErrNo, "GetMsg", gErrhandler.LastErrMsg
End Function

