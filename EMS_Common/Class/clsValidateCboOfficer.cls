VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsValidateCboOfficer"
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
'   Dim cls As clsValidateCboOfficer
'   Set cls = New clsValidateCboOfficer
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

Const MODULE_NAME As String = "clsValidateCboOfficer"

Private mCbo As Collection
Private mCboCnt As Integer
Private mMsg() As String
Private mOfficeName() As String
Private mRoleName() As String
Private mMsgCnt As Integer
Private mShowMsg As Boolean
Private s As String

Private mGroupName As String

Public Property Let GroupName(pData As String)
   mGroupName = pData
End Property

Private Sub Class_Initialize()
   mCboCnt = 0
   Set mCbo = New Collection
   mMsgCnt = 0
   ReDim mMsg(mMsgCnt)
   mShowMsg = True
   mGroupName = ""
End Sub

Private Sub Class_Terminate()
   Set mCbo = Nothing
End Sub

Public Function AddCombo(cbo As ComboSelect, Optional bValidateOfficerName As Boolean = False) As Boolean
On Error GoTo ErrHandle

   mCbo.Add cbo
   mCboCnt = mCboCnt + 1
   

   If bValidateOfficerName Then
      ReDim Preserve mOfficeName(mCboCnt) As String
      ReDim Preserve mRoleName(mCboCnt) As String
      If Not ValidateOfficeName(cbo.Text, cbo.roleName) Then GoTo BEFORE_EXIT
      mOfficeName(mCboCnt - 1) = cbo.Text
      mRoleName(mCboCnt - 1) = cbo.roleName
   End If
      
      
   AddCombo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddCombo")
   Err.Raise gErrhandler.LastErrNo, "AddCombo", gErrhandler.LastErrMsg
End Function

Public Function Validate() As Boolean
On Error GoTo ErrHandle
   Dim count As Long
   Dim obj As ComboSelect
   
   count = 0
   For Each obj In mCbo

      If Not obj.ValidateData Then
         GoTo NEXT_LOOP
      End If
      
      If obj.listindex < 0 And obj.Text <> "" Then
         Call WriteMsg(obj.roleName, obj.Text)
      End If
      
NEXT_LOOP:
      count = count + 1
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
Public Function IsDupplicate(index As Long) As Boolean
On Error GoTo ErrHandle

   Dim count As Long
   Dim obj As ComboSelect
   Dim cboValidate As ComboSelect
   count = 1
   
   Set cboValidate = mCbo(index)
   For Each obj In mCbo

      If count = index Then
         GoTo NEXT_LOOP
      End If
      
      If cboValidate.Text = obj.Text And cboValidate.Text <> "" Then
         If MsgBox("ชื่อ" & cboValidate.roleName & " ซ้ำ ต้องการบันทึกหรือไม่", vbYesNo + vbQuestion + vbDefaultButton2, "ยืนยัน") = vbNo Then GoTo BEFORE_EXIT
         IsDupplicate = True
         GoTo BEFORE_EXIT
      End If
      
NEXT_LOOP:
      count = count + 1
   Next
   
   IsDupplicate = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "IsDupplicate")
   Err.Raise gErrhandler.LastErrNo, "IsDupplicate", gErrhandler.LastErrMsg
End Function


'พึ่งเพิ่ม 03/05/2013
Public Function IsDupplicate2(ByRef roleName As String) As Boolean
On Error GoTo ErrHandle
   Dim index As Long
   Dim indexChk As Long
   Dim obj As ComboSelect
   Dim cboValidate As ComboSelect
   
   IsDupplicate2 = False
   If mCbo.count = 1 Then GoTo BEFORE_EXIT
   index = 1
   For Each obj In mCbo
      If index = mCbo.count Then GoTo BEFORE_EXIT
      For indexChk = (index + 1) To mCbo.count
         Set cboValidate = mCbo(indexChk)
         If obj.Text = cboValidate.Text And obj.Text <> "" Then
            roleName = obj.roleName
            IsDupplicate2 = True
            GoTo BEFORE_EXIT
         End If
      Next
      index = index + 1
   Next
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "IsDupplicate")
   Err.Raise gErrhandler.LastErrNo, "IsDupplicate", gErrhandler.LastErrMsg
End Function



Private Function ValidateOfficeName(offName As String, roleName As String) As Boolean
On Error GoTo ErrHandle
   Dim i As Long
ValidateOfficeName = False
   

   
   For i = 0 To UBound(mOfficeName) - 1
      If mOfficeName(i) = "" Then
         GoTo NEXT_LOOP
      End If
      If offName = mOfficeName(i) And offName <> "" Then
         Call GetResMsg(0, "ชื่อ" & roleName & " ซ้ำ โปรดระบุใหม่", , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
NEXT_LOOP:
   Next i
ValidateOfficeName = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateOfficeName")
   Err.Raise gErrhandler.LastErrNo, "ValidateOfficeName", gErrhandler.LastErrMsg
End Function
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

   If mGroupName <> "" Then
      s = "รายชื่อ" & mGroupName & " ไม่อยู่ในทะเบียนเจ้าหน้าที่"
   Else
      s = "รายชื่อไม่อยู่ในทะเบียนเจ้าหน้าที่"
   End If
   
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

