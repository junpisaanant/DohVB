Attribute VB_Name = "modCombo"
Option Explicit
Private Const MODULE_NAME = "modCombo"


' Combo ส่วนกลาง/ส่วนภูมิภาค
Public Function LoadDataCboRenterOrgCenter(ByRef cboName As ComboBox, ByRef pData() As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim i As Long

   LoadDataCboRenterOrgCenter = False

   cboName.Clear
   ReDim pData(1, 1) As String
   
   With cboName
      .Clear
      .AddItem gOrgCenter.Org_Center_Y_Name
      .AddItem gOrgCenter.Org_Center_N_Name
   End With
   
      pData(0, 0) = gOrgCenter.Org_Center_Y_Code
      pData(0, 1) = gOrgCenter.Org_Center_Y_Name
      pData(1, 0) = gOrgCenter.Org_Center_N_Code
      pData(1, 1) = gOrgCenter.Org_Center_N_Name
   
   LoadDataCboRenterOrgCenter = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCboRenterOrgCenter")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCbo_RentType", gErrhandler.LastErrMsg
End Function


Public Function GetListIndexByText(ByRef cbo As ComboBox) As Long
On Error GoTo ErrHandle
   Dim i As Long
   Dim txt As String
   txt = cbo.Text
   
   If cbo.Text = "" Then
      GetListIndexByText = -1
      GoTo BEFORE_EXIT
   End If
   
   If cbo.listindex <> -1 Then
      GetListIndexByText = cbo.listindex
      GoTo BEFORE_EXIT
   End If
   GetListIndexByText = -1
   For i = 0 To cbo.ListCount
      If txt = cbo.List(i) Then
         GetListIndexByText = i
         cbo.listindex = i
         GoTo BEFORE_EXIT
      End If
   Next i
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetListIndexByText")
   Err.Raise gErrhandler.LastErrNo, "GetListIndexByText", gErrhandler.LastErrMsg
End Function

Public Function CheckListIndexByText(ByRef cbo As ComboBox, txt As String) As Long
On Error GoTo ErrHandle
   Dim i As Long

   CheckListIndexByText = -1
   For i = 0 To cbo.ListCount - 1
      If txt = cbo.List(i) Then
         CheckListIndexByText = i
         cbo.listindex = i
         GoTo BEFORE_EXIT
      End If
   Next i
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckListIndexByText")
   Err.Raise gErrhandler.LastErrNo, "CheckListIndexByText", gErrhandler.LastErrMsg
End Function

' Combo ประเภทผู้เช่า
Public Function LoadDataCboRenterType(ByRef cboName As ComboBox _
                                                                                   , ByRef pData() As String _
                                                                                   , Optional ByVal sFlagShow As Boolean = True _
                                                                               , Optional ByVal sFlagFreeNull As Boolean = True _
                                                                               , Optional isListCount As Long = 0) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim i As Long

   LoadDataCboRenterType = False

   cboName.Clear
   If sFlagShow Then
      ReDim pData(4, 1) As String
      isListCount = 5
   Else
      If sFlagFreeNull Then
         ReDim pData(3, 1) As String
         isListCount = 4
      Else
         ReDim pData(2, 1) As String
         isListCount = 3
      End If
   End If

   If sFlagShow Then
      With cboName
         .Clear
         .AddItem ""
         .AddItem gRenterType.Doh_Renter_Name
         .AddItem gRenterType.Other_Gov_Renter_Name
         .AddItem gRenterType.Jur_Renter_Name
         .AddItem gRenterType.Per_Renter_Name
      End With
   Else
      If sFlagFreeNull Then
         With cboName
            .Clear
            .AddItem ""
            .AddItem gRenterType.Other_Gov_Renter_Name
            .AddItem gRenterType.Jur_Renter_Name
            .AddItem gRenterType.Per_Renter_Name
         End With
      Else
         With cboName
            .Clear
            .AddItem gRenterType.Other_Gov_Renter_Name
            .AddItem gRenterType.Jur_Renter_Name
            .AddItem gRenterType.Per_Renter_Name
         End With
      End If
   End If


   If sFlagShow Then
      pData(0, 0) = ""
      pData(0, 1) = ""
      pData(1, 0) = gRenterType.Doh_Renter
      pData(1, 1) = gRenterType.Doh_Renter_Name
      pData(2, 0) = gRenterType.Other_Gov_Renter
      pData(2, 1) = gRenterType.Other_Gov_Renter_Name
      pData(3, 0) = gRenterType.Jur_Renter
      pData(3, 1) = gRenterType.Jur_Renter_Name
      pData(4, 0) = gRenterType.Per_Renter
      pData(4, 1) = gRenterType.Per_Renter_Name
   Else
      If sFlagFreeNull Then
         pData(0, 0) = ""
         pData(0, 1) = ""
         pData(1, 0) = gRenterType.Other_Gov_Renter
         pData(1, 1) = gRenterType.Other_Gov_Renter_Name
         pData(2, 0) = gRenterType.Jur_Renter
         pData(2, 1) = gRenterType.Jur_Renter_Name
         pData(3, 0) = gRenterType.Per_Renter
         pData(3, 1) = gRenterType.Per_Renter_Name
      Else
         pData(0, 0) = gRenterType.Other_Gov_Renter
         pData(0, 1) = gRenterType.Other_Gov_Renter_Name
         pData(1, 0) = gRenterType.Jur_Renter
         pData(1, 1) = gRenterType.Jur_Renter_Name
         pData(2, 0) = gRenterType.Per_Renter
         pData(2, 1) = gRenterType.Per_Renter_Name
      End If
   End If

   LoadDataCboRenterType = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCboRenterType")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCboRenterType", gErrhandler.LastErrMsg
End Function


' Combo ความสำคัญ
Public Function LoadDataCboReqPriority(ByRef cboName As ComboBox, ByRef pData() As String, _
                                                                              Optional pCount As Long = 0, _
                                                                              Optional isRequireStatus_Y As Boolean = False, _
                                                                              Optional haveEmptyRow As Boolean = False) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim ColCount As Long
Dim sData As String
Dim sData2 As String
Dim cls As clsPipeData
Dim i As Long

   LoadDataCboReqPriority = False
   
   cboName.Clear
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT
   
   ' Call Service
   If Not CallService(gSaSc, "E1_LstReqPriority", pSASD, rcode, CALL_SERVICE_TIMEOUT + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   sData2 = SASDGetValue(gSaSc, rcode, "COL_COUNT")
   RowCount = val(sData)
   ColCount = val(sData2)

   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, RowCount, ColCount, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(0, "REQ_PRIORITY_NO")
   Call cls.SetValue(1, "REQ_PRIORITY_DESC")
   Call cls.SetValue(2, "POINT")
   
   If RowCount < 1 Then GoTo BEFORE_EXIT

   If haveEmptyRow Then
      ReDim pData(RowCount, ColCount) As String
      pData(0, 0) = ""
      pData(0, 1) = ""
      pData(0, 2) = ""
      Call cboName.AddItem(pData(0, 1), 0)
      For i = 1 To RowCount
         pData(i, 0) = cls.GetValue(0)
         pData(i, 1) = cls.GetValue(1)
         pData(i, 2) = cls.GetValue(2)
         Call cboName.AddItem(pData(i, 2) & " : " & pData(i, 1), i)
      Next i
      RowCount = RowCount + 1
   Else
      ReDim pData(RowCount - 1, ColCount) As String
      For i = 0 To RowCount - 1
         pData(i, 0) = cls.GetValue(0)
         pData(i, 1) = cls.GetValue(1)
         pData(i, 2) = cls.GetValue(2)
         Call cboName.AddItem(pData(i, 2) & " : " & pData(i, 1), i)
      Next i
   End If
   
   pCount = RowCount
   
   LoadDataCboReqPriority = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCboReqPriority")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCboReqPriority", gErrhandler.LastErrMsg

End Function

' Combo อัตรากำลัง
Public Function LoadDataCboEquipSetType(ByRef cboName As ComboBox, ByRef pData() As String, _
                                    Optional isRequireStatus_Y As Boolean = False) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim ColCount As Long
Dim sData As String
Dim sData2 As String
Dim cls As clsPipeData
Dim i As Long

   LoadDataCboEquipSetType = False
   
   cboName.Clear
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT
   
   ' Call Service
   If Not CallService(gSaSc, "E1_LstEquipSetType", pSASD, rcode, CALL_SERVICE_TIMEOUT + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   sData2 = SASDGetValue(gSaSc, rcode, "COL_COUNT")
   RowCount = val(sData)
   ColCount = val(sData2)

   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, RowCount, 2, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(0, "EQ_SET_TYPE_CODE")
   Call cls.SetValue(1, "EQ_SET_TYPE_NAME")

   If RowCount < 1 Then GoTo BEFORE_EXIT

   ReDim pData(RowCount - 1, 2) As String

   For i = 0 To RowCount - 1
      pData(i, 0) = cls.GetValue(0)
      pData(i, 1) = cls.GetValue(1)
      Call cboName.AddItem(pData(i, 1), i)
   Next i
   
   LoadDataCboEquipSetType = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCboEquipSetType")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCboEquipSetType", gErrhandler.LastErrMsg

End Function


' Combo รูปแบบอัตรากำลัง
Public Function LoadDataCboFramePattern(ByRef cboName As ComboBox, ByRef pData() As String, _
                                                                                        ByRef pEqFrameID As String, _
                                                                                        Optional isRequireStatus_Y As Boolean = False, _
                                                                                        Optional pCount As Long = 0) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim ColCount As Long
Dim sData As String
Dim sData2 As String
Dim cls As clsPipeData
Dim pStatus As String
Dim i As Long

   LoadDataCboFramePattern = False
   
   cboName.Clear
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If isRequireStatus_Y Then
      pStatus = ACTIVE_CODE
   Else
      pStatus = CANCEL_CODE
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "EQ_FRAME_ID", pEqFrameID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", pStatus) Then GoTo BEFORE_EXIT
   
   ' Call Service
   If Not CallService(gSaSc, "E1_LstFramePattern", pSASD, rcode, CALL_SERVICE_TIMEOUT + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   sData2 = SASDGetValue(gSaSc, rcode, "COL_COUNT")
   RowCount = val(sData)
   ColCount = val(sData2)

   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, RowCount, 2, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(0, "PATTERN_ID")
   Call cls.SetValue(1, "PATTERN_NAME")

   If RowCount < 1 Then GoTo BEFORE_EXIT

   ReDim pData(RowCount - 1, 2) As String

   For i = 0 To RowCount - 1
      pData(i, 0) = cls.GetValue(0)
      pData(i, 1) = cls.GetValue(1)
      Call cboName.AddItem(pData(i, 1), i)
      pCount = i + 1
   Next i
   
   LoadDataCboFramePattern = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCboFramePattern")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCboFramePattern", gErrhandler.LastErrMsg

End Function


' Combo รูปแบบอัตรากำลัง แบบไม่ต้องส่ง Combo
Public Function LoadDataCboFramePatternNotCombo(ByRef pData() As String, _
                                                                                        ByRef pEqFrameID As String, _
                                                                                        Optional isRequireStatus_Y As Boolean = False, _
                                                                                        Optional pCount As Long = 0) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim ColCount As Long
Dim sData As String
Dim sData2 As String
Dim cls As clsPipeData
Dim pStatus As String
Dim i As Long

   LoadDataCboFramePatternNotCombo = False
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If isRequireStatus_Y Then
      pStatus = ACTIVE_CODE
   Else
      pStatus = CANCEL_CODE
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "EQ_FRAME_ID", pEqFrameID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", pStatus) Then GoTo BEFORE_EXIT
   
   ' Call Service
   If Not CallService(gSaSc, "E1_LstFramePattern", pSASD, rcode, CALL_SERVICE_TIMEOUT + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   sData2 = SASDGetValue(gSaSc, rcode, "COL_COUNT")
   RowCount = val(sData)
   ColCount = val(sData2)

   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, RowCount, 3, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(0, "PATTERN_ID")
   Call cls.SetValue(1, "PATTERN_NAME")
   Call cls.SetValue(2, "PROJECT_QTY")

   If RowCount < 1 Then GoTo BEFORE_EXIT

   ReDim pData(RowCount - 1, 3) As String

   For i = 0 To RowCount - 1
      pData(i, 0) = cls.GetValue(0)
      pData(i, 1) = cls.GetValue(1)
      pData(i, 2) = cls.GetValue(2)
      pCount = i + 1
   Next i
   
   LoadDataCboFramePatternNotCombo = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCboFramePatternNotCombo")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCboFramePatternNotCombo", gErrhandler.LastErrMsg
End Function


' Combo ประเภทหน่วยงาน
Public Function LoadDataCboRenterOrgType(ByRef cboName As ComboBox, ByRef pData2() As String, _
                                    Optional isRequireStatus_Y As Boolean = False, _
                                    Optional isListCount As Long = 0) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim ColCount As Long
Dim sData As String
Dim pData(1) As String
Dim i As Long
Dim cls As clsPipeData

   LoadDataCboRenterOrgType = False
   cboName.Clear
   Erase pData2
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E2_LstRenterOrgType", pSASD, rcode, CALL_SERVICE_TIMEOUT + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   RowCount = val(sData)
   
   sData = gSaSc.SASDGetValue(rcode, "COL_COUNT")
   ColCount = val(sData)
   
   If RowCount = 0 Then GoTo BEFORE_EXIT
   cboName.Clear
   Erase pData2
   ReDim pData2(RowCount - 1, 3) As String

   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, RowCount, ColCount, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(0, "RENTER_ORG_TYPE_CODE")
   Call cls.SetValue(1, "RENTER_ORG_TYPE_NAME")
   Call cls.SetValue(2, "REMARK")
   Call cls.SetValue(3, "STATUS")
   
   For i = 0 To RowCount - 1
      pData2(i, 0) = cls.GetValue(0)
      pData2(i, 1) = cls.GetValue(1)
      pData2(i, 2) = cls.GetValue(2)
      pData2(i, 3) = cls.GetValue(3)

      Call cboName.AddItem(pData2(i, 1), i)
      isListCount = i
   Next i
   
   LoadDataCboRenterOrgType = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCboRenterOrgType")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCboRenterOrgType", gErrhandler.LastErrMsg
End Function


' Combo จังหวัด
Public Function LoadDataCboProvince(ByRef cboName As ComboBox, ByRef pData2() As String, _
                                    Optional isRequireStatus_Y As Boolean = False, _
                                    Optional isListCount As Long = 0) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData(1) As String
Dim i As Long

   LoadDataCboProvince = False
   cboName.Clear
   Erase pData2
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORDER_BY", "N") Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_LstProvince", pSASD, rcode, CALL_SERVICE_TIMEOUT + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   sData = gSaSc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)
   If RowCount = 0 Then GoTo BEFORE_EXIT
   cboName.Clear
   Erase pData2
   ReDim pData2(RowCount - 1, 3) As String
   For i = 0 To RowCount - 1
      pData2(i, 0) = SASDGetValue_Array(gSaSc, rcode, "PRV_ID", i)
      pData2(i, 1) = SASDGetValue_Array(gSaSc, rcode, "PRV_CODE", i)
      pData2(i, 2) = SASDGetValue_Array(gSaSc, rcode, "STATUS", i)
      pData2(i, 3) = SASDGetValue_Array(gSaSc, rcode, "PRV_NAME", i)
      pData(0) = SASDGetValue_Array(gSaSc, rcode, "PRV_NAME", i)
      Call cboName.AddItem(pData(0), i)
      isListCount = i
   Next i
   LoadDataCboProvince = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCboProvince")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCboProvince", gErrhandler.LastErrMsg
End Function

Public Function LoadCboOrgListTask(cbo As ComboBox, data() As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim i As Long
LoadCboOrgListTask = False
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "USER_ID", gUser.UserID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "ORG_LstTaskOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   sData = gSaSc.SASDGetValue(rcode, "RECORD_COUNT")
   RowCount = val(sData)
   ReDim data(RowCount, 1) As String
   
   cbo.Clear
   ' add first index as ""
   data(0, 0) = ""
   data(0, 1) = ""
   Call cbo.AddItem("")
   For i = 1 To RowCount
      data(i, 0) = gSaSc.SASDGetValue(rcode, "ORG_TASK_CODE[" & i - 1 & "]")
      data(i, 1) = gSaSc.SASDGetValue(rcode, "ORG_TASK_NAME[" & i - 1 & "]")
      Call cbo.AddItem(data(i, 1))
   Next i
   
LoadCboOrgListTask = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboOrgListTask")
   Err.Raise gErrhandler.LastErrNo, "LoadCboOrgListTask", gErrhandler.LastErrMsg
End Function

Public Function LoadComboMonth(combo As ComboBox) As Boolean
On Error GoTo ErrHandle
 LoadComboMonth = False
   Dim i As Long
   
   combo.Clear
   
   For i = 1 To 12
      combo.AddItem (LongMonthTH(i))
   Next i
   
 LoadComboMonth = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadComboMonth")
   Err.Raise gErrhandler.LastErrNo, "LoadComboMonth", gErrhandler.LastErrMsg
End Function

Public Function LoadComboBudgetMonth(combo As ComboBox, Optional bIncludeNumber As Boolean = False, Optional bInsertFree As Boolean) As Boolean
On Error GoTo ErrHandle
 LoadComboBudgetMonth = False
   Dim i As Long
   Dim count As Long
   
   combo.Clear
   
   If bInsertFree Then
      combo.AddItem ""
   End If
   
   count = 1
   For i = 10 To 12
      combo.AddItem (IIf(bIncludeNumber, Format(count, "00") & " - ", "") & LongMonthTH(i))
      count = count + 1
   Next i
   
   For i = 1 To 9
      combo.AddItem (IIf(bIncludeNumber, Format(count, "00") & " - ", "") & LongMonthTH(i))
      count = count + 1
   Next i
   
 LoadComboBudgetMonth = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadComboBudgetMonth")
   Err.Raise gErrhandler.LastErrNo, "LoadComboBudgetMonth", gErrhandler.LastErrMsg
End Function

Public Function GetIndexOfCboBudgetMonth(cboBudgetMonth As ComboBox, output As String) As Boolean
On Error GoTo ErrHandle
Dim PlusOne As Integer
GetIndexOfCboBudgetMonth = False

   If cboBudgetMonth.List(0) = "" Then
      PlusOne = 1
   End If

   If cboBudgetMonth.Text = "" Then
      output = ""
   Else
      output = (GetListIndexByText(cboBudgetMonth) + (10 - PlusOne)) Mod 12
      If output = 0 Then output = 12
      If Len(output) <> 2 Then output = "0" & output
   End If

GetIndexOfCboBudgetMonth = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetIndexOfCboBudgetMonth")
   Err.Raise gErrhandler.LastErrNo, "GetIndexOfCboBudgetMonth", gErrhandler.LastErrMsg
End Function

Public Function GetIndexOfCboMonth(cboMonth As ComboBox, output As String)
On Error GoTo ErrHandle

   If cboMonth.Text = "" Then
      output = ""
   Else
      If cboMonth.List(0) = "" Then
         output = Format$(GetListIndexByText(cboMonth), "00")
      Else
         output = Format(GetListIndexByText(cboMonth) + 1, "00")
      End If
      If Len(output) <> 2 Then output = "0" & output
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetIndexOfCboMonth")
   Err.Raise gErrhandler.LastErrNo, "GetIndexOfCboMonth", gErrhandler.LastErrMsg
End Function

Public Function InitComboEQStatus(ByRef cbo As ComboBox, mScreenID As String) As Boolean
On Error GoTo ErrHandle
InitComboEQStatus = False

'Public Const EQ_STATUS_C = "C"
'Public Const EQ_STATUS_A = "A"
'Public Const EQ_STATUS_B = "B"
'Public Const EQ_STATUS_J = "J"
'Public Const EQ_STATUS_D = "D"
'Public Const EQ_STATUS_E = "E"
'Public Const EQ_STATUS_I = "I"
'Public Const EQ_STATUS_F = "F"
'Public Const EQ_STATUS_G = "G"
'Public Const EQ_STATUS_H = "H"
'
'Public Const EQ_STATUS_C_DESC = "ว่าง"
'Public Const EQ_STATUS_A_DESC = "เช่า"
'Public Const EQ_STATUS_B_DESC = "อยู่ระหว่างซ่อม"
'Public Const EQ_STATUS_J_DESC = "รอซ่อม"
'Public Const EQ_STATUS_D_DESC = "อยู่ระหว่างดำเนินการขออนุมัติจำหน่าย"
'Public Const EQ_STATUS_E_DESC = "อนุมัติจำหน่ายแล้ว"
'Public Const EQ_STATUS_I_DESC = "จำหน่ายแล้ว"
'Public Const EQ_STATUS_F_DESC = "Lock เครื่องจักรกล"
'Public Const EQ_STATUS_G_DESC = "สูญหาย"
'Public Const EQ_STATUS_H_DESC = "โอนย้ายเข้างานเงินทุน"
   'cbo.Style = 2 ''Dropdown Combo
   Select Case mScreenID
     Case "EMSS204-F"
               cbo.AddItem EQ_STATUS_B_DESC
               cbo.AddItem EQ_STATUS_J_DESC
               cbo.AddItem EQ_STATUS_D_DESC
               cbo.AddItem EQ_STATUS_E_DESC
               cbo.AddItem EQ_STATUS_I_DESC
               cbo.AddItem EQ_STATUS_F_DESC
               cbo.AddItem EQ_STATUS_G_DESC
               
     Case "EMSS204-B"
               cbo.AddItem EQ_STATUS_B_DESC
               cbo.AddItem EQ_STATUS_J_DESC
               cbo.AddItem EQ_STATUS_D_DESC
               cbo.AddItem EQ_STATUS_E_DESC
               cbo.AddItem EQ_STATUS_I_DESC
               cbo.AddItem EQ_STATUS_F_DESC
               cbo.AddItem EQ_STATUS_G_DESC
               cbo.AddItem EQ_STATUS_H_DESC
     
     Case Else: GoTo BEFORE_EXIT
     
   End Select

InitComboEQStatus = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitComboEQStatus")
   Err.Raise gErrhandler.LastErrNo, "InitComboEQStatus", gErrhandler.LastErrMsg
End Function
Public Function GetEQStatusCode(cbo As ComboBox) As String
On Error GoTo ErrHandle
   GetEQStatusCode = ""
   

   Select Case cbo.Text
      Case EQ_STATUS_C_DESC: GetEQStatusCode = EQ_STATUS_C
      Case EQ_STATUS_A_DESC: GetEQStatusCode = EQ_STATUS_A
      Case EQ_STATUS_B_DESC: GetEQStatusCode = EQ_STATUS_B
      Case EQ_STATUS_J_DESC: GetEQStatusCode = EQ_STATUS_J
      Case EQ_STATUS_D_DESC: GetEQStatusCode = EQ_STATUS_D
      Case EQ_STATUS_E_DESC: GetEQStatusCode = EQ_STATUS_E
      Case EQ_STATUS_I_DESC: GetEQStatusCode = EQ_STATUS_I
      Case EQ_STATUS_F_DESC: GetEQStatusCode = EQ_STATUS_F
      Case EQ_STATUS_G_DESC: GetEQStatusCode = EQ_STATUS_G
      Case EQ_STATUS_H_DESC: GetEQStatusCode = EQ_STATUS_H
      Case Else: GetEQStatusCode = ""
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetEQStatusCode")
   Err.Raise gErrhandler.LastErrNo, "GetEQStatusCode", gErrhandler.LastErrMsg
End Function

'Public Function LoadCboProvince() As Boolean
'On Error GoTo ErrHandle
'Dim pSASD As Long
'Dim rcode As Long
'Dim RowCount As Long
'Dim sData As String
'Dim pData(1) As String
'Dim i As Long
'
'   LoadCboProvince = False
'   cboProvince.Clear
'   Erase mProvince
'
'   pSASD = gSASc.SASDAlloc
'   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSASc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSASc, pSASD, "ORDER_BY", "N") Then GoTo BEFORE_EXIT
'   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
''   rcode = gSASc.CallService("E1_LstProvince", pSASD, 360)
''
''   If rcode <= 0 Then
''      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_LstProvince" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
''      GoTo BEFORE_EXIT
''   End If
'   If Not CallService(gSASc, "E1_LstProvince", pSASD, rcode, CALL_SERVICE_TIMEOUT + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT
'
'   If Not SASDShow_Return_Get(gSASc, rcode, , , False) Then GoTo BEFORE_EXIT
'   sData = gSASc.SASDGetValue(rcode, "ROWS")
'   RowCount = val(sData)
'   If RowCount = 0 Then GoTo BEFORE_EXIT
'   cboProvince.Clear
'   Erase mProvince
'   ReDim mProvince(RowCount - 1, 3) As String
'   For i = 0 To RowCount - 1
'      mProvince(i, 0) = SASDGetValue_Array(gSASc, rcode, "PRV_ID", i)
'      mProvince(i, 1) = SASDGetValue_Array(gSASc, rcode, "PRV_CODE", i)
'      mProvince(i, 2) = SASDGetValue_Array(gSASc, rcode, "STATUS", i)
'      mProvince(i, 3) = SASDGetValue_Array(gSASc, rcode, "PRV_NAME", i)
'      pData(0) = SASDGetValue_Array(gSASc, rcode, "PRV_NAME", i)
'      Call cboProvince.AddItem(pData(0), i)
'   Next i
'   LoadCboProvince = True
'
'BEFORE_EXIT:
'   Call CallSASDFree(gSASc, pSASD, rcode)
'   Exit Function
'ErrHandle:
'   Call CallSASDFree(gSASc, pSASD, rcode)
'   Call gErrhandler.LogError(MODULE_NAME, "LoadCboProvince")
'   Err.Raise gErrhandler.LastErrNo, "LoadCboProvince", gErrhandler.LastErrMsg
'End Function



