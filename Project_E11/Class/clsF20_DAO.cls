VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsF20_DAO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Private Const MODULE_NAME As String = "clsF20"

Private serviceName As String

Public Enum LST_F20
   COL_F20_ID = 0
   COL_F20_NO
   COL_F20_DATE
   COL_COUNT
End Enum

Public Enum SRH_F20
   COL_F20_NO = 0
   COL_F20_DATE
   COL_F101_NO
   COL_F101_DATE
   COL_PROCURE_METHOD
   COL_REF_DOC_NO
   COL_REF_DOC_DATE
   COL_F109_NO
   COL_F109_DATE
   COL_F128_NO
   COL_F128_DATE
   COL_TOT_AMT
   COL_COUNT
End Enum

Public Enum REF_F20
   COL_QUANTITY = 0
   COL_UNIT_ID
   COL_UNIT_NAME
   COL_ORDER_DETAIL
   COL_LAST_PRICE_DATE
   COL_LAST_PRICE
   COL_LAST_PRICE_NOVAT
   COL_QUOTATION_PRICE
   COL_TOT_QUOTATION_PRICE
   COL_COUNT
End Enum

Public Enum REF_F20_E
   COL_EQ_TYPE_CODE = REF_F20.COL_COUNT
   COL_EQ_TYPE_NAME
   COL_COUNT
End Enum

Public Enum REF_F20_P
   COL_OFF_EQ_TYPE_CODE = REF_F20.COL_COUNT
   COL_OFF_EQ_TYPE_NAME
   COL_ASSET_OFF_EQ_ID
   COL_ASSET_OFF_EQ_CODE
   COL_ASSET_OFF_EQ_NAME
   COL_COUNT
End Enum

Public Enum REPEMSFB01_DETAIL
   COL_F20_ORDER_NO = 0
   COL_QUANTITY
   COL_UNIT_NAME
   COL_ORDER_DETAIL
   COL_QUOTATION_PRICE
   COL_TOT_QUOTATION_PRICE
   COL_REAL_PRICE
   COL_TOT_REAL_PRICE
   COL_COUNT
End Enum

Public Function LstF20(f20_data As clsF20_DTO) As Boolean
On Error GoTo ErrHandle
    
   LstF20 = False
   
   If f20_data Is Nothing Then GoTo BEFORE_EXIT
   
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   Dim retMsg As String

   Dim i As Integer
   Dim j As Integer
   Dim rowCount As Integer
   Dim colCount As Integer
   
   Dim pdata() As String
   Dim cArray As CgrdArray
   Dim clsPipe As clsPipeData
      
   serviceName = "E11_LstF20"
   
   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "DOC_STATUS", gSTATUS_CANCEL) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   
   f20_data.SET_RET_CODE = retCode
   
   If val(SASDGetValue(gSaSc, sOut, "RET_CODE")) = RET_DATA_NOT_FOUND Then
      Call MsgBox("เอกสาร พ.20 ได้ถูกเลือกไปหมดแล้ว", vbExclamation, MSG_TITLE_EXCLAMATION, , , True)
      GoTo BEFORE_EXIT
   Else
      If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, False) Then GoTo BEFORE_EXIT
   End If
   
   rowCount = SASDGetValue(gSaSc, sOut, "ROW_COUNT")
   colCount = SASDGetValue(gSaSc, sOut, "COL_COUNT")
   
   If Not CheckColumnEqual(colCount, LST_F20.COL_COUNT) Then GoTo BEFORE_EXIT
   
   f20_data.SET_RECORD_COUNT = rowCount
   
   Set clsPipe = New clsPipeData
   If rowCount > 0 Then
      If Not clsPipe.init(gSaSc, ColumnPipe, rowCount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If
         
      Call clsPipe.SetValue(LST_F20.COL_F20_ID, "F20_ID")
      Call clsPipe.SetValue(LST_F20.COL_F20_NO, "F20_NO")
      Call clsPipe.SetValue(LST_F20.COL_F20_DATE, "F20_DATE")
         
      Set cArray = New CgrdArray
      Call cArray.init(colCount)
      ReDim pdata(colCount) As String
      
      For i = 0 To rowCount - 1
         For j = 0 To colCount - 1
            pdata(j) = clsPipe.GetValue(j)
         Next
                                            
         If Not cArray.Add(pdata) Then
            GoTo BEFORE_EXIT
         End If
      Next
         
      f20_data.SET_F20_ARRAY = cArray
   End If
   
   LstF20 = True
    
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "LstF20")
   Err.Raise gErrhandler.LastErrNo, "LstF20", gErrhandler.LastErrMsg
End Function

Public Function SrhF20(f20_data As clsF20_DTO) As Boolean
On Error GoTo ErrHandle

   SrhF20 = False

   If f20_data Is Nothing Then GoTo BEFORE_EXIT

   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   Dim retMsg As String

   Dim i As Integer
   Dim j As Integer
   Dim rowCount As Integer
   Dim colCount As Integer
   
   Dim pdata() As String
   Dim cArray As CgrdArray
   Dim clsPipe As clsPipeData

   serviceName = "E11_SrhF20"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, sIn, "F20_NO", f20_data.GET_F20_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F20_DATE_FR", f20_data.GET_F20_DATE_FR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F20_DATE_TO", f20_data.GET_F20_DATE_TO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "STATUS", f20_data.GET_STATUS) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT

   f20_data.SET_RET_CODE = retCode

   rowCount = SASDGetValue(gSaSc, sOut, "RECORD_COUNT")
   colCount = SASDGetValue(gSaSc, sOut, "COL_COUNT")
   
   If Not CheckColumnEqual(colCount, SRH_F20.COL_COUNT) Then GoTo BEFORE_EXIT
   
   f20_data.SET_RECORD_COUNT = rowCount

   Set clsPipe = New clsPipeData
   If rowCount > 0 Then

      If Not clsPipe.init(gSaSc, ColumnPipe, rowCount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If
            
      Call clsPipe.SetValue(SRH_F20.COL_F20_NO, "F20_NO")
      Call clsPipe.SetValue(SRH_F20.COL_F20_DATE, "F20_DATE")
      Call clsPipe.SetValue(SRH_F20.COL_F101_NO, "F101_NO")
      Call clsPipe.SetValue(SRH_F20.COL_F101_DATE, "F101_DATE")
      Call clsPipe.SetValue(SRH_F20.COL_PROCURE_METHOD, "PROCURE_METHOD")
      Call clsPipe.SetValue(SRH_F20.COL_REF_DOC_NO, "REF_DOC_NO")
      Call clsPipe.SetValue(SRH_F20.COL_REF_DOC_DATE, "REF_DOC_DATE")
      Call clsPipe.SetValue(SRH_F20.COL_F109_NO, "F109_NO")
      Call clsPipe.SetValue(SRH_F20.COL_F109_DATE, "F109_DATE")
      Call clsPipe.SetValue(SRH_F20.COL_F128_NO, "F128_NO")
      Call clsPipe.SetValue(SRH_F20.COL_F128_DATE, "F128_DATE")
      Call clsPipe.SetValue(SRH_F20.COL_TOT_AMT, "TOT_AMT")

      Set cArray = New CgrdArray
      Call cArray.init(colCount)
      ReDim pdata(colCount) As String

      For i = 0 To rowCount - 1
         For j = 0 To colCount - 1
            pdata(j) = clsPipe.GetValue(j)
         Next

         If Not cArray.Add(pdata) Then
            GoTo BEFORE_EXIT
         End If
      Next

      f20_data.SET_F20_ARRAY = cArray
   End If

   SrhF20 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "SrhF20")
   Err.Raise gErrhandler.LastErrNo, "SrhF20", gErrhandler.LastErrMsg
End Function

Public Function GetRefF20(f20_data As clsF20_DTO) As Boolean
On Error GoTo ErrHandle
    
   GetRefF20 = False
   
   If f20_data Is Nothing Then GoTo BEFORE_EXIT

   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   Dim retMsg As String

   Dim i As Integer
   Dim j As Integer
   Dim rowCount As Integer
   Dim colCount As Integer
   
   Dim pdata() As String
   Dim cArray As CgrdArray
   Dim clsPipe As clsPipeData
   
   Dim partColCount As Integer
   Dim partColName As String
   
   serviceName = "E11_GetRefF20"
   
   sIn = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "RECORD_COUNT", f20_data.GET_RECORD_COUNT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F20_ID", f20_data.GET_F20_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", f20_data.GET_F20_PART_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F101_DATE", f20_data.GET_F101_DATE) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   f20_data.SET_RET_CODE = retCode
   
   rowCount = val(SASDGetValue(gSaSc, sOut, gCurrAppPartType & "_REC_COUNT"))
   colCount = val(SASDGetValue(gSaSc, sOut, "COL_COUNT"))
   
   If gCurrAppPartType = gAppType.App_Part_Type_E Then
      partColCount = REF_F20_E.COL_COUNT
      partColName = "E_"
   ElseIf gCurrAppPartType = gAppType.App_Part_Type_P Then
      partColCount = REF_F20_P.COL_COUNT
      partColName = "P_"
   End If
   
   If Not CheckColumnEqual(colCount, partColCount) Then GoTo BEFORE_EXIT
   
   Set clsPipe = New clsPipeData
   If rowCount > 0 Then
      If Not clsPipe.init(gSaSc, ColumnPipe, rowCount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If
      
      Call clsPipe.SetValue(REF_F20.COL_QUANTITY, partColName & "QUANTITY")
      Call clsPipe.SetValue(REF_F20.COL_UNIT_ID, partColName & "UNIT_ID")
      Call clsPipe.SetValue(REF_F20.COL_UNIT_NAME, partColName & "UNIT_NAME")
      Call clsPipe.SetValue(REF_F20.COL_ORDER_DETAIL, partColName & "ORDER_DETAIL")
      Call clsPipe.SetValue(REF_F20.COL_LAST_PRICE_DATE, partColName & "LAST_PRICE_DATE")
      Call clsPipe.SetValue(REF_F20.COL_LAST_PRICE, partColName & "LAST_PRICE")
      Call clsPipe.SetValue(REF_F20.COL_LAST_PRICE_NOVAT, partColName & "LAST_PRICE_NOVAT")
      Call clsPipe.SetValue(REF_F20.COL_QUOTATION_PRICE, partColName & "QUOTATION_PRICE")
      Call clsPipe.SetValue(REF_F20.COL_TOT_QUOTATION_PRICE, partColName & "TOT_QUOTATION_PRICE")
      
      Select Case gCurrAppPartType
         Case gAppType.App_Part_Type_E
            Call clsPipe.SetValue(REF_F20_E.COL_EQ_TYPE_CODE, "E_EQ_TYPE_CODE")
            Call clsPipe.SetValue(REF_F20_E.COL_EQ_TYPE_NAME, "E_EQ_TYPE_NAME")
         
         Case gAppType.App_Part_Type_P
            Call clsPipe.SetValue(REF_F20_P.COL_OFF_EQ_TYPE_CODE, "P_OFF_EQ_TYPE_CODE")
            Call clsPipe.SetValue(REF_F20_P.COL_OFF_EQ_TYPE_NAME, "P_OFF_EQ_TYPE_NAME")
            Call clsPipe.SetValue(REF_F20_P.COL_ASSET_OFF_EQ_ID, "P_ASSET_OFF_EQ_ID")
            Call clsPipe.SetValue(REF_F20_P.COL_ASSET_OFF_EQ_CODE, "P_ASSET_OFF_EQ_CODE")
            Call clsPipe.SetValue(REF_F20_P.COL_ASSET_OFF_EQ_NAME, "P_ASSET_OFF_EQ_NAME")
      End Select
      
      Set cArray = New CgrdArray
      Call cArray.init(colCount)
      ReDim pdata(colCount) As String
      For i = 0 To rowCount - 1
         For j = 0 To colCount - 1
            pdata(j) = clsPipe.GetValue(j)
         Next
                                            
         If Not cArray.Add(pdata) Then
            GoTo BEFORE_EXIT
         End If
      Next
      
      f20_data.SET_F20_ARRAY = cArray
   End If
   
   GetRefF20 = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "GetRefF20")
   Err.Raise gErrhandler.LastErrNo, "GetRefF20", gErrhandler.LastErrMsg
End Function

Public Function RepEMSFB01(f20_data As clsF20_DTO) As Boolean
On Error GoTo ErrHandle

   RepEMSFB01 = False

   If f20_data Is Nothing Then GoTo BEFORE_EXIT

   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   Dim retMsg As String

   Dim i As Integer
   Dim j As Integer
   Dim rowCount As Integer
   Dim colCount As Integer
   
   Dim pdata() As String
   Dim cArray As CgrdArray
   Dim clsPipe As clsPipeData

   serviceName = "E11_RepEMSFB01"

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F20_ID", f20_data.GET_F20_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   f20_data.SET_RET_CODE = retCode
   
   f20_data.SET_F20_NO = SASDGetValue(gSaSc, sOut, "F20_NO")
   f20_data.SET_F20_DATE = SASDGetValue(gSaSc, sOut, "F20_DATE")
   f20_data.SET_PART_TYPE = SASDGetValue(gSaSc, sOut, "PART_TYPE")
   f20_data.SET_FROM_DESC = SASDGetValue(gSaSc, sOut, "FROM_DESC")
   f20_data.SET_ORG_ADDR = SASDGetValue(gSaSc, sOut, "ORG_ADDR")
   f20_data.SET_INFORM = SASDGetValue(gSaSc, sOut, "INFORM")
   f20_data.SET_CONSIGN_ADDR = SASDGetValue(gSaSc, sOut, "CONSIGN_ADDR")
   f20_data.SET_PROCURE_REASON = SASDGetValue(gSaSc, sOut, "PROCURE_REASON")
   
   rowCount = SASDGetValue(gSaSc, sOut, "RECORD_COUNT")
   colCount = SASDGetValue(gSaSc, sOut, "COL_COUNT")
   
   If Not CheckColumnEqual(colCount, REPEMSFB01_DETAIL.COL_COUNT) Then GoTo BEFORE_EXIT
   
   f20_data.SET_RECORD_COUNT = rowCount

   Set clsPipe = New clsPipeData
   If rowCount > 0 Then

      If Not clsPipe.init(gSaSc, ColumnPipe, rowCount, colCount, sOut) Then
         GoTo BEFORE_EXIT
      End If
            
      Call clsPipe.SetValue(REPEMSFB01_DETAIL.COL_F20_ORDER_NO, "F20_ORDER_NO")
      Call clsPipe.SetValue(REPEMSFB01_DETAIL.COL_QUANTITY, "QUANTITY")
      Call clsPipe.SetValue(REPEMSFB01_DETAIL.COL_UNIT_NAME, "UNIT_NAME")
      Call clsPipe.SetValue(REPEMSFB01_DETAIL.COL_ORDER_DETAIL, "ORDER_DETAIL")
      Call clsPipe.SetValue(REPEMSFB01_DETAIL.COL_QUOTATION_PRICE, "QUOTATION_PRICE")
      Call clsPipe.SetValue(REPEMSFB01_DETAIL.COL_TOT_QUOTATION_PRICE, "TOT_QUOTATION_PRICE")
      Call clsPipe.SetValue(REPEMSFB01_DETAIL.COL_REAL_PRICE, "REAL_PRICE")
      Call clsPipe.SetValue(REPEMSFB01_DETAIL.COL_TOT_REAL_PRICE, "TOT_REAL_PRICE")

      Set cArray = New CgrdArray
      Call cArray.init(colCount)
      ReDim pdata(colCount) As String

      For i = 0 To rowCount - 1
         For j = 0 To colCount - 1
            pdata(j) = clsPipe.GetValue(j)
         Next

         If Not cArray.Add(pdata) Then
            GoTo BEFORE_EXIT
         End If
      Next

      f20_data.SET_F20_ARRAY = cArray
   End If

   RepEMSFB01 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, sIn, sOut)
   Call gErrhandler.LogError(MODULE_NAME, "RepEMSFB01")
   Err.Raise gErrhandler.LastErrNo, "RepEMSFB01", gErrhandler.LastErrMsg
End Function

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
   Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
   Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Function CheckColumnEqual(ByVal serviceCol As Integer, ByVal vbCol As Integer) As Boolean
On Error GoTo ErrHandle
   
   CheckColumnEqual = False
   
   If serviceCol <> vbCol Then
      Call MsgBox("จำนวนคอลัมม์ SERVICE กับ VB มีค่าไม่เท่ากัน กรุณาตรวจสอบใหม่อีกครั้ง", _
                   vbCritical, "ข้อผิดพลาด")
      GoTo BEFORE_EXIT
   End If
   
   CheckColumnEqual = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ErrorMsg")
   Err.Raise gErrhandler.LastErrNo, "ErrorMsg", gErrhandler.LastErrMsg
End Function
