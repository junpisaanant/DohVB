VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR127"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR127"
Private Const SCREEN_ID = "ACCR127"
'Private Const TITLE_NAME = "รายงานผลรวมการใช้จ่ายเงินทุนหมุนเวียนค่าเครื่องจักรกล ของส่วนกลางและภูมิภาค"
Private Const TITLE_NAME = "รายงานผลการใช้จ่ายเงินทุนหมุนเวียนค่าเครื่องจักรกล"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String   '= "<100;"
Private COLUMN_FORMAT  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private COLUMN_FORMAT2  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private DETAIL_FORMAT As String '= "^!10|^!50|<!20|^!20;"

Private mCArray As CgrdArray
Private mCArray_Detail As CgrdArray
Private mCArray_Tranf As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private pCol() As Long
Private m_PWidth As Long
Private m_LWidth As Long
Private sLAST_DATE As String
Private mCollection As Collection
Private mCollection2 As Collection
Dim stmp As String
Dim tmpArray As CgrdArray
Dim tmpArray2 As CgrdArray

Dim isLastPage As Boolean

Dim mGroupNameP As String
Dim mGroupNameO As String
Dim mGroupNameI As String
Dim mGroupNameH As String
Dim mGroupNameE As String

Dim Rowcount As Long
Dim tmpi As Long
Dim tmphead As String
Dim iHeader As Integer

Private Enum COL
   ORG_ID
   ORG_FULLCODE
   Org_Name
   AREA_CODE
   FUND_CODE
   FUND_ACC_CODE
   TEL
   FAX
   Cnt
   count
End Enum

Private Enum col_det
   ORG_ID_D1
   BUDGET_TYPE_D1
   EXP_GROUP_ID_D1
   EXP_GROUP_NAME_D1
   FROM_MIS_FLAG_D1
   EXP_ID_D1
   EXP_NAME_D1
   ACC_CODE_D1
   EST_BUDGET_AMT
   BUDGET_AMT_D1
   TRANSFER_AMT_D1
   BF_AMT_D1
   CUR_AMT_D1
   count
End Enum

Private Enum col_tranf
   ORG_ID_D2
   FROM_EXP_NAME_D2
   TO_EXP_NAME_D2
   TRANSFER_AMT_D2
   ORG_CODE_D2
   ORG_SUBCODE_D2
   count
End Enum

Private Enum COL_ACC_CODE
   ORG_ID_D3
   EXP_ID_D3
   ACC_CODE_D3
   count
End Enum

Private Sub Class_Initialize()
On Error GoTo ErrHandle
    mblnPrintHeader = True
    mblnNewPage = True
    mblnBfooter = True
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
    Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   Call ClearParam
   Set mCArray = Nothing
   Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Terminate")
    Err.Raise gErrhandler.LastErrNo, "Class_Terminate", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_AddParam(ByVal varItem As Variant, ByVal strName As String)
On Error GoTo ErrHandle
    Call mParam.Add(varItem, strName)
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError("MODULE_NAME", "clsReport_AddParam")
    Err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Property Set clsReport_CGridArray(RHS As CgrdArray)
   
'   Set mcgrdArray = RHS
'   mcgrdArray.Init (CONST_COL_COUNT)
   
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle
    Call ClearParam
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "clsReport_ClearParam")
    Err.Raise gErrhandler.LastErrNo, "clsReport_ClearParam", gErrhandler.LastErrMsg
End Sub

Private Sub ClearParam()
On Error GoTo ErrHandle
    Dim i As Integer
    For i = 1 To mParam.count
        mParam.Remove 1
    Next i
    Set mParam = Nothing
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "ClearParam")
    Err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub
Private Property Set clsReport_Excel(RHS As Object)
On Error GoTo ErrHandle
   Set mExcel = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_Excel")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_Excel", gErrhandler.LastErrMsg
End Property

Private Function clsReport_ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(errcode As Long) As Boolean
On Error GoTo ErrHandle
   ExcelPrint = False
   
   ExcelPrint = True
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "ExcelPrint", gErrhandler.LastErrMsg
End Function

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mvsp = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(errcode As Long) As Boolean
On Error GoTo ErrHandle

'   Set mcgrdArray = New CgrdArray
       
     Call GetData(errcode)
   If errcode = RET_OK Or errcode = RET_DATA_NOT_FOUND Then
     Call PrintDetail
     Previews = True
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(errcode As Long) As Boolean
On Error GoTo ErrHandle
   'Prints = Operate(False, ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Private Function GetData(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pData() As String
Dim pSASD As Long
Dim rcode As Long
Dim i As Long
Dim j As Long
Dim d3Index As Long
Dim cls As clsPipeData
Dim cls2 As clsPipeData
Dim cls3 As clsPipeData
Dim Rowcount As Long
Dim rowCount2 As Long
Dim rowCount3 As Long
Dim strTmp As String
Dim strTmpExpId1 As String
Dim strTmpExpId2 As String

Dim strTmpBudgetType As String
Dim strTmpGrpId As String
Dim strTmpGrpName As String

GetData = False

   
   Set mCArray_Detail = New CgrdArray
   Set mCArray_Tranf = New CgrdArray
   Set mCArray = New CgrdArray
   Call mCArray.init(COL.count)
   Call mCArray_Detail.init(col_det.count)
   Call mCArray_Tranf.init(col_tranf.count)
   Set cls = New clsPipeData
   Set mCollection = New Collection
   Set mCollection2 = New Collection
   Set tmpArray2 = New CgrdArray
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_MONTH", mParam("BUDGET_MONTH")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COND_TYPE", mParam("COND_TYPE")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A1_RepACCR127", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   

 'Check data


   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   Set cls2 = New clsPipeData
   Set cls3 = New clsPipeData
   Rowcount = 1
   'Call cls.Init(gSaSc, RowPipe, rowCount, col.count, rcode)
   
   Call cls.init(gSaSc, columnpipe, Rowcount, COL.count, rcode)
   Call cls.SetValue(COL.ORG_ID, "ORG_ID")
   Call cls.SetValue(COL.ORG_FULLCODE, "ORG_FULLCODE")
   Call cls.SetValue(COL.Org_Name, "ORG_NAME")
   Call cls.SetValue(COL.AREA_CODE, "AREA_CODE")
   Call cls.SetValue(COL.FUND_CODE, "FUND_CODE")
   Call cls.SetValue(COL.FUND_ACC_CODE, "FUND_ACC_CODE")
   Call cls.SetValue(COL.TEL, "TEL")
   Call cls.SetValue(COL.FAX, "FAX")
   Call cls.SetValue(COL.Cnt, "CNT")

   For i = 0 To Rowcount - 1
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
   
      pData(COL.ORG_ID) = cls.GetValue(COL.ORG_ID)
      pData(COL.ORG_FULLCODE) = cls.GetValue(COL.ORG_FULLCODE)
      pData(COL.Org_Name) = cls.GetValue(COL.Org_Name)
      pData(COL.AREA_CODE) = cls.GetValue(COL.AREA_CODE)
      pData(COL.FUND_CODE) = cls.GetValue(COL.FUND_CODE)
      pData(COL.FUND_ACC_CODE) = cls.GetValue(COL.FUND_ACC_CODE)
      pData(COL.TEL) = cls.GetValue(COL.TEL)
      pData(COL.FAX) = cls.GetValue(COL.FAX)
      pData(COL.Cnt) = cls.GetValue(COL.Cnt)

      mCArray.Add pData
        '------------------------------------------------------------------------------
       
      ReDim pData(col_det.count) As String
      ReDim pData(0 To col_det.count) As String
      rowCount2 = val(SASDGetValue(gSaSc, rcode, "ROW_D1_COUNT[" & i & "]"))
      Call cls2.init(gSaSc, columnpipe, rowCount2, col_det.count, rcode)

      Call cls2.SetValue(col_det.ORG_ID_D1, "ORG_ID_D1[" & i & "]")
      Call cls2.SetValue(col_det.BUDGET_TYPE_D1, "BUDGET_TYPE_D1[" & i & "]")
      Call cls2.SetValue(col_det.EXP_GROUP_ID_D1, "EXP_GROUP_ID_D1[" & i & "]")
      Call cls2.SetValue(col_det.EXP_GROUP_NAME_D1, "EXP_GROUP_NAME_D1[" & i & "]")
      Call cls2.SetValue(col_det.FROM_MIS_FLAG_D1, "FROM_MIS_FLAG_D1[" & i & "]")
      Call cls2.SetValue(col_det.EXP_ID_D1, "EXP_ID_D1[" & i & "]")
      Call cls2.SetValue(col_det.EXP_NAME_D1, "EXP_NAME_D1[" & i & "]")
      Call cls2.SetValue(col_det.EST_BUDGET_AMT, "EST_BUDGET_AMT_D1[" & i & "]")
      Call cls2.SetValue(col_det.BUDGET_AMT_D1, "BUDGET_AMT_D1[" & i & "]")
      Call cls2.SetValue(col_det.TRANSFER_AMT_D1, "TRANSFER_AMT_D1[" & i & "]")
      Call cls2.SetValue(col_det.BF_AMT_D1, "BF_AMT_D1[" & i & "]")
      Call cls2.SetValue(col_det.CUR_AMT_D1, "CUR_AMT_D1[" & i & "]")
      
      rowCount3 = val(SASDGetValue(gSaSc, rcode, "ROW_D3_COUNT[" & i & "]"))
      Call cls3.init(gSaSc, columnpipe, rowCount3, COL_ACC_CODE.count, rcode)

      Call cls3.SetValue(COL_ACC_CODE.ORG_ID_D3, "ORG_ID_D3[" & i & "]")
      Call cls3.SetValue(COL_ACC_CODE.EXP_ID_D3, "EXP_ID_D3[" & i & "]")
      Call cls3.SetValue(COL_ACC_CODE.ACC_CODE_D3, "ACC_CODE_D3[" & i & "]")

      Set tmpArray = New CgrdArray
      Call tmpArray.init(col_det.count)

      Set tmpArray2 = New CgrdArray
      Call tmpArray2.init(col_det.count)
      
      d3Index = 0
      strTmpExpId1 = ""
      strTmpExpId2 = ""
      
      For j = 0 To rowCount2 - 1
         pData(col_det.ORG_ID_D1) = cls2.GetValue(col_det.ORG_ID_D1)
         pData(col_det.BUDGET_TYPE_D1) = cls2.GetValue(col_det.BUDGET_TYPE_D1)
         pData(col_det.EXP_GROUP_ID_D1) = cls2.GetValue(col_det.EXP_GROUP_ID_D1)
         pData(col_det.EXP_GROUP_NAME_D1) = cls2.GetValue(col_det.EXP_GROUP_NAME_D1)
         pData(col_det.FROM_MIS_FLAG_D1) = cls2.GetValue(col_det.FROM_MIS_FLAG_D1)
         strTmpExpId1 = cls2.GetValue(col_det.EXP_ID_D1)
         pData(col_det.EXP_ID_D1) = strTmpExpId1
         pData(col_det.EXP_NAME_D1) = cls2.GetValue(col_det.EXP_NAME_D1)
         pData(col_det.EST_BUDGET_AMT) = cls2.GetValue(col_det.EST_BUDGET_AMT)
         pData(col_det.BUDGET_AMT_D1) = cls2.GetValue(col_det.BUDGET_AMT_D1)
         pData(col_det.TRANSFER_AMT_D1) = cls2.GetValue(col_det.TRANSFER_AMT_D1)
         pData(col_det.BF_AMT_D1) = cls2.GetValue(col_det.BF_AMT_D1)
         pData(col_det.CUR_AMT_D1) = cls2.GetValue(col_det.CUR_AMT_D1)
         
         strTmp = ""
         If d3Index < rowCount3 Then
            If strTmpExpId1 <> strTmpExpId2 Then
               strTmpExpId2 = cls3.GetValue(COL_ACC_CODE.EXP_ID_D3)
               d3Index = d3Index + 1
            End If
            
            While (strTmpExpId1 = strTmpExpId2)
               If strTmp = "" Then
                  strTmp = cls3.GetValue(COL_ACC_CODE.ACC_CODE_D3)
               Else
                  strTmp = strTmp & ", " & cls3.GetValue(COL_ACC_CODE.ACC_CODE_D3)
               End If
               
               strTmpExpId2 = cls3.GetValue(COL_ACC_CODE.EXP_ID_D3)
               d3Index = d3Index + 1
            Wend
         End If
         pData(col_det.ACC_CODE_D1) = strTmp
         
         tmpArray.Add pData
         ReDim pData(0 To col_det.count) As String
      Next j
      
      If j = 0 Then tmpArray.Add pData
      Call CloneMarray(tmpArray, tmpArray2)
      mCollection.Add tmpArray2
      
      If i = 0 Then
         strTmpGrpId = ""
         strTmpBudgetType = ""
         For j = 1 To tmpArray2.ItemCount
            If strTmpBudgetType <> tmpArray2.data(j, col_det.BUDGET_TYPE_D1) Then
               If tmpArray2.data(j, col_det.BUDGET_TYPE_D1) = CONST_BUDGET_TYPE_P Then
                  mGroupNameP = tmpArray2.data(j, col_det.EXP_GROUP_NAME_D1)
               ElseIf tmpArray2.data(j, col_det.BUDGET_TYPE_D1) = CONST_BUDGET_TYPE_O Then
                  mGroupNameO = tmpArray2.data(j, col_det.EXP_GROUP_NAME_D1)
               ElseIf tmpArray2.data(j, col_det.BUDGET_TYPE_D1) = CONST_BUDGET_TYPE_I Then
                  mGroupNameI = tmpArray2.data(j, col_det.EXP_GROUP_NAME_D1)
               ElseIf tmpArray2.data(j, col_det.BUDGET_TYPE_D1) = CONST_BUDGET_TYPE_H Then
                  mGroupNameH = tmpArray2.data(j, col_det.EXP_GROUP_NAME_D1)
               ElseIf tmpArray2.data(j, col_det.BUDGET_TYPE_D1) = CONST_BUDGET_TYPE_E Then
                  mGroupNameE = tmpArray2.data(j, col_det.EXP_GROUP_NAME_D1)
               End If
               
               strTmpBudgetType = tmpArray2.data(j, col_det.BUDGET_TYPE_D1)
               strTmpGrpId = tmpArray2.data(j, col_det.EXP_GROUP_ID_D1)
            Else
               If (strTmpGrpId <> tmpArray2.data(j, col_det.EXP_GROUP_ID_D1)) And (InStr(1, CStr(IIf(strTmpBudgetType = CONST_BUDGET_TYPE_P, mGroupNameP, IIf(strTmpBudgetType = CONST_BUDGET_TYPE_O, mGroupNameO, mGroupNameI))), tmpArray2.data(j, col_det.EXP_GROUP_NAME_D1)) = 0) Then
                  strTmpGrpName = tmpArray2.data(j, col_det.EXP_GROUP_NAME_D1)
                  
                  If tmpArray2.data(j, col_det.BUDGET_TYPE_D1) = CONST_BUDGET_TYPE_P Then
                      Do While (j + 1 <= tmpArray2.ItemCount)
                        If (tmpArray2.data(j, col_det.EXP_GROUP_ID_D1) = tmpArray2.data(j + 1, col_det.EXP_GROUP_ID_D1) Or (InStr(1, mGroupNameP, tmpArray2.data(j, col_det.EXP_GROUP_NAME_D1)) > 0)) Then
                           j = j + 1
                        Else
                           If strTmpBudgetType <> tmpArray2.data(j + 1, col_det.BUDGET_TYPE_D1) Then
                              mGroupNameP = mGroupNameP & "และ" & strTmpGrpName
                           Else
                              mGroupNameP = mGroupNameP & Space(1) & strTmpGrpName
                           End If
                                 
                           Exit Do
                        End If
                     Loop
                  
                     If j = tmpArray2.ItemCount Then
                        mGroupNameP = mGroupNameP & "และ" & strTmpGrpName
                     End If
                  ElseIf tmpArray2.data(j, col_det.BUDGET_TYPE_D1) = CONST_BUDGET_TYPE_O Then
                     Do While (j + 1 <= tmpArray2.ItemCount)
                        If (tmpArray2.data(j, col_det.EXP_GROUP_ID_D1) = tmpArray2.data(j + 1, col_det.EXP_GROUP_ID_D1) Or (InStr(1, mGroupNameO, tmpArray2.data(j, col_det.EXP_GROUP_NAME_D1)) > 0)) Then
                           j = j + 1
                        Else
                           If strTmpBudgetType <> tmpArray2.data(j + 1, col_det.BUDGET_TYPE_D1) Then
                              mGroupNameO = mGroupNameO & "และ" & strTmpGrpName
                           Else
                              mGroupNameO = mGroupNameO & Space(1) & strTmpGrpName
                           End If
                                 
                           Exit Do
                        End If
                     Loop
                  
                     If j = tmpArray2.ItemCount Then
                        mGroupNameO = mGroupNameO & "และ" & strTmpGrpName
                     End If
                  ElseIf tmpArray2.data(j, col_det.BUDGET_TYPE_D1) = CONST_BUDGET_TYPE_I Then
                     Do While (j + 1 <= tmpArray2.ItemCount)
                        If (tmpArray2.data(j, col_det.EXP_GROUP_ID_D1) = tmpArray2.data(j + 1, col_det.EXP_GROUP_ID_D1) Or (InStr(1, mGroupNameI, tmpArray2.data(j, col_det.EXP_GROUP_NAME_D1)) > 0)) Then
                           j = j + 1
                        Else
                           If strTmpBudgetType <> tmpArray2.data(j + 1, col_det.BUDGET_TYPE_D1) Then
                              mGroupNameI = mGroupNameI & "และ" & strTmpGrpName
                           Else
                              mGroupNameI = mGroupNameI & Space(1) & strTmpGrpName
                           End If
                                 
                           Exit Do
                        End If
                     Loop
                  
                     If j = tmpArray2.ItemCount Then
                        mGroupNameI = mGroupNameI & "และ" & strTmpGrpName
                     End If
                  ElseIf tmpArray2.data(j, col_det.BUDGET_TYPE_D1) = CONST_BUDGET_TYPE_H Then
                     Do While (j + 1 <= tmpArray2.ItemCount)
                        If (tmpArray2.data(j, col_det.EXP_GROUP_ID_D1) = tmpArray2.data(j + 1, col_det.EXP_GROUP_ID_D1) Or (InStr(1, mGroupNameH, tmpArray2.data(j, col_det.EXP_GROUP_NAME_D1)) > 0)) Then
                           j = j + 1
                        Else
                           If strTmpBudgetType <> tmpArray2.data(j + 1, col_det.BUDGET_TYPE_D1) Then
                              mGroupNameH = mGroupNameH & "และ" & strTmpGrpName
                           Else
                              mGroupNameH = mGroupNameH & Space(1) & strTmpGrpName
                           End If
                                 
                           Exit Do
                        End If
                     Loop
                  
                     If j = tmpArray2.ItemCount Then
                        mGroupNameO = mGroupNameO & "และ" & strTmpGrpName
                     End If
                  ElseIf tmpArray2.data(j, col_det.BUDGET_TYPE_D1) = CONST_BUDGET_TYPE_E Then
                     Do While (j + 1 <= tmpArray2.ItemCount)
                        If (tmpArray2.data(j, col_det.EXP_GROUP_ID_D1) = tmpArray2.data(j + 1, col_det.EXP_GROUP_ID_D1) Or (InStr(1, mGroupNameE, tmpArray2.data(j, col_det.EXP_GROUP_NAME_D1)) > 0)) Then
                           j = j + 1
                        Else
                           If strTmpBudgetType <> tmpArray2.data(j + 1, col_det.BUDGET_TYPE_D1) Then
                              mGroupNameE = mGroupNameE & "และ" & strTmpGrpName
                           Else
                              mGroupNameE = mGroupNameE & Space(1) & strTmpGrpName
                           End If
                                 
                           Exit Do
                        End If
                     Loop
                  
                     If j = tmpArray2.ItemCount Then
                        mGroupNameE = mGroupNameE & "และ" & strTmpGrpName
                     End If
                  End If
                  
                  strTmpGrpId = tmpArray2.data(j, col_det.EXP_GROUP_ID_D1)
               End If
            End If
         Next j
      End If
      
      '------------------------------------------------------------------------------
      
      ReDim pData(col_tranf.count) As String
      ReDim pData(0 To col_tranf.count) As String
      rowCount2 = val(SASDGetValue(gSaSc, rcode, "ROW_D2_COUNT[" & i & "]"))
      Call cls2.init(gSaSc, columnpipe, rowCount2, col_tranf.count, rcode)

      Call cls2.SetValue(col_tranf.ORG_ID_D2, "ORG_ID_D2[" & i & "]")
      Call cls2.SetValue(col_tranf.FROM_EXP_NAME_D2, "FROM_EXP_NAME_D2[" & i & "]")
      Call cls2.SetValue(col_tranf.TO_EXP_NAME_D2, "TO_EXP_NAME_D2[" & i & "]")
      Call cls2.SetValue(col_tranf.TRANSFER_AMT_D2, "TRANSFER_AMT_D2[" & i & "]")
      Call cls2.SetValue(col_tranf.ORG_CODE_D2, "ORG_CODE_D2[" & i & "]")
      Call cls2.SetValue(col_tranf.ORG_SUBCODE_D2, "ORG_SUBCODE_D2[" & i & "]")
          
          
       Set tmpArray = New CgrdArray
       Call tmpArray.init(col_tranf.count)

       Set tmpArray2 = New CgrdArray
       Call tmpArray2.init(col_tranf.count)

      For j = 0 To rowCount2 - 1
         pData(col_tranf.ORG_ID_D2) = cls2.GetValue(col_tranf.ORG_ID_D2)
         pData(col_tranf.FROM_EXP_NAME_D2) = cls2.GetValue(col_tranf.FROM_EXP_NAME_D2)
         pData(col_tranf.TO_EXP_NAME_D2) = cls2.GetValue(col_tranf.TO_EXP_NAME_D2)
         pData(col_tranf.TRANSFER_AMT_D2) = cls2.GetValue(col_tranf.TRANSFER_AMT_D2)
         pData(col_tranf.ORG_CODE_D2) = cls2.GetValue(col_tranf.ORG_CODE_D2)
         pData(col_tranf.ORG_SUBCODE_D2) = cls2.GetValue(col_tranf.ORG_SUBCODE_D2)

         tmpArray.Add pData
         ReDim pData(0 To col_tranf.count) As String
      Next j
      
      If j = 0 Then tmpArray.Add pData
      Call CloneMarray(tmpArray, tmpArray2)
      mCollection2.Add tmpArray2
      
   Next i

   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function


Private Sub PrintDetail()
On Error GoTo ErrHandle
Dim pic As IPictureDisp
Dim i As Long
Dim j As Long
Dim strPrint As String
Dim tmpDate As String
Dim strDate As String
Dim oldReqname As String
Dim count As Long
Dim tmpTotal As String
Dim tmpBG As String
Dim txtHei As Double
Dim txtSumHei As Double
Dim tmpEB As Double
Dim tmpBU As Double
Dim tmpBF As Double
Dim tmpCUR As Double
Dim tmpTrans As Double
Dim tmpSUM As Double
Dim afTrans As Double
Dim curY As Double
Dim tmpTxtSumHei As Double
Dim dRemainTrans As Double

Dim misFlagIsRowFrist As Boolean

Dim tmpVoucher As String
Dim Psum As Double
Dim Osum As Double
Dim Tsum As Double

Dim startRow As Integer
Dim curRow As Integer
Dim curType As String
Dim iMisCnt As Integer
Dim isStart As Boolean
Dim blnFirstMis As Boolean

Dim orgFullCode As String
Dim tmpSpace As String

      C_HEAD_FILE_FORMAT = "^100|" & VSP_NEW_LINE
      COLUMN_FORMAT = "!0|^10|^19|^6|^10|^10|^8|^8|^9|^10|^!10" & VSP_NEW_LINE
      COLUMN_FORMAT2 = "!0|^10|^19|^6|>10|>10|>8|>8|>9|>10|>10" & VSP_NEW_LINE
      DETAIL_FORMAT = "<0|<10|<19|^6|>10|>10|>8|>8|>9|>10|>10" & VSP_NEW_LINE

     With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      .newlineSymbol = VSP_NEW_LINE
      .TableSep = VSP_TABLE_SEP
      
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      
      iHeader = 1
      
'/////////////////////////////////StartDoc//////////////////////////////////////
      .StartDoc (True)
        
         .FontName = G_FONTNAMEDETAIL
         .FontSize = G_FONTSIZEDETAIL - 1
         .FontBold = G_FONTBOLDDETAIL
         .TableBorder = tbAll
         count = 1
         txtSumHei = 0
         strPrint = "||รวมทั้งสิ้น||||||||" & VSP_NEW_LINE
         Call CalTextHeight(COLUMN_FORMAT2, strPrint, txtSumHei)
         For i = 1 To mCArray.ItemCount
           
            .TableBorder = tbAll
            .FontBold = G_FONTBOLDDETAIL
            Call CloneMarray(mCollection(i), mCArray_Detail)
            
            tmpEB = 0
            tmpBU = 0
            tmpTrans = 0
            tmpBF = 0
            tmpCUR = 0
            tmpSUM = 0
            curRow = 0
            iMisCnt = 0
            startRow = 0
            tmpTxtSumHei = 0
            curY = .currentY
            isStart = False
            blnFirstMis = False
            misFlagIsRowFrist = False
            
            For j = 1 To mCArray_Detail.ItemCount
               curRow = curRow + 1
               dRemainTrans = 0
               txtHei = 0
               tmpBG = mCArray_Detail(j, col_det.BUDGET_TYPE_D1)
               curType = mCArray_Detail(j, col_det.BUDGET_TYPE_D1)
               If tmpBG <> mCArray_Detail(j - 1, col_det.BUDGET_TYPE_D1) Then
                  blnFirstMis = True
                  iMisCnt = 0
               End If
               If mCArray_Detail(j, col_det.EXP_GROUP_ID_D1) <> mCArray_Detail(j - 1, col_det.EXP_GROUP_ID_D1) Then
                  blnFirstMis = True
                  iMisCnt = 0
               End If
               
               If tmpBG = CONST_BUDGET_TYPE_P And mCArray_Detail(j - 1, col_det.BUDGET_TYPE_D1) = CONST_BUDGET_TYPE_P Then tmpBG = ""
               If tmpBG = CONST_BUDGET_TYPE_O And mCArray_Detail(j - 1, col_det.BUDGET_TYPE_D1) = CONST_BUDGET_TYPE_O Then tmpBG = ""
               If tmpBG = CONST_BUDGET_TYPE_I And mCArray_Detail(j - 1, col_det.BUDGET_TYPE_D1) = CONST_BUDGET_TYPE_I Then tmpBG = ""
               If tmpBG = CONST_BUDGET_TYPE_H And mCArray_Detail(j - 1, col_det.BUDGET_TYPE_D1) = CONST_BUDGET_TYPE_H Then tmpBG = ""
               If tmpBG = CONST_BUDGET_TYPE_E And mCArray_Detail(j - 1, col_det.BUDGET_TYPE_D1) = CONST_BUDGET_TYPE_E Then tmpBG = ""
               
               If tmpBG = CONST_BUDGET_TYPE_P Then tmpBG = mGroupNameP
               If tmpBG = CONST_BUDGET_TYPE_O Then tmpBG = mGroupNameO
               If tmpBG = CONST_BUDGET_TYPE_I Then tmpBG = mGroupNameI
               If tmpBG = CONST_BUDGET_TYPE_H Then tmpBG = mGroupNameH
               If tmpBG = CONST_BUDGET_TYPE_E Then tmpBG = mGroupNameE
               
               If val(mCArray_Detail(j, col_det.TRANSFER_AMT_D1)) <> 0 Then
                  dRemainTrans = val(mCArray_Detail(j, col_det.BUDGET_AMT_D1)) + val(mCArray_Detail(j, col_det.TRANSFER_AMT_D1))
                  tmpTotal = CStr(dRemainTrans - val(mCArray_Detail(j, col_det.BF_AMT_D1)) - val(mCArray_Detail(j, col_det.CUR_AMT_D1)))
               Else
                  tmpTotal = CStr(val(mCArray_Detail(j, col_det.BUDGET_AMT_D1)) - val(mCArray_Detail(j, col_det.BF_AMT_D1)) - val(mCArray_Detail(j, col_det.CUR_AMT_D1)))
               End If
               
               If mCArray_Detail(j, col_det.FROM_MIS_FLAG_D1) = "Y" Then
                  If blnFirstMis Then
                     strPrint = "|" & tmpBG & "|" & "ค่าวัสดุเครื่องจักรกล" & "||||||||" & VSP_NEW_LINE
                     If curRow = 1 Then
                        If Not isStart Then Call .StartTable
                        isStart = True
                        misFlagIsRowFrist = True
                     End If
                     
                     Dim tmpHei As Double
                     tmpHei = 0
                     Call CalTextHeight(DETAIL_FORMAT, strPrint, tmpHei)
                     If (curY + tmpHei) > .PageHeightBeforeNewPage - 200 Then
                        If Not isStart Then Call .StartTable
                        If startRow <> curRow Then Call .TableCell((curRow - startRow) + 1, tcRowSpan, startRow, 2, curRow, 2)
                        Call .EndTable
                        isStart = False
                        .NewPage
                        curY = .currentY
                        If curType = mCArray_Detail(j - 1, col_det.BUDGET_TYPE_D1) Then
                            curRow = 1
                            startRow = curRow
                            Call .StartTable
                            isStart = True
                        End If
                     End If

                     Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "|0.95|0.90||||||||")
                     curY = curY + tmpHei
                     curRow = curRow + 1
                     
                     tmpBG = ""
                     blnFirstMis = False
                  End If
                  
                  iMisCnt = iMisCnt + 1
                  strPrint = "|" & tmpBG & "|" & Space$(6) & iMisCnt & ". " & mCArray_Detail(j, col_det.EXP_NAME_D1) & "|" & _
                           mCArray_Detail(j, col_det.ACC_CODE_D1) & "|" & _
                           Format_Money(mCArray_Detail(j, col_det.EST_BUDGET_AMT)) & "|" & _
                           Format_Money(mCArray_Detail(j, col_det.BUDGET_AMT_D1)) & "|" & _
                           Format_Money(mCArray_Detail(j, col_det.TRANSFER_AMT_D1)) & "|" & _
                           Format_Money(CStr(dRemainTrans)) & "|" & _
                           Format_Money(mCArray_Detail(j, col_det.BF_AMT_D1)) & "|" & Format_Money(mCArray_Detail(j, col_det.CUR_AMT_D1)) & "|" & _
                           Format_Money(tmpTotal) & VSP_NEW_LINE
               Else
                  strPrint = "|" & tmpBG & "|" & mCArray_Detail(j, col_det.EXP_NAME_D1) & "|" & _
                           mCArray_Detail(j, col_det.ACC_CODE_D1) & "|" & _
                           Format_Money(mCArray_Detail(j, col_det.EST_BUDGET_AMT)) & "|" & _
                           Format_Money(mCArray_Detail(j, col_det.BUDGET_AMT_D1)) & "|" & _
                           Format_Money(mCArray_Detail(j, col_det.TRANSFER_AMT_D1)) & "|" & _
                           Format_Money(CStr(dRemainTrans)) & "|" & _
                           Format_Money(mCArray_Detail(j, col_det.BF_AMT_D1)) & "|" & Format_Money(mCArray_Detail(j, col_det.CUR_AMT_D1)) & "|" & _
                           Format_Money(tmpTotal) & VSP_NEW_LINE
               End If
               Call CalTextHeight(DETAIL_FORMAT, strPrint, txtHei)
               If j = mCArray_Detail.ItemCount Then
                    tmpTxtSumHei = txtSumHei
               End If
               If (curY + txtHei + tmpTxtSumHei) > .PageHeightBeforeNewPage - 200 Then
                        If Not isStart Then Call .StartTable
                        If startRow <> curRow Then Call .TableCell((curRow - startRow) + 1, tcRowSpan, startRow, 2, curRow, 2)
                        Call .EndTable
                        isStart = False
                        .NewPage
                        curY = .currentY
                        If curType = mCArray_Detail(j - 1, col_det.BUDGET_TYPE_D1) Then
                            curRow = 1
                            startRow = curRow
                            Call .StartTable
                            isStart = True
                        End If
               End If

               If curType <> mCArray_Detail(j - 1, col_det.BUDGET_TYPE_D1) Then
                    startRow = curRow
                    If misFlagIsRowFrist Then
                    startRow = 1
                    misFlagIsRowFrist = False
                    End If
                    If Not isStart Then Call .StartTable
                    isStart = True
               End If
               
               Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "|0.95|0.90||||||||")
               curY = curY + txtHei
               
               If curType <> mCArray_Detail(j + 1, col_det.BUDGET_TYPE_D1) Then
                    If Not isStart Then Call .StartTable
                    If startRow <> curRow Then Call .TableCell((curRow - startRow) + 1, tcRowSpan, startRow, 2, curRow, 2)
                    Call .EndTable
                    isStart = False
                    curRow = 0
               End If
               tmpEB = tmpEB + val(mCArray_Detail(j, col_det.EST_BUDGET_AMT))
               tmpBU = tmpBU + val(mCArray_Detail(j, col_det.BUDGET_AMT_D1))
               tmpTrans = tmpTrans + val(mCArray_Detail(j, col_det.TRANSFER_AMT_D1))
               tmpBF = tmpBF + val(mCArray_Detail(j, col_det.BF_AMT_D1))
               tmpCUR = tmpCUR + val(mCArray_Detail(j, col_det.CUR_AMT_D1))
               tmpSUM = tmpSUM + val(tmpTotal)
            Next j
            
            .FontBold = True
            Call .StartTable
            
            afTrans = 0
            If tmpTrans <> 0 Then afTrans = tmpBU + tmpTrans
            
            strPrint = "||รวมทั้งสิ้น||" & Format_Money(str(tmpEB)) & "|" & Format_Money(str(tmpBU)) & "|" & Format_Money(str(tmpTrans)) & "|" & Format_Money(str(afTrans)) & "|" & Format_Money(str(tmpBF)) & "|" & Format_Money(str(tmpCUR)) & "|" & Format_Money(str(tmpSUM)) & VSP_NEW_LINE
            Call .AddTable_MAdj(COLUMN_FORMAT2, strPrint, pCol(), "")
            Call .TableCell(4, tcColSpan, 1, 1, 1, 4)
            Call .TableCell("รวมทั้งสิ้น", tcText, 1, 1)
            Call .TableCell(taCenterMiddle, tcAlign, 1, 1, 1, 4)
            Call .TableCell(True, tcFontBold, 1, 1, 1, 11)
            Call .EndTable
            
            
            'Transfer--------------------------------------------------------------------------------
            mblnPrintHeader = False
            .TableBorder = tbNone
            .FontBold = G_FONTBOLDDETAIL
            .FreeLine
            Call CloneMarray(mCollection2(i), mCArray_Tranf)
            For j = 1 To mCArray_Tranf.ItemCount
                If mCArray_Tranf(j, col_tranf.ORG_CODE_D2) <> "" And mCArray_Tranf(j, col_tranf.ORG_SUBCODE_D2) <> "" Then
                    orgFullCode = mCArray_Tranf(j, col_tranf.ORG_CODE_D2) & "-" & mCArray_Tranf(j, col_tranf.ORG_SUBCODE_D2)
                    tmpSpace = "  "
                Else
                    tmpSpace = ""
                    orgFullCode = ""
                End If
                
                If mCArray_Tranf(j, col_tranf.FROM_EXP_NAME_D2) <> "" Then
                   If j = 1 Then strPrint = "|หมายเหตุ|" & orgFullCode & tmpSpace & "ถัวจ่ายจาก" & mCArray_Tranf(j, col_tranf.FROM_EXP_NAME_D2) & " ให้" & mCArray_Tranf(j, col_tranf.TO_EXP_NAME_D2) & " จำนวน " & Format_Money(mCArray_Tranf(j, col_tranf.TRANSFER_AMT_D2)) & " บาท."
                   If j <> 1 Then strPrint = "||" & orgFullCode & tmpSpace & "ถัวจ่ายจาก" & mCArray_Tranf(j, col_tranf.FROM_EXP_NAME_D2) & " ให้" & mCArray_Tranf(j, col_tranf.TO_EXP_NAME_D2) & " จำนวน " & Format_Money(mCArray_Tranf(j, col_tranf.TRANSFER_AMT_D2)) & " บาท."
                   Call .AddTable_MAdj("<0|10|90" & VSP_NEW_LINE, strPrint, pCol(), "")
                End If
           
            Next j
        
            iHeader = iHeader + 1
            If i <> mCArray.ItemCount Then .NewPage
          Next i
          
          isLastPage = True
      
      .EndDoc
      
      Call PrintOverlayPageNo(mvsp)
      
   '///////////////////////////////  EndDoc  ///////////////////////////////////
   End With


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub


Private Sub mvsp_EndPage()
   mvsp.CancelPrintFile = Not isLastPage
   Call PrintFooterGlobal(mvsp, SCREEN_ID)
End Sub

Private Sub mvsp_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim blnFBold As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strTmp As String
   Dim strDate As String
   Dim pCol() As Long
   Dim strFormat As String
   Dim strCenterLine3 As String
   
   With mvsp
      If .CurrentPage <> 1 Then
         .CancelPrintFile = True
      End If
   
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP

      If mParam("BUDGET_MONTH") <> "" Then
        strCenterLine3 = "เดือน " & LongMonthTH(mParam("BUDGET_MONTH"))
        If CInt(mParam("BUDGET_MONTH")) > 9 Then
             strCenterLine3 = strCenterLine3 & " " & CInt(mParam("BUDGET_YEAR")) - 1
        Else
            strCenterLine3 = strCenterLine3 & " " & mParam("BUDGET_YEAR")
        End If
      End If

      Call PrintReportHeader(mvsp _
         , pCenterLine1:=TITLE_NAME, pHeaderSize1:=.FontSize _
         , pCenterLine2:="ประจำปีงบประมาณ " & mParam("BUDGET_YEAR") _
         , pCenterLine3:=strCenterLine3, fmtHeader3:="<0|^100|>0;")
      
      Call PrintHeader

      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
      
      .CancelPrintFile = False
      
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mvsp_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mvsp_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
   On Error GoTo ErrHandle
   
   Dim tbdTemp As TableBorderSettings
   Dim fbTemp As Boolean
   Dim strPrint  As String
   Dim sTableHead As String
   
   Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   With mvsp

   
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER
      
      tbdTemp = .TableBorder
      fbTemp = .FontBold
      i = iHeader
      
      ' Table --------------------------------------------------------------------------------
      .FontBold = True
      .FontSize = G_FONTSIZEHEADER - 1
      .TableBorder = tbColumns
      
      Call DrawLineHorizonSpecial(mvsp, pCol(), COLUMN_FORMAT, 1, 11)
      strPrint = "|หมวดรายจ่าย|รายการ|รหัสบัญชี|ประมาณการ|เงินงบประมาณ|โอนถัวจ่าย|ยอดคงเหลือ|เบิกจ่ายจริงสะสม|เบิกจ่ายจริง|คงเหลือ" & VSP_NEW_LINE
      Call .AddTable_MAdj(COLUMN_FORMAT, strPrint, pCol(), "")
      strPrint = "|||เงินทุน|รายจ่าย|ที่จัดสรร"
      strPrint = strPrint & "||หลังโอนถัวจ่าย"
      
      If mParam("BUDGET_MONTH") <> "" Then
         Select Case CInt(mParam("BUDGET_MONTH"))
            Case Is > 9
               strPrint = strPrint & "|" & ShortMonthTH(mParam("BUDGET_MONTH") - 1) & " " & CInt(mParam("BUDGET_YEAR")) - 1 & "|" & ShortMonthTH(mParam("BUDGET_MONTH")) & " " & CInt(mParam("BUDGET_YEAR")) - 1 & "|" & VSP_NEW_LINE
            Case Is = 1
               strPrint = strPrint & "|" & ShortMonthTH(mParam("BUDGET_MONTH") + 11) & " " & CInt(mParam("BUDGET_YEAR")) - 1 & "|" & ShortMonthTH(mParam("BUDGET_MONTH")) & " " & mParam("BUDGET_YEAR") & "|" & VSP_NEW_LINE
            Case Else
               strPrint = strPrint & "|" & ShortMonthTH(mParam("BUDGET_MONTH") - 1) & " " & mParam("BUDGET_YEAR") & "|" & ShortMonthTH(mParam("BUDGET_MONTH")) & " " & mParam("BUDGET_YEAR") & "|" & VSP_NEW_LINE
         End Select

      Else
         strPrint = strPrint & "|||" & VSP_NEW_LINE
      End If
              
      Call .AddTable_MAdj(COLUMN_FORMAT, strPrint, pCol(), "")
      Call DrawLineHorizonSpecial(mvsp, pCol(), COLUMN_FORMAT, 1, 11)
      
      .TableBorder = tbdTemp
      .FontBold = fbTemp
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Sub CalTextHeight(ByVal textFormat As String, ByVal textCal As String, ByRef textHeight As Double)
    mvsp.CalcTable = VSP_CalTable(textFormat, mvsp.PageWidth - mvsp.MarginLeft - mvsp.MarginRight, pCol(), VSP_NEW_LINE) & textCal
    textHeight = textHeight + mvsp.TextHei
End Sub





