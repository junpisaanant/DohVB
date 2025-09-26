VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR129"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR129"
Private Const SCREEN_ID = "ACCR129"
Private Const TITLE_NAME = "รายงานการผูกพันเงินประมาณการรายจ่ายประจำปี"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT As String

Private isLastPage As Boolean

Private mCArray_Data As CgrdArray
Private mCArray_Tranf As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private m_PWidth As Long
Private m_LWidth As Long
Private sLAST_DATE As String
Dim stmp As String
Dim tmpArray As CgrdArray

Dim tmpi As Long
Dim tmphead As String
Dim iHeader As Integer

Private Enum COL_DATA
   BUDGET_TYPE = 0
   EXP_GROUP_ID
   EXP_GROUP_NAME
   FROM_MIS_FLAG
   EXP_ID
   EXP_NAME
   BUDGET_AMT
   CENTER_AMT
   BRANCH_AMT
   TRANSFER_AMT
   AFT_TRANSFER_AMT
   REMAIN_AMT
   COUNT_D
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
   Set mCArray_Data = Nothing
   Set mCArray_Tranf = Nothing
   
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
Dim cls As clsPipeData
Dim rowCount As Long
Dim end_cond_date As String

GetData = False

   end_cond_date = DateDMY2YMD(mParam("END_COND_DATE"))
   
   Set mCArray_Data = New CgrdArray

   Call mCArray_Data.init(COL_DATA.COUNT_D)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "END_COND_DATE", end_cond_date) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A1_RepACCR129", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
  
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Set cls = New clsPipeData
   
   rowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT[0]"))
   Call cls.init(gSaSc, ColumnPipe, rowCount, COL_DATA.COUNT_D, rcode)

   ReDim pData(0 To COL_DATA.COUNT_D) As String
   For i = 0 To rowCount - 1

      Call cls.SetValue(COL_DATA.BUDGET_TYPE, "BUDGET_TYPE[0]")
      Call cls.SetValue(COL_DATA.EXP_GROUP_ID, "EXP_GROUP_ID[0]")
      Call cls.SetValue(COL_DATA.EXP_GROUP_NAME, "EXP_GROUP_NAME[0]")
      Call cls.SetValue(COL_DATA.FROM_MIS_FLAG, "FROM_MIS_FLAG[0]")
      Call cls.SetValue(COL_DATA.EXP_ID, "EXP_ID[0]")
      Call cls.SetValue(COL_DATA.EXP_NAME, "EXP_NAME[0]")
      Call cls.SetValue(COL_DATA.BUDGET_AMT, "BUDGET_AMT[0]")
      Call cls.SetValue(COL_DATA.CENTER_AMT, "CENTER_AMT[0]")
      Call cls.SetValue(COL_DATA.BRANCH_AMT, "BRANCH_AMT[0]")
      Call cls.SetValue(COL_DATA.TRANSFER_AMT, "TRANSFER_AMT[0]")
      Call cls.SetValue(COL_DATA.AFT_TRANSFER_AMT, "AFT_TRANSFER_AMT[0]")
      Call cls.SetValue(COL_DATA.REMAIN_AMT, "REMAIN_AMT[0]")

      pData(COL_DATA.BUDGET_TYPE) = cls.GetValue(COL_DATA.BUDGET_TYPE)
      pData(COL_DATA.EXP_GROUP_ID) = cls.GetValue(COL_DATA.EXP_GROUP_ID)
      pData(COL_DATA.EXP_GROUP_NAME) = cls.GetValue(COL_DATA.EXP_GROUP_NAME)
      pData(COL_DATA.FROM_MIS_FLAG) = cls.GetValue(COL_DATA.FROM_MIS_FLAG)
      pData(COL_DATA.EXP_ID) = cls.GetValue(COL_DATA.EXP_ID)
      pData(COL_DATA.EXP_NAME) = cls.GetValue(COL_DATA.EXP_NAME)
      pData(COL_DATA.BUDGET_AMT) = cls.GetValue(COL_DATA.BUDGET_AMT)
      pData(COL_DATA.CENTER_AMT) = cls.GetValue(COL_DATA.CENTER_AMT)
      pData(COL_DATA.BRANCH_AMT) = cls.GetValue(COL_DATA.BRANCH_AMT)
      pData(COL_DATA.TRANSFER_AMT) = cls.GetValue(COL_DATA.TRANSFER_AMT)
      pData(COL_DATA.AFT_TRANSFER_AMT) = cls.GetValue(COL_DATA.AFT_TRANSFER_AMT)
      pData(COL_DATA.REMAIN_AMT) = cls.GetValue(COL_DATA.REMAIN_AMT)

      mCArray_Data.Add pData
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
Dim pCol() As Long
Dim tmpDate As String
Dim strDate As String
Dim oldReqname As String
Dim tmpTotal As String
Dim tmpBG As String

Dim txtHei As Double
Dim txtSumHei As Double
Dim Psum_Bgamt As Double
Dim Psum_Cnamt As Double
Dim Psum_Bramt As Double
Dim Psum_Tfamt As Double
Dim Psum_ATfamt As Double
Dim Psum_Rmamt As Double
Dim Psum_Bgamt_Y As Double
Dim Psum_Cnamt_Y As Double
Dim Psum_Bramt_Y As Double
Dim Psum_Tfamt_Y As Double
Dim Psum_ATfamt_Y As Double
Dim Psum_Rmamt_Y As Double
Dim TotalP_Bgamt As Double
Dim TotalP_Cnamt As Double
Dim TotalP_Bramt As Double
Dim TotalP_Tfamt As Double
Dim TotalP_ATfamt As Double
Dim TotalP_Rmamt As Double
Dim Osum_Bgamt As Double
Dim Osum_Cnamt As Double
Dim Osum_Bramt As Double
Dim Osum_Tfamt As Double
Dim Osum_ATfamt As Double
Dim Osum_Rmamt As Double
Dim Osum_Bgamt_Y As Double
Dim Osum_Cnamt_Y As Double
Dim Osum_Bramt_Y As Double
Dim Osum_Tfamt_Y As Double
Dim Osum_ATfamt_Y As Double
Dim Osum_Rmamt_Y As Double
Dim TotalO_Bgamt As Double
Dim TotalO_Cnamt As Double
Dim TotalO_Bramt As Double
Dim TotalO_Tfamt As Double
Dim TotalO_ATfamt As Double
Dim TotalO_Rmamt As Double
Dim Isum_Bgamt As Double
Dim Isum_Cnamt As Double
Dim Isum_Bramt As Double
Dim Isum_Tfamt As Double
Dim Isum_ATfamt As Double
Dim Isum_Rmamt As Double
Dim Isum_Bgamt_Y As Double
Dim Isum_Cnamt_Y As Double
Dim Isum_Bramt_Y As Double
Dim Isum_Tfamt_Y As Double
Dim Isum_ATfamt_Y As Double
Dim Isum_Rmamt_Y As Double
Dim TotalI_Bgamt As Double
Dim TotalI_Cnamt As Double
Dim TotalI_Bramt As Double
Dim TotalI_Tfamt As Double
Dim TotalI_ATfamt As Double
Dim TotalI_Rmamt As Double
Dim Hsum_Bgamt As Double
Dim Hsum_Cnamt As Double
Dim Hsum_Bramt As Double
Dim Hsum_Tfamt As Double
Dim Hsum_ATfamt As Double
Dim Hsum_Rmamt As Double
Dim Hsum_Bgamt_Y As Double
Dim Hsum_Cnamt_Y As Double
Dim Hsum_Bramt_Y As Double
Dim Hsum_Tfamt_Y As Double
Dim Hsum_ATfamt_Y As Double
Dim Hsum_Rmamt_Y As Double
Dim TotalH_Bgamt As Double
Dim TotalH_Cnamt As Double
Dim TotalH_Bramt As Double
Dim TotalH_Tfamt As Double
Dim TotalH_ATfamt As Double
Dim TotalH_Rmamt As Double
Dim Esum_Bgamt As Double
Dim Esum_Cnamt As Double
Dim Esum_Bramt As Double
Dim Esum_Tfamt As Double
Dim Esum_ATfamt As Double
Dim Esum_Rmamt As Double
Dim Esum_Bgamt_Y As Double
Dim Esum_Cnamt_Y As Double
Dim Esum_Bramt_Y As Double
Dim Esum_Tfamt_Y As Double
Dim Esum_ATfamt_Y As Double
Dim Esum_Rmamt_Y As Double
Dim TotalE_Bgamt As Double
Dim TotalE_Cnamt As Double
Dim TotalE_Bramt As Double
Dim TotalE_Tfamt As Double
Dim TotalE_ATfamt As Double
Dim TotalE_Rmamt As Double
Dim Tmp_Bgamt As String
Dim Tmp_Cnamt As String
Dim Tmp_Bramt As String
Dim Tmp_Tfamt As String
Dim Tmp_Atfamt As String
Dim Tmp_Rmamt As String

Dim countP As Integer
Dim countO As Integer
Dim countI As Integer
Dim countE As Integer

Dim Osum As Double
Dim Tsum As Double
Dim tmpType As String

Dim Tmp_Pyamt As String

      C_HEAD_FILE_FORMAT = "^100|" & VSP_NEW_LINE
      COLUMN_FORMAT = "!0|^19|^11|^46|^11|^!13" & VSP_NEW_LINE
      COLUMN_FORMAT2 = "!0|^19|^11|^11|^11|^11|^11|^11|^!13" & VSP_NEW_LINE
      DETAIL_FORMAT = "<0|<19|>11|>11|>11|>11|>11|>11|>13" & VSP_NEW_LINE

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
        countP = 0
        countO = 0
        countI = 0
        txtSumHei = 0
        strPrint = "|รวม|||||||" & VSP_NEW_LINE
        Call CalTextHeight(DETAIL_FORMAT, strPrint, pCol(), txtSumHei)
        
        For i = 1 To mCArray_Data.ItemCount
          txtHei = 0
          .TableBorder = tbAll
          .FontBold = G_FONTBOLDDETAIL
          tmpType = mCArray_Data(i, COL_DATA.EXP_GROUP_ID)
          
          If mCArray_Data(i, COL_DATA.BUDGET_AMT) <> "" Then
                Tmp_Bgamt = Format_Money(mCArray_Data(i, COL_DATA.BUDGET_AMT))
          Else
                Tmp_Bgamt = mCArray_Data(i, COL_DATA.BUDGET_AMT)
          End If
                
          If mCArray_Data(i, COL_DATA.CENTER_AMT) <> "" Then
                Tmp_Cnamt = Format_Money(mCArray_Data(i, COL_DATA.CENTER_AMT))
          Else
                Tmp_Cnamt = mCArray_Data(i, COL_DATA.CENTER_AMT)
          End If
                
          If mCArray_Data(i, COL_DATA.BRANCH_AMT) <> "" Then
                Tmp_Bramt = Format_Money(mCArray_Data(i, COL_DATA.BRANCH_AMT))
          Else
                Tmp_Bramt = mCArray_Data(i, COL_DATA.BRANCH_AMT)
          End If
                
          If mCArray_Data(i, COL_DATA.TRANSFER_AMT) <> "" Then
                Tmp_Tfamt = Format_Money(mCArray_Data(i, COL_DATA.TRANSFER_AMT))
          Else
                Tmp_Tfamt = mCArray_Data(i, COL_DATA.TRANSFER_AMT)
          End If
                
          If mCArray_Data(i, COL_DATA.AFT_TRANSFER_AMT) <> "" Then
                Tmp_Atfamt = Format_Money(mCArray_Data(i, COL_DATA.AFT_TRANSFER_AMT))
          Else
                Tmp_Atfamt = mCArray_Data(i, COL_DATA.AFT_TRANSFER_AMT)
          End If
            
          If mCArray_Data(i, COL_DATA.REMAIN_AMT) <> "" Then
                Tmp_Rmamt = Format_Money(mCArray_Data(i, COL_DATA.REMAIN_AMT))
          Else
                Tmp_Rmamt = mCArray_Data(i, COL_DATA.REMAIN_AMT)
          End If
          
          If mCArray_Data(i, COL_DATA.CENTER_AMT) <> "" Then
                If mCArray_Data(i, COL_DATA.BRANCH_AMT) <> "" Then
                    Tmp_Pyamt = Format_Money(val(mCArray_Data(i, COL_DATA.CENTER_AMT) + val(mCArray_Data(i, COL_DATA.BRANCH_AMT))))
                Else
                    Tmp_Pyamt = Format_Money(mCArray_Data(i, COL_DATA.CENTER_AMT))
                End If
          Else
                If mCArray_Data(i, COL_DATA.BRANCH_AMT) <> "" Then
                    Tmp_Pyamt = Format_Money(mCArray_Data(i, COL_DATA.BRANCH_AMT))
                Else
                    Tmp_Pyamt = mCArray_Data(i, COL_DATA.CENTER_AMT)
                End If
          End If
          
' ///////////////////////////////// Check P //////////////////
          If mCArray_Data(i, COL_DATA.BUDGET_TYPE) = CONST_BUDGET_TYPE_P Then

' ************************  แบบมีหัว-แบบรวมหัว CODE Inw BUNG  **********************
'             If tmpType <> mCArray_Data(i - 1, COL_DATA.EXP_GROUP_ID) Then
'                    .FontBold = True
'                    strprint = "|" & mCArray_Data(i, COL_DATA.EXP_GROUP_NAME) & "||||||"
'                    Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "")
'                    tmpType = mCArray_Data(i, COL_DATA.EXP_GROUP_ID)
'                    Psum_Bgamt = 0
'                    Psum_Cnamt = 0
'                    Psum_Bramt = 0
'                    Psum_Tfamt = 0
'                    Psum_ATfamt = 0
'                    Psum_Rmamt = 0
'                    Psum_Bgamt_Y = 0
'                    Psum_Cnamt_Y = 0
'                    Psum_Bramt_Y = 0
'                    Psum_Tfamt_Y = 0
'                    Psum_ATfamt_Y = 0
'                    Psum_Rmamt_Y = 0
'                    .FontBold = False
'             End If
             
             If mCArray_Data(i, COL_DATA.FROM_MIS_FLAG) = "N" Or mCArray_Data(i, COL_DATA.FROM_MIS_FLAG) = "Y" Then
                strPrint = "|" & mCArray_Data(i, COL_DATA.EXP_NAME) & "|" & Tmp_Bgamt & "|" & Tmp_Cnamt & _
                "|" & Tmp_Bramt & "|" & Tmp_Tfamt & "|" & Tmp_Atfamt & "|" & Tmp_Pyamt & "|" & Tmp_Rmamt & VSP_NEW_LINE
                
                If i = mCArray_Data.ItemCount Then
                    Call CalTextHeight(DETAIL_FORMAT, strPrint, pCol(), txtHei)
                    If .currentY + txtHei + (txtSumHei * 3) > .PageHeightBeforeNewPage Then
                        .NewPage
                    End If
                End If
                
                Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "|0.95|||||||")
                
                Psum_Bgamt = Psum_Bgamt + val(mCArray_Data(i, COL_DATA.BUDGET_AMT))
                Psum_Cnamt = Psum_Cnamt + val(mCArray_Data(i, COL_DATA.CENTER_AMT))
                Psum_Bramt = Psum_Bramt + val(mCArray_Data(i, COL_DATA.BRANCH_AMT))
                Psum_Tfamt = Psum_Tfamt + val(mCArray_Data(i, COL_DATA.TRANSFER_AMT))
                Psum_ATfamt = Psum_ATfamt + val(mCArray_Data(i, COL_DATA.AFT_TRANSFER_AMT))
                Psum_Rmamt = Psum_Rmamt + val(mCArray_Data(i, COL_DATA.REMAIN_AMT))

' ************************  แบบมีหัว-แบบรวมหัว CODE Inw BUNG  **********************
'                If mCArray_Data(i + 1, COL_DATA.EXP_GROUP_ID) <> mCArray_Data(i, COL_DATA.EXP_GROUP_ID) Or _
'                   mCArray_Data(i + 1, COL_DATA.FROM_MIS_FLAG) <> "N" Then
'                    .FontBold = True
'                    strprint = "|รวม" & mCArray_Data(i, COL_DATA.EXP_GROUP_NAME) & "|" & Format_Money(CStr(Psum_Bgamt)) & "|" & Format_Money(CStr(Psum_Cnamt)) & "|" & Format_Money(CStr(Psum_Bramt)) & "|" & _
'                    Format_Money(CStr(Psum_Tfamt)) & "|" & Format_Money(CStr(Psum_ATfamt)) & "|" & Format_Money(CStr(Psum_Rmamt)) & VSP_NEW_LINE
'                    Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol(), "")
'                    .FontBold = False
'
'                    TotalP_Bgamt = TotalP_Bgamt + Psum_Bgamt
'                    TotalP_Cnamt = TotalP_Cnamt + Psum_Cnamt
'                    TotalP_Bramt = TotalP_Bramt + Psum_Bramt
'                    TotalP_Tfamt = TotalP_Tfamt + Psum_Tfamt
'                    TotalP_ATfamt = TotalP_ATfamt + Psum_ATfamt
'                    TotalP_Rmamt = TotalP_Rmamt + Psum_Rmamt
'                End If
                
               If mCArray_Data(i + 1, COL_DATA.BUDGET_TYPE) <> mCArray_Data(i, COL_DATA.BUDGET_TYPE) Then
'               Or mCArray_Data(i + 1, COL_DATA.FROM_MIS_FLAG) <> "N" Then
                    .FontBold = True
                    
                    Psum_ATfamt = 0
                    If Psum_Tfamt <> 0 Then Psum_ATfamt = (Psum_Bgamt - Psum_Cnamt - Psum_Bramt) + Psum_Tfamt
                    
                    strPrint = "|รวม" & "|" & Format_Money(CStr(Psum_Bgamt)) & "|" & Format_Money(CStr(Psum_Cnamt)) & "|" & Format_Money(CStr(Psum_Bramt)) & "|" & _
                    Format_Money(CStr(Psum_Tfamt)) & "|" & Format_Money(CStr(Psum_ATfamt)) & "|" & Format_Money(CStr(Psum_Cnamt + Psum_Bramt)) & "|" & Format_Money(CStr(Psum_Rmamt)) & VSP_NEW_LINE
                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                    .FontBold = False
                    
                    TotalP_Bgamt = TotalP_Bgamt + Psum_Bgamt
                    TotalP_Cnamt = TotalP_Cnamt + Psum_Cnamt
                    TotalP_Bramt = TotalP_Bramt + Psum_Bramt
                    TotalP_Tfamt = TotalP_Tfamt + Psum_Tfamt
                    TotalP_ATfamt = TotalP_ATfamt + Psum_ATfamt
                    TotalP_Rmamt = TotalP_Rmamt + Psum_Rmamt
                End If
                
             Else
             
'                If countP = 0 Then
'                    .FontBold = True
'                    strPrint = "|ค่าวัสดุเครื่องจักรกล|||||||"
'                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
'                    tmpType = mCArray_Data(i, COL_DATA.EXP_GROUP_ID)
'                    countP = 1
'                    .FontBold = False
'                End If
                
                strPrint = "|" & mCArray_Data(i, COL_DATA.EXP_NAME) & "|" & Tmp_Bgamt & "|" & Tmp_Cnamt & _
                "|" & Tmp_Bramt & "|" & Tmp_Tfamt & "|" & Tmp_Atfamt & "|" & Tmp_Pyamt & "|" & Tmp_Rmamt & VSP_NEW_LINE
                
                If i = mCArray_Data.ItemCount Then
                    Call CalTextHeight(DETAIL_FORMAT, strPrint, pCol(), txtHei)
                    If .currentY + txtHei + (txtSumHei * 4) > .PageHeightBeforeNewPage Then
                        .NewPage
                    End If
                End If
                
                Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "|0.95|||||||")
                
                Psum_Bgamt_Y = Psum_Bgamt_Y + val(mCArray_Data(i, COL_DATA.BUDGET_AMT))
                Psum_Cnamt_Y = Psum_Cnamt_Y + val(mCArray_Data(i, COL_DATA.CENTER_AMT))
                Psum_Bramt_Y = Psum_Bramt_Y + val(mCArray_Data(i, COL_DATA.BRANCH_AMT))
                Psum_Tfamt_Y = Psum_Tfamt_Y + val(mCArray_Data(i, COL_DATA.TRANSFER_AMT))
                Psum_ATfamt_Y = Psum_ATfamt_Y + val(mCArray_Data(i, COL_DATA.AFT_TRANSFER_AMT))
                Psum_Rmamt_Y = Psum_Rmamt_Y + val(mCArray_Data(i, COL_DATA.REMAIN_AMT))
                
                If mCArray_Data(i + 1, COL_DATA.EXP_GROUP_ID) <> mCArray_Data(i, COL_DATA.EXP_GROUP_ID) Then
                'Or  mCArray_Data(i + 1, COL_DATA.FROM_MIS_FLAG) <> "Y" Then
                    .FontBold = True
                    
                    Psum_ATfamt_Y = 0
                    If Psum_Tfamt <> 0 Then Psum_ATfamt_Y = (Psum_Bgamt_Y - Psum_Cnamt_Y - Psum_Bramt_Y) + Psum_Tfamt_Y
                    
'                    strPrint = "|รวมค่าวัสดุเครื่องจักรกล|" & Format_Money(CStr(Psum_Bgamt_Y)) & "|" & Format_Money(CStr(Psum_Cnamt_Y)) & "|" & Format_Money(CStr(Psum_Bramt_Y)) & "|" & _
'                    Format_Money(CStr(Psum_Tfamt_Y)) & "|" & Format_Money(CStr(Psum_ATfamt_Y)) & "|" & Format_Money(CStr(Psum_Cnamt_Y + Psum_Bramt_Y)) & "|" & Format_Money(CStr(Psum_Rmamt_Y)) & VSP_NEW_LINE
'                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                    
                    Psum_ATfamt_Y = 0
                    Psum_ATfamt = 0
                    If Psum_Tfamt_Y + Psum_Tfamt <> 0 Then
                        Psum_ATfamt_Y = (Psum_Bgamt_Y - Psum_Cnamt_Y - Psum_Bramt_Y) + Psum_Tfamt_Y
                        Psum_ATfamt = (Psum_Bgamt - Psum_Cnamt - Psum_Bramt) + Psum_Tfamt
                    End If
                    
                    strPrint = "|รวม" & mCArray_Data(i, COL_DATA.EXP_GROUP_NAME) & "|" & Format_Money(CStr(Psum_Bgamt + Psum_Bgamt_Y)) & "|" & Format_Money(CStr(Psum_Cnamt + Psum_Cnamt_Y)) & "|" & Format_Money(CStr(Psum_Bramt + Psum_Bramt_Y)) & "|" & _
                    Format_Money(CStr(Psum_Tfamt + Psum_Tfamt_Y)) & "|" & Format_Money(CStr(Psum_ATfamt + Psum_ATfamt_Y)) & "|" & Format_Money(CStr(Psum_Cnamt + Psum_Cnamt_Y + Psum_Bramt + Psum_Bramt_Y)) & "|" & Format_Money(CStr(Psum_Rmamt + Psum_Rmamt_Y)) & VSP_NEW_LINE
                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                    countP = 0
                    .FontBold = False
                    
                    TotalP_Bgamt = TotalP_Bgamt + Psum_Bgamt_Y
                    TotalP_Cnamt = TotalP_Cnamt + Psum_Cnamt_Y
                    TotalP_Bramt = TotalP_Bramt + Psum_Bramt_Y
                    TotalP_Tfamt = TotalP_Tfamt + Psum_Tfamt_Y
                    TotalP_ATfamt = TotalP_ATfamt + Psum_ATfamt_Y
                    TotalP_Rmamt = TotalP_Rmamt + Psum_Rmamt_Y
                End If
                
             End If
             
             If (i <> mCArray_Data.ItemCount And mCArray_Data(i + 1, COL_DATA.BUDGET_TYPE) = CONST_BUDGET_TYPE_I) Or i = mCArray_Data.ItemCount Then
                .FontBold = True
                
                TotalP_ATfamt = 0
                If TotalP_Tfamt <> 0 Then TotalP_ATfamt = (TotalP_Bgamt - TotalP_Cnamt - TotalP_Bramt) + TotalP_Tfamt
                
                strPrint = "|รวมค่าใช้จ่ายก่อนงบลงทุน|" & Format_Money(CStr(TotalP_Bgamt)) & "|" & Format_Money(CStr(TotalP_Cnamt)) & "|" & Format_Money(CStr(TotalP_Bramt)) & "|" & _
                Format_Money(CStr(TotalP_Tfamt)) & "|" & Format_Money(CStr(TotalP_ATfamt)) & "|" & Format_Money(CStr(TotalP_Cnamt + TotalP_Bramt)) & "|" & Format_Money(CStr(TotalP_Rmamt)) & VSP_NEW_LINE
                Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                .FontBold = False
             End If
             
         End If
'//////////////////////////////// Check O ////////////////////////
         If mCArray_Data(i, COL_DATA.BUDGET_TYPE) = CONST_BUDGET_TYPE_O Then

             If tmpType <> mCArray_Data(i - 1, COL_DATA.EXP_GROUP_ID) Then
                    .FontBold = True
                    strPrint = "|" & mCArray_Data(i, COL_DATA.EXP_GROUP_NAME) & "|||||||"
                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                    tmpType = mCArray_Data(i, COL_DATA.EXP_GROUP_ID)
                    Osum_Bgamt = 0
                    Osum_Cnamt = 0
                    Osum_Bramt = 0
                    Osum_Tfamt = 0
                    Osum_ATfamt = 0
                    Osum_Rmamt = 0
                    Osum_Bgamt_Y = 0
                    Osum_Cnamt_Y = 0
                    Osum_Bramt_Y = 0
                    Osum_Tfamt_Y = 0
                    Osum_ATfamt_Y = 0
                    Osum_Rmamt_Y = 0
                    .FontBold = False
             End If
             
             If mCArray_Data(i, COL_DATA.FROM_MIS_FLAG) = "N" Or mCArray_Data(i, COL_DATA.FROM_MIS_FLAG) = "Y" Then
                strPrint = "|" & mCArray_Data(i, COL_DATA.EXP_NAME) & "|" & Tmp_Bgamt & "|" & Tmp_Cnamt & _
                "|" & Tmp_Bramt & "|" & Tmp_Tfamt & "|" & Tmp_Atfamt & "|" & Tmp_Pyamt & "|" & Tmp_Rmamt & VSP_NEW_LINE
                
                If i = mCArray_Data.ItemCount Then
                    Call CalTextHeight(DETAIL_FORMAT, strPrint, pCol(), txtHei)
                    If .currentY + txtHei + (txtSumHei * 3) > .PageHeightBeforeNewPage Then
                        .NewPage
                    End If
                End If
                
                Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "|0.95|||||||")
                
                Osum_Bgamt = Osum_Bgamt + val(mCArray_Data(i, COL_DATA.BUDGET_AMT))
                Osum_Cnamt = Osum_Cnamt + val(mCArray_Data(i, COL_DATA.CENTER_AMT))
                Osum_Bramt = Osum_Bramt + val(mCArray_Data(i, COL_DATA.BRANCH_AMT))
                Osum_Tfamt = Osum_Tfamt + val(mCArray_Data(i, COL_DATA.TRANSFER_AMT))
                Osum_ATfamt = Osum_ATfamt + val(mCArray_Data(i, COL_DATA.AFT_TRANSFER_AMT))
                Osum_Rmamt = Osum_Rmamt + val(mCArray_Data(i, COL_DATA.REMAIN_AMT))
                
                If mCArray_Data(i + 1, COL_DATA.EXP_GROUP_ID) <> mCArray_Data(i, COL_DATA.EXP_GROUP_ID) Then
'                Or mCArray_Data(i + 1, COL_DATA.FROM_MIS_FLAG) <> "N" Then
                    .FontBold = True
                    
                    Osum_ATfamt = 0
                    If Osum_Tfamt <> 0 Then Osum_ATfamt = (Osum_Bgamt - Osum_Cnamt - Osum_Bramt) + Osum_Tfamt
                    
                    strPrint = "|รวม" & mCArray_Data(i, COL_DATA.EXP_GROUP_NAME) & "|" & Format_Money(CStr(Osum_Bgamt)) & "|" & Format_Money(CStr(Osum_Cnamt)) & "|" & Format_Money(CStr(Osum_Bramt)) & "|" & _
                    Format_Money(CStr(Osum_Tfamt)) & "|" & Format_Money(CStr(Osum_ATfamt)) & "|" & Format_Money(CStr(Osum_Cnamt + Osum_Bramt)) & "|" & Format_Money(CStr(Osum_Rmamt)) & VSP_NEW_LINE
                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                    .FontBold = False
                    
                    TotalO_Bgamt = TotalO_Bgamt + Osum_Bgamt
                    TotalO_Cnamt = TotalO_Cnamt + Osum_Cnamt
                    TotalO_Bramt = TotalO_Bramt + Osum_Bramt
                    TotalO_Tfamt = TotalO_Tfamt + Osum_Tfamt
                    TotalO_ATfamt = TotalO_ATfamt + Osum_ATfamt
                    TotalO_Rmamt = TotalO_Rmamt + Osum_Rmamt
                End If
                
             Else
             
'                If countO = 0 Then
'                    .FontBold = True
'                    strPrint = "|ค่าวัสดุเครื่องจักรกล|||||||"
'                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
'                    tmpType = mCArray_Data(i, COL_DATA.EXP_GROUP_ID)
'                    countO = 1
'                    .FontBold = False
'                End If
                
                strPrint = "|" & mCArray_Data(i, COL_DATA.EXP_NAME) & "|" & Tmp_Bgamt & "|" & Tmp_Cnamt & _
                "|" & Tmp_Bramt & "|" & Tmp_Tfamt & "|" & Tmp_Atfamt & "|" & Tmp_Pyamt & "|" & Tmp_Rmamt & VSP_NEW_LINE
                
                If i = mCArray_Data.ItemCount Then
                    Call CalTextHeight(DETAIL_FORMAT, strPrint, pCol(), txtHei)
                    If .currentY + txtHei + (txtSumHei * 4) > .PageHeightBeforeNewPage Then
                        .NewPage
                    End If
                End If
                
                Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "|0.95|||||||")
                
                Osum_Bgamt_Y = Osum_Bgamt_Y + val(mCArray_Data(i, COL_DATA.BUDGET_AMT))
                Osum_Cnamt_Y = Osum_Cnamt_Y + val(mCArray_Data(i, COL_DATA.CENTER_AMT))
                Osum_Bramt_Y = Osum_Bramt_Y + val(mCArray_Data(i, COL_DATA.BRANCH_AMT))
                Osum_Tfamt_Y = Osum_Tfamt_Y + val(mCArray_Data(i, COL_DATA.TRANSFER_AMT))
                Osum_ATfamt_Y = Osum_ATfamt_Y + val(mCArray_Data(i, COL_DATA.AFT_TRANSFER_AMT))
                Osum_Rmamt_Y = Osum_Rmamt_Y + val(mCArray_Data(i, COL_DATA.REMAIN_AMT))
                
                If mCArray_Data(i + 1, COL_DATA.EXP_GROUP_ID) <> mCArray_Data(i, COL_DATA.EXP_GROUP_ID) Then
                'Or   mCArray_Data(i + 1, COL_DATA.FROM_MIS_FLAG) <> "Y" Then
                    .FontBold = True
                    
                    Osum_ATfamt_Y = 0
                    If Osum_Tfamt_Y <> 0 Then Osum_ATfamt_Y = (Osum_Bgamt_Y - Osum_Cnamt_Y - Osum_Bramt_Y) + Osum_Tfamt_Y
                    
'                    strPrint = "|รวมค่าวัสดุเครื่องจักรกล|" & Format_Money(CStr(Osum_Bgamt_Y)) & "|" & Format_Money(CStr(Osum_Cnamt_Y)) & "|" & Format_Money(CStr(Osum_Bramt_Y)) & "|" & _
'                    Format_Money(CStr(Osum_Tfamt_Y)) & "|" & Format_Money(CStr(Osum_ATfamt_Y)) & "|" & Format_Money(CStr(Osum_Cnamt_Y + Osum_Bramt_Y)) & "|" & Format_Money(CStr(Osum_Rmamt_Y)) & VSP_NEW_LINE
'                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                    
                    Osum_ATfamt_Y = 0
                    Osum_ATfamt = 0
                    If Osum_Tfamt_Y + Osum_Tfamt <> 0 Then
                        Osum_ATfamt_Y = (Osum_Bgamt_Y - Osum_Cnamt_Y - Osum_Bramt_Y) + Osum_Tfamt_Y
                        Osum_ATfamt = (Osum_Bgamt - Osum_Cnamt - Osum_Bramt) + Osum_Tfamt
                    End If
                    
                    strPrint = "|รวม" & mCArray_Data(i, COL_DATA.EXP_GROUP_NAME) & "|" & Format_Money(CStr(Osum_Bgamt + Osum_Bgamt_Y)) & "|" & Format_Money(CStr(Osum_Cnamt + Osum_Cnamt_Y)) & "|" & Format_Money(CStr(Osum_Bramt + Osum_Bramt_Y)) & "|" & _
                    Format_Money(CStr(Osum_Tfamt + Osum_Tfamt_Y)) & "|" & Format_Money(CStr(Osum_ATfamt + Osum_ATfamt_Y)) & "|" & Format_Money(CStr(Osum_Cnamt + Osum_Cnamt_Y + Osum_Bramt + Osum_Bramt_Y)) & "|" & Format_Money(CStr(Osum_Rmamt + Osum_Rmamt_Y)) & VSP_NEW_LINE
                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                    countO = 0
                    .FontBold = False
                    
                    TotalO_Bgamt = TotalO_Bgamt + Osum_Bgamt_Y
                    TotalO_Cnamt = TotalO_Cnamt + Osum_Cnamt_Y
                    TotalO_Bramt = TotalO_Bramt + Osum_Bramt_Y
                    TotalO_Tfamt = TotalO_Tfamt + Osum_Tfamt_Y
                    TotalO_ATfamt = TotalO_ATfamt + Osum_ATfamt_Y
                    TotalO_Rmamt = TotalO_Rmamt + Osum_Rmamt_Y
                End If
                
             End If
             
             If (i <> mCArray_Data.ItemCount And mCArray_Data(i + 1, COL_DATA.BUDGET_TYPE) = CONST_BUDGET_TYPE_I) Or i = mCArray_Data.ItemCount Then
                .FontBold = True
                
                TotalP_ATfamt = 0
                TotalO_ATfamt = 0
                If TotalP_Tfamt + TotalO_Tfamt <> 0 Then
                    TotalP_ATfamt = (TotalP_Bgamt - TotalP_Cnamt - TotalP_Bramt) + TotalP_Tfamt
                    TotalO_ATfamt = (TotalO_Bgamt - TotalO_Cnamt - TotalO_Bramt) + TotalO_Tfamt
                End If
                
                strPrint = "|รวมค่าใช้จ่ายก่อนงบลงทุน|" & Format_Money(CStr(TotalP_Bgamt + TotalO_Bgamt)) & "|" & Format_Money(CStr(TotalP_Cnamt + TotalO_Cnamt)) & "|" & Format_Money(CStr(TotalP_Bramt + TotalO_Bramt)) & "|" & _
                Format_Money(CStr(TotalP_Tfamt + TotalO_Tfamt)) & "|" & Format_Money(CStr(TotalP_ATfamt + TotalO_ATfamt)) & "|" & Format_Money(CStr(TotalP_Cnamt + TotalO_Cnamt + TotalP_Bramt + TotalO_Bramt)) & "|" & Format_Money(CStr(TotalP_Rmamt + TotalO_Rmamt)) & VSP_NEW_LINE
                Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                .FontBold = False
             End If
             
          End If
' /////////////////////////////////  Check I /////////////////////
          If mCArray_Data(i, COL_DATA.BUDGET_TYPE) = CONST_BUDGET_TYPE_I Then

             If tmpType <> mCArray_Data(i - 1, COL_DATA.EXP_GROUP_ID) Then
                    .FontBold = True
                    strPrint = "|" & mCArray_Data(i, COL_DATA.EXP_GROUP_NAME) & "|||||||"
                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                    tmpType = mCArray_Data(i, COL_DATA.EXP_GROUP_ID)
                    Isum_Bgamt = 0
                    Isum_Cnamt = 0
                    Isum_Bramt = 0
                    Isum_Tfamt = 0
                    Isum_ATfamt = 0
                    Isum_Rmamt = 0
                    Isum_Bgamt_Y = 0
                    Isum_Cnamt_Y = 0
                    Isum_Bramt_Y = 0
                    Isum_Tfamt_Y = 0
                    Isum_ATfamt_Y = 0
                    Isum_Rmamt_Y = 0
                    .FontBold = False
             End If
             
             If mCArray_Data(i, COL_DATA.FROM_MIS_FLAG) = "N" Or mCArray_Data(i, COL_DATA.FROM_MIS_FLAG) = "Y" Then
                Isum_Bgamt = Isum_Bgamt + val(mCArray_Data(i, COL_DATA.BUDGET_AMT))
                Isum_Cnamt = Isum_Cnamt + val(mCArray_Data(i, COL_DATA.CENTER_AMT))
                Isum_Bramt = Isum_Bramt + val(mCArray_Data(i, COL_DATA.BRANCH_AMT))
                Isum_Tfamt = Isum_Tfamt + val(mCArray_Data(i, COL_DATA.TRANSFER_AMT))
                Isum_ATfamt = Isum_ATfamt + val(mCArray_Data(i, COL_DATA.AFT_TRANSFER_AMT))
                Isum_Rmamt = Isum_Rmamt + val(mCArray_Data(i, COL_DATA.REMAIN_AMT))
                
                strPrint = "|" & mCArray_Data(i, COL_DATA.EXP_NAME) & "|" & Tmp_Bgamt & "|" & Tmp_Cnamt & _
                "|" & Tmp_Bramt & "|" & Tmp_Tfamt & "|" & Tmp_Atfamt & "|" & Tmp_Pyamt & "|" & Tmp_Rmamt & VSP_NEW_LINE
                
                If i = mCArray_Data.ItemCount Then
                    Call CalTextHeight(DETAIL_FORMAT, strPrint, pCol(), txtHei)
                    If .currentY + txtHei + (txtSumHei * 2) > .PageHeightBeforeNewPage Then
                        .NewPage
                    End If
                End If
                
                Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "|0.95|||||||")
                
                If mCArray_Data(i + 1, COL_DATA.EXP_GROUP_ID) <> mCArray_Data(i, COL_DATA.EXP_GROUP_ID) Then
'                 Or  mCArray_Data(i + 1, COL_DATA.FROM_MIS_FLAG) <> "N" Then
                    .FontBold = True
                    
                    Isum_ATfamt = 0
                    If Isum_Tfamt <> 0 Then Isum_ATfamt = (Isum_Bgamt - Isum_Cnamt - Isum_Bramt) + Isum_Tfamt
                    
                    strPrint = "|รวม" & mCArray_Data(i, COL_DATA.EXP_GROUP_NAME) & "|" & Format_Money(CStr(Isum_Bgamt)) & "|" & Format_Money(CStr(Isum_Cnamt)) & "|" & Format_Money(CStr(Isum_Bramt)) & "|" & _
                    Format_Money(CStr(Isum_Tfamt)) & "|" & Format_Money(CStr(Isum_ATfamt)) & "|" & Format_Money(CStr(Isum_Cnamt + Isum_Bramt)) & "|" & Format_Money(CStr(Isum_Rmamt)) & VSP_NEW_LINE
                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                    .FontBold = False
                    
                    TotalI_Bgamt = TotalI_Bgamt + Isum_Bgamt
                    TotalI_Cnamt = TotalI_Cnamt + Isum_Cnamt
                    TotalI_Bramt = TotalI_Bramt + Isum_Bramt
                    TotalI_Tfamt = TotalI_Tfamt + Isum_Tfamt
                    TotalI_ATfamt = TotalI_ATfamt + Isum_ATfamt
                    TotalI_Rmamt = TotalI_Rmamt + Isum_Rmamt
                End If
                
             Else
             
'                If countI = 0 Then
'                    .FontBold = True
'                    strPrint = "|ค่าวัสดุเครื่องจักรกล|||||||"
'                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
'                    tmpType = mCArray_Data(i, COL_DATA.EXP_GROUP_ID)
'                    countI = 1
'                    .FontBold = False
'                End If
                
                Isum_Bgamt_Y = Isum_Bgamt_Y + val(mCArray_Data(i, COL_DATA.BUDGET_AMT))
                Isum_Cnamt_Y = Isum_Cnamt_Y + val(mCArray_Data(i, COL_DATA.CENTER_AMT))
                Isum_Bramt_Y = Isum_Bramt_Y + val(mCArray_Data(i, COL_DATA.BRANCH_AMT))
                Isum_Tfamt_Y = Isum_Tfamt_Y + val(mCArray_Data(i, COL_DATA.TRANSFER_AMT))
                Isum_ATfamt_Y = Isum_ATfamt_Y + val(mCArray_Data(i, COL_DATA.AFT_TRANSFER_AMT))
                Isum_Rmamt_Y = Isum_Rmamt_Y + val(mCArray_Data(i, COL_DATA.REMAIN_AMT))
                
                strPrint = "|" & mCArray_Data(i, COL_DATA.EXP_NAME) & "|" & Tmp_Bgamt & "|" & Tmp_Cnamt & _
                "|" & Tmp_Bramt & "|" & Tmp_Tfamt & "|" & Tmp_Atfamt & "|" & Tmp_Pyamt & "|" & Tmp_Rmamt & VSP_NEW_LINE
                
                If i = mCArray_Data.ItemCount Then
                    Call CalTextHeight(DETAIL_FORMAT, strPrint, pCol(), txtHei)
                    If .currentY + txtHei + (txtSumHei * 3) > .PageHeightBeforeNewPage Then
                        .NewPage
                    End If
                End If
                
                Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "|0.95|||||||")
                
                If mCArray_Data(i + 1, COL_DATA.EXP_GROUP_ID) <> mCArray_Data(i, COL_DATA.EXP_GROUP_ID) Then
                'Or mCArray_Data(i + 1, COL_DATA.FROM_MIS_FLAG) <> "Y" Then
                    .FontBold = True
                    
                    Isum_ATfamt_Y = 0
                    If Isum_Tfamt_Y <> 0 Then Isum_ATfamt_Y = (Isum_Bgamt_Y - Isum_Cnamt_Y - Isum_Bramt_Y) + Isum_Tfamt_Y
                    
'                    strPrint = "|รวมค่าวัสดุเครื่องจักรกล|" & Format_Money(CStr(Isum_Bgamt_Y)) & "|" & Format_Money(CStr(Isum_Cnamt_Y)) & "|" & Format_Money(CStr(Isum_Bramt_Y)) & "|" & _
'                    Format_Money(CStr(Isum_Tfamt_Y)) & "|" & Format_Money(CStr(Isum_ATfamt_Y)) & "|" & Format_Money(CStr(Isum_Cnamt_Y + Isum_Bramt_Y)) & "|" & Format_Money(CStr(Isum_Rmamt_Y)) & VSP_NEW_LINE
'                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                    
                    Isum_ATfamt_Y = 0
                    Isum_ATfamt = 0
                    If Isum_Tfamt_Y + Isum_Tfamt <> 0 Then
                        Isum_ATfamt_Y = (Isum_Bgamt_Y - Isum_Cnamt_Y - Isum_Bramt_Y) + Isum_Tfamt_Y
                        Isum_ATfamt = (Isum_Bgamt - Isum_Cnamt - Isum_Bramt) + Isum_Tfamt
                    End If
                    
                    strPrint = "|รวม" & mCArray_Data(i, COL_DATA.EXP_GROUP_NAME) & "|" & Format_Money(CStr(Isum_Bgamt + Isum_Bgamt_Y)) & "|" & Format_Money(CStr(Isum_Cnamt + Isum_Cnamt_Y)) & "|" & Format_Money(CStr(Isum_Bramt + Isum_Bramt_Y)) & "|" & _
                    Format_Money(CStr(Isum_Tfamt + Isum_Tfamt_Y)) & "|" & Format_Money(CStr(Isum_ATfamt + Isum_ATfamt_Y)) & "|" & Format_Money(CStr(Isum_Cnamt + Isum_Cnamt_Y + Isum_Bramt + Isum_Bramt_Y)) & "|" & Format_Money(CStr(Isum_Rmamt + Isum_Rmamt_Y)) & VSP_NEW_LINE
                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                    countI = 0
                    .FontBold = False
                    
                    TotalI_Bgamt = TotalI_Bgamt + Isum_Bgamt_Y
                    TotalI_Cnamt = TotalI_Cnamt + Isum_Cnamt_Y
                    TotalI_Bramt = TotalI_Bramt + Isum_Bramt_Y
                    TotalI_Tfamt = TotalI_Tfamt + Isum_Tfamt_Y
                    TotalI_ATfamt = TotalI_ATfamt + Isum_ATfamt_Y
                    TotalI_Rmamt = TotalI_Rmamt + Isum_Rmamt_Y
                End If
                
             End If
             
          End If
 ' /////////////////////////////////  Check H /////////////////////
          If mCArray_Data(i, COL_DATA.BUDGET_TYPE) = CONST_BUDGET_TYPE_H Then

             If tmpType <> mCArray_Data(i - 1, COL_DATA.EXP_GROUP_ID) Then
                    .FontBold = True
                    strPrint = "|" & mCArray_Data(i, COL_DATA.EXP_GROUP_NAME) & "|||||||"
                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                    tmpType = mCArray_Data(i, COL_DATA.EXP_GROUP_ID)
                    Hsum_Bgamt = 0
                    Hsum_Cnamt = 0
                    Hsum_Bramt = 0
                    Hsum_Tfamt = 0
                    Hsum_ATfamt = 0
                    Hsum_Rmamt = 0
                    Hsum_Bgamt_Y = 0
                    Hsum_Cnamt_Y = 0
                    Hsum_Bramt_Y = 0
                    Hsum_Tfamt_Y = 0
                    Hsum_ATfamt_Y = 0
                    Hsum_Rmamt_Y = 0
                    .FontBold = False
             End If
             
             If mCArray_Data(i, COL_DATA.FROM_MIS_FLAG) = "N" Or mCArray_Data(i, COL_DATA.FROM_MIS_FLAG) = "Y" Then
                Hsum_Bgamt = Hsum_Bgamt + val(mCArray_Data(i, COL_DATA.BUDGET_AMT))
                Hsum_Cnamt = Hsum_Cnamt + val(mCArray_Data(i, COL_DATA.CENTER_AMT))
                Hsum_Bramt = Hsum_Bramt + val(mCArray_Data(i, COL_DATA.BRANCH_AMT))
                Hsum_Tfamt = Hsum_Tfamt + val(mCArray_Data(i, COL_DATA.TRANSFER_AMT))
                Hsum_ATfamt = Hsum_ATfamt + val(mCArray_Data(i, COL_DATA.AFT_TRANSFER_AMT))
                Hsum_Rmamt = Hsum_Rmamt + val(mCArray_Data(i, COL_DATA.REMAIN_AMT))
                
                strPrint = "|" & mCArray_Data(i, COL_DATA.EXP_NAME) & "|" & Tmp_Bgamt & "|" & Tmp_Cnamt & _
                "|" & Tmp_Bramt & "|" & Tmp_Tfamt & "|" & Tmp_Atfamt & "|" & Tmp_Pyamt & "|" & Tmp_Rmamt & VSP_NEW_LINE
                
                If i = mCArray_Data.ItemCount Then
                    Call CalTextHeight(DETAIL_FORMAT, strPrint, pCol(), txtHei)
                    If .currentY + txtHei + (txtSumHei * 2) > .PageHeightBeforeNewPage Then
                        .NewPage
                    End If
                End If
                
                Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "|0.95|||||||")
                
                If mCArray_Data(i + 1, COL_DATA.EXP_GROUP_ID) <> mCArray_Data(i, COL_DATA.EXP_GROUP_ID) Then
'                 Or  mCArray_Data(i + 1, COL_DATA.FROM_MIS_FLAG) <> "N" Then
                    .FontBold = True
                    
                    Hsum_ATfamt = 0
                    If Hsum_Tfamt <> 0 Then Hsum_ATfamt = (Hsum_Bgamt - Hsum_Cnamt - Hsum_Bramt) + Hsum_Tfamt
                    
                    strPrint = "|รวม" & mCArray_Data(i, COL_DATA.EXP_GROUP_NAME) & "|" & Format_Money(CStr(Hsum_Bgamt)) & "|" & Format_Money(CStr(Hsum_Cnamt)) & "|" & Format_Money(CStr(Hsum_Bramt)) & "|" & _
                    Format_Money(CStr(Hsum_Tfamt)) & "|" & Format_Money(CStr(Hsum_ATfamt)) & "|" & Format_Money(CStr(Hsum_Cnamt + Hsum_Bramt)) & "|" & Format_Money(CStr(Hsum_Rmamt)) & VSP_NEW_LINE
                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                    .FontBold = False
                    
                    TotalH_Bgamt = TotalH_Bgamt + Hsum_Bgamt
                    TotalH_Cnamt = TotalH_Cnamt + Hsum_Cnamt
                    TotalH_Bramt = TotalH_Bramt + Hsum_Bramt
                    TotalH_Tfamt = TotalH_Tfamt + Hsum_Tfamt
                    TotalH_ATfamt = TotalH_ATfamt + Hsum_ATfamt
                    TotalH_Rmamt = TotalH_Rmamt + Hsum_Rmamt
                End If
                
             Else
             
'                If countI = 0 Then
'                    .FontBold = True
'                    strPrint = "|ค่าวัสดุเครื่องจักรกล|||||||"
'                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
'                    tmpType = mCArray_Data(i, COL_DATA.EXP_GROUP_ID)
'                    countI = 1
'                    .FontBold = False
'                End If
                
                Hsum_Bgamt_Y = Hsum_Bgamt_Y + val(mCArray_Data(i, COL_DATA.BUDGET_AMT))
                Hsum_Cnamt_Y = Hsum_Cnamt_Y + val(mCArray_Data(i, COL_DATA.CENTER_AMT))
                Hsum_Bramt_Y = Hsum_Bramt_Y + val(mCArray_Data(i, COL_DATA.BRANCH_AMT))
                Hsum_Tfamt_Y = Hsum_Tfamt_Y + val(mCArray_Data(i, COL_DATA.TRANSFER_AMT))
                Hsum_ATfamt_Y = Hsum_ATfamt_Y + val(mCArray_Data(i, COL_DATA.AFT_TRANSFER_AMT))
                Hsum_Rmamt_Y = Hsum_Rmamt_Y + val(mCArray_Data(i, COL_DATA.REMAIN_AMT))
                
                strPrint = "|" & mCArray_Data(i, COL_DATA.EXP_NAME) & "|" & Tmp_Bgamt & "|" & Tmp_Cnamt & _
                "|" & Tmp_Bramt & "|" & Tmp_Tfamt & "|" & Tmp_Atfamt & "|" & Tmp_Pyamt & "|" & Tmp_Rmamt & VSP_NEW_LINE
                
                If i = mCArray_Data.ItemCount Then
                    Call CalTextHeight(DETAIL_FORMAT, strPrint, pCol(), txtHei)
                    If .currentY + txtHei + (txtSumHei * 3) > .PageHeightBeforeNewPage Then
                        .NewPage
                    End If
                End If
                
                Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "|0.95|||||||")
                
                If mCArray_Data(i + 1, COL_DATA.EXP_GROUP_ID) <> mCArray_Data(i, COL_DATA.EXP_GROUP_ID) Then
                'Or mCArray_Data(i + 1, COL_DATA.FROM_MIS_FLAG) <> "Y" Then
                    .FontBold = True
                    
                    Hsum_ATfamt_Y = 0
                    If Hsum_Tfamt_Y <> 0 Then Hsum_ATfamt_Y = (Hsum_Bgamt_Y - Hsum_Cnamt_Y - Hsum_Bramt_Y) + Hsum_Tfamt_Y
                    
'                    strPrint = "|รวมค่าวัสดุเครื่องจักรกล|" & Format_Money(CStr(Hsum_Bgamt_Y)) & "|" & Format_Money(CStr(Hsum_Cnamt_Y)) & "|" & Format_Money(CStr(Hsum_Bramt_Y)) & "|" & _
'                    Format_Money(CStr(Hsum_Tfamt_Y)) & "|" & Format_Money(CStr(Hsum_ATfamt_Y)) & "|" & Format_Money(CStr(Hsum_Cnamt_Y + Hsum_Bramt_Y)) & "|" & Format_Money(CStr(Hsum_Rmamt_Y)) & VSP_NEW_LINE
'                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                    
                    Hsum_ATfamt_Y = 0
                    Hsum_ATfamt = 0
                    If Hsum_Tfamt_Y + Hsum_Tfamt <> 0 Then
                        Hsum_ATfamt_Y = (Hsum_Bgamt_Y - Hsum_Cnamt_Y - Hsum_Bramt_Y) + Hsum_Tfamt_Y
                        Hsum_ATfamt = (Hsum_Bgamt - Hsum_Cnamt - Hsum_Bramt) + Hsum_Tfamt
                    End If
                    
                    strPrint = "|รวม" & mCArray_Data(i, COL_DATA.EXP_GROUP_NAME) & "|" & Format_Money(CStr(Hsum_Bgamt + Hsum_Bgamt_Y)) & "|" & Format_Money(CStr(Hsum_Cnamt + Hsum_Cnamt_Y)) & "|" & Format_Money(CStr(Hsum_Bramt + Hsum_Bramt_Y)) & "|" & _
                    Format_Money(CStr(Hsum_Tfamt + Hsum_Tfamt_Y)) & "|" & Format_Money(CStr(Hsum_ATfamt + Hsum_ATfamt_Y)) & "|" & Format_Money(CStr(Hsum_Cnamt + Hsum_Cnamt_Y + Hsum_Bramt + Hsum_Bramt_Y)) & "|" & Format_Money(CStr(Hsum_Rmamt + Hsum_Rmamt_Y)) & VSP_NEW_LINE
                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                    countI = 0
                    .FontBold = False
                    
                    TotalH_Bgamt = TotalH_Bgamt + Hsum_Bgamt_Y
                    TotalH_Cnamt = TotalH_Cnamt + Hsum_Cnamt_Y
                    TotalH_Bramt = TotalH_Bramt + Hsum_Bramt_Y
                    TotalH_Tfamt = TotalH_Tfamt + Hsum_Tfamt_Y
                    TotalH_ATfamt = TotalH_ATfamt + Hsum_ATfamt_Y
                    TotalH_Rmamt = TotalH_Rmamt + Hsum_Rmamt_Y
                End If
                
             End If
             
          End If
' /////////////////////////////////  Check E /////////////////////
          If mCArray_Data(i, COL_DATA.BUDGET_TYPE) = CONST_BUDGET_TYPE_E Then

             If tmpType <> mCArray_Data(i - 1, COL_DATA.EXP_GROUP_ID) Then
                    .FontBold = True
                    strPrint = "|" & mCArray_Data(i, COL_DATA.EXP_GROUP_NAME) & "|||||||"
                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                    tmpType = mCArray_Data(i, COL_DATA.EXP_GROUP_ID)
                    Esum_Bgamt = 0
                    Esum_Cnamt = 0
                    Esum_Bramt = 0
                    Esum_Tfamt = 0
                    Esum_ATfamt = 0
                    Esum_Rmamt = 0
                    Esum_Bgamt_Y = 0
                    Esum_Cnamt_Y = 0
                    Esum_Bramt_Y = 0
                    Esum_Tfamt_Y = 0
                    Esum_ATfamt_Y = 0
                    Esum_Rmamt_Y = 0
                    .FontBold = False
             End If
             
             If mCArray_Data(i, COL_DATA.FROM_MIS_FLAG) = "N" Or mCArray_Data(i, COL_DATA.FROM_MIS_FLAG) = "Y" Then
                Esum_Bgamt = Esum_Bgamt + val(mCArray_Data(i, COL_DATA.BUDGET_AMT))
                Esum_Cnamt = Esum_Cnamt + val(mCArray_Data(i, COL_DATA.CENTER_AMT))
                Esum_Bramt = Esum_Bramt + val(mCArray_Data(i, COL_DATA.BRANCH_AMT))
                Esum_Tfamt = Esum_Tfamt + val(mCArray_Data(i, COL_DATA.TRANSFER_AMT))
                Esum_ATfamt = Esum_ATfamt + val(mCArray_Data(i, COL_DATA.AFT_TRANSFER_AMT))
                Esum_Rmamt = Esum_Rmamt + val(mCArray_Data(i, COL_DATA.REMAIN_AMT))
                
                strPrint = "|" & mCArray_Data(i, COL_DATA.EXP_NAME) & "|" & Tmp_Bgamt & "|" & Tmp_Cnamt & _
                "|" & Tmp_Bramt & "|" & Tmp_Tfamt & "|" & Tmp_Atfamt & "|" & Tmp_Pyamt & "|" & Tmp_Rmamt & VSP_NEW_LINE
                
                If i = mCArray_Data.ItemCount Then
                    Call CalTextHeight(DETAIL_FORMAT, strPrint, pCol(), txtHei)
                    If .currentY + txtHei + (txtSumHei * 2) > .PageHeightBeforeNewPage Then
                        .NewPage
                    End If
                End If
                
                Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "|0.95|||||||")
                
                If mCArray_Data(i + 1, COL_DATA.EXP_GROUP_ID) <> mCArray_Data(i, COL_DATA.EXP_GROUP_ID) Then
'                Or mCArray_Data(i + 1, COL_DATA.FROM_MIS_FLAG) <> "N" Then
                    .FontBold = True
                    
                    Esum_ATfamt = 0
                    If Esum_Tfamt <> 0 Then Esum_ATfamt = (Esum_Bgamt - Esum_Cnamt - Esum_Bramt) + Esum_Tfamt
                    
                    strPrint = "|รวม" & mCArray_Data(i, COL_DATA.EXP_GROUP_NAME) & "|" & Format_Money(CStr(Esum_Bgamt)) & "|" & Format_Money(CStr(Esum_Cnamt)) & "|" & Format_Money(CStr(Esum_Bramt)) & "|" & _
                    Format_Money(CStr(Esum_Tfamt)) & "|" & Format_Money(CStr(Esum_ATfamt)) & "|" & Format_Money(CStr(Esum_Cnamt + Esum_Bramt)) & "|" & Format_Money(CStr(Esum_Rmamt)) & VSP_NEW_LINE
                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                    .FontBold = False
                    
                    TotalE_Bgamt = TotalE_Bgamt + Esum_Bgamt
                    TotalE_Cnamt = TotalE_Cnamt + Esum_Cnamt
                    TotalE_Bramt = TotalE_Bramt + Esum_Bramt
                    TotalE_Tfamt = TotalE_Tfamt + Esum_Tfamt
                    TotalE_ATfamt = TotalE_ATfamt + Esum_ATfamt
                    TotalE_Rmamt = TotalE_Rmamt + Esum_Rmamt
                End If
                
             Else
             
'                If countI = 0 Then
'                    .FontBold = True
'                    strPrint = "|ค่าวัสดุเครื่องจักรกล|||||||"
'                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
'                    tmpType = mCArray_Data(i, COL_DATA.EXP_GROUP_ID)
'                    countI = 1
'                    .FontBold = False
'                End If
                
                Esum_Bgamt_Y = Esum_Bgamt_Y + val(mCArray_Data(i, COL_DATA.BUDGET_AMT))
                Esum_Cnamt_Y = Esum_Cnamt_Y + val(mCArray_Data(i, COL_DATA.CENTER_AMT))
                Esum_Bramt_Y = Esum_Bramt_Y + val(mCArray_Data(i, COL_DATA.BRANCH_AMT))
                Esum_Tfamt_Y = Esum_Tfamt_Y + val(mCArray_Data(i, COL_DATA.TRANSFER_AMT))
                Esum_ATfamt_Y = Esum_ATfamt_Y + val(mCArray_Data(i, COL_DATA.AFT_TRANSFER_AMT))
                Esum_Rmamt_Y = Esum_Rmamt_Y + val(mCArray_Data(i, COL_DATA.REMAIN_AMT))
                
                strPrint = "|" & mCArray_Data(i, COL_DATA.EXP_NAME) & "|" & Tmp_Bgamt & "|" & Tmp_Cnamt & _
                "|" & Tmp_Bramt & "|" & Tmp_Tfamt & "|" & Tmp_Atfamt & "|" & Tmp_Pyamt & "|" & Tmp_Rmamt & VSP_NEW_LINE
                
                If i = mCArray_Data.ItemCount Then
                    Call CalTextHeight(DETAIL_FORMAT, strPrint, pCol(), txtHei)
                    If .currentY + txtHei + (txtSumHei * 3) > .PageHeightBeforeNewPage Then
                        .NewPage
                    End If
                End If
                
                Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "|0.95|||||||")
                
                If mCArray_Data(i + 1, COL_DATA.EXP_GROUP_ID) <> mCArray_Data(i, COL_DATA.EXP_GROUP_ID) Then
                'Or  mCArray_Data(i + 1, COL_DATA.FROM_MIS_FLAG) <> "Y" Then
                    .FontBold = True
                    
                    Esum_ATfamt_Y = 0
                    If Esum_Tfamt_Y <> 0 Then Esum_ATfamt_Y = (Esum_Bgamt_Y - Esum_Cnamt_Y - Esum_Bramt_Y) + Esum_Tfamt_Y
                    
'                    strPrint = "|รวมค่าวัสดุเครื่องจักรกล|" & Format_Money(CStr(Esum_Bgamt_Y)) & "|" & Format_Money(CStr(Esum_Cnamt_Y)) & "|" & Format_Money(CStr(Esum_Bramt_Y)) & "|" & _
'                    Format_Money(CStr(Esum_Tfamt_Y)) & "|" & Format_Money(CStr(Esum_ATfamt_Y)) & "|" & Format_Money(CStr(Esum_Cnamt_Y + Esum_Bramt_Y)) & "|" & Format_Money(CStr(Esum_Rmamt_Y)) & VSP_NEW_LINE
'                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                    
                    Esum_ATfamt_Y = 0
                    Esum_ATfamt = 0
                    If Esum_Tfamt_Y + Esum_Tfamt <> 0 Then
                        Esum_ATfamt_Y = (Esum_Bgamt_Y - Esum_Cnamt_Y - Esum_Bramt_Y) + Esum_Tfamt_Y
                        Esum_ATfamt = (Esum_Bgamt - Esum_Cnamt - Esum_Bramt) + Esum_Tfamt
                    End If
                    
                    strPrint = "|รวม" & mCArray_Data(i, COL_DATA.EXP_GROUP_NAME) & "|" & Format_Money(CStr(Esum_Bgamt + Esum_Bgamt_Y)) & "|" & Format_Money(CStr(Esum_Cnamt + Esum_Cnamt_Y)) & "|" & Format_Money(CStr(Esum_Bramt + Esum_Bramt_Y)) & "|" & _
                    Format_Money(CStr(Esum_Tfamt + Esum_Tfamt_Y)) & "|" & Format_Money(CStr(Esum_ATfamt + Esum_ATfamt_Y)) & "|" & Format_Money(CStr(Esum_Cnamt + Esum_Cnamt_Y + Esum_Bramt + Esum_Bramt_Y)) & "|" & Format_Money(CStr(Esum_Rmamt + Esum_Rmamt_Y)) & VSP_NEW_LINE
                    Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
                    countI = 0
                    .FontBold = False
                    
                    TotalE_Bgamt = TotalE_Bgamt + Esum_Bgamt_Y
                    TotalE_Cnamt = TotalE_Cnamt + Esum_Cnamt_Y
                    TotalE_Bramt = TotalE_Bramt + Esum_Bramt_Y
                    TotalE_Tfamt = TotalE_Tfamt + Esum_Tfamt_Y
                    TotalE_ATfamt = TotalE_ATfamt + Esum_ATfamt_Y
                    TotalE_Rmamt = TotalE_Rmamt + Esum_Rmamt_Y
                End If
                
             End If
             
          End If
           
        Next i
        
        .FontBold = True
        
        TotalP_ATfamt = 0
        TotalO_ATfamt = 0
        TotalI_ATfamt = 0
        TotalH_ATfamt = 0
        TotalE_ATfamt = 0
         
        If TotalP_Tfamt + TotalO_Tfamt + TotalI_Tfamt + TotalH_Tfamt + TotalE_Tfamt <> 0 Then
            TotalP_ATfamt = (TotalP_Bgamt - TotalP_Cnamt - TotalP_Bramt) + TotalP_Tfamt
            TotalO_ATfamt = (TotalO_Bgamt - TotalO_Cnamt - TotalO_Bramt) + TotalO_Tfamt
            TotalI_ATfamt = (TotalI_Bgamt - TotalI_Cnamt - TotalI_Bramt) + TotalI_Tfamt
            TotalH_ATfamt = (TotalH_Bgamt - TotalH_Cnamt - TotalH_Bramt) + TotalH_Tfamt
            TotalE_ATfamt = (TotalE_Bgamt - TotalE_Cnamt - TotalE_Bramt) + TotalE_Tfamt
        End If
        
        strPrint = "|รวมทั้งสิ้น|" & Format_Money(CStr(TotalP_Bgamt + TotalO_Bgamt + TotalI_Bgamt + TotalH_Bgamt + TotalE_Bgamt)) & "|" & Format_Money(CStr(TotalP_Cnamt + TotalO_Cnamt + TotalI_Cnamt + TotalH_Cnamt + TotalE_Cnamt)) & "|" & Format_Money(CStr(TotalP_Bramt + TotalO_Bramt + TotalI_Bramt + TotalH_Bramt + TotalE_Bramt)) & "|" & _
        Format_Money(CStr(TotalP_Tfamt + TotalO_Tfamt + TotalI_Tfamt + TotalH_Tfamt + TotalE_Tfamt)) & "|" & Format_Money(CStr(TotalP_ATfamt + TotalO_ATfamt + TotalI_ATfamt + TotalH_ATfamt + TotalE_ATfamt)) & "|" & Format_Money(CStr(TotalP_Cnamt + TotalO_Cnamt + TotalI_Cnamt + TotalH_Cnamt + TotalE_Cnamt + TotalP_Bramt + TotalO_Bramt + TotalI_Bramt + TotalH_Bramt + TotalE_Bramt)) & "|" & _
        Format_Money(CStr(TotalP_Rmamt + TotalO_Rmamt + TotalI_Rmamt + TotalH_Rmamt + TotalE_Rmamt)) & VSP_NEW_LINE
        Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "")
        .FontBold = False
        
        isLastPage = True
        
     .EndDoc
      
     Call PrintOverlayPageNo(mvsp)
      
     End With

      
   '///////////////////////////////  EndDoc  ///////////////////////////////////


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

   Dim pCol() As Long
   Dim tblBorder As TableBorderSettings
   Dim intFSize As Integer
   Dim blnFBold As Boolean
   Dim strCenterLine1 As String
   Dim strCenterLine2 As String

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

      strCenterLine1 = TITLE_NAME & " " & mParam("BUDGET_YEAR")
      If mParam("END_COND_DATE") <> "" Then
        strCenterLine2 = "ณ " & CStr(CInt(Mid$(mParam("END_COND_DATE"), 1, 2))) & " " & LongMonthTH(Mid$(mParam("END_COND_DATE"), 4, 2)) & " " & Mid$(mParam("END_COND_DATE"), 7, 4)
      End If

      Call PrintReportHeader(mvsp _
         , pCenterLine1:=strCenterLine1, pHeaderSize1:=.FontSize _
         , pCenterLine2:=strCenterLine2)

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

   Dim pCol() As Long
   Dim tbdTemp As TableBorderSettings
   Dim fbTemp As Boolean
   Dim strPrint  As String
   Dim sTableHead As String
   
   Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   With mvsp
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER - 1
      
      tbdTemp = .TableBorder
      fbTemp = .FontBold
      i = iHeader
      
      .FontBold = True
      .TableBorder = tbAll
      .StartTable
      strPrint = "|รายการ|ประมาณการรายจ่าย|ผูกพันงบประมาณ||||รวมผูกพันงบประมาณ|คงเหลือ" & VSP_NEW_LINE
      Call .AddTable_MAdj(COLUMN_FORMAT2, strPrint, pCol(), "")
      strPrint = "|||ส่วนกลาง|โอนขายบิล|โอนถัวจ่าย|ยอดคงเหลือ" & vbCrLf & "หลังโอนถัวจ่าย||" & VSP_NEW_LINE
      Call .AddTable_MAdj(COLUMN_FORMAT2, strPrint, pCol(), "")
      Call .TableCell(4, tcColSpan, 1, 4, 1, 7)
      Call .TableCell(2, tcRowSpan, 1, 3, 2, 3)
      Call .TableCell(taCenterMiddle, tcAlign, 1, 3)
      Call .TableCell(2, tcRowSpan, 1, 2, 2, 2)
      Call .TableCell(taCenterMiddle, tcAlign, 1, 2)
      Call .TableCell(2, tcRowSpan, 1, 8, 2, 8)
      Call .TableCell(taCenterMiddle, tcAlign, 1, 8)
      Call .TableCell(2, tcRowSpan, 1, 9, 2, 9)
      Call .TableCell(taCenterMiddle, tcAlign, 1, 9)
      .EndTable
      .TableBorder = tbdTemp
      .FontBold = fbTemp
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub


Private Sub CalTextHeight(ByVal textFormat As String, ByVal textCal As String, ByRef pCol() As Long, ByRef textHeight As Double)
    mvsp.CalcTable = VSP_CalTable(textFormat, mvsp.PageWidth - mvsp.MarginLeft - mvsp.MarginRight, pCol(), VSP_NEW_LINE) & textCal
    textHeight = textHeight + mvsp.TextHei
End Sub








