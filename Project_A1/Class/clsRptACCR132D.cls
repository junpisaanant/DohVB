VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR132D"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR132D"
Private Const SCREEN_ID = "ACCR132"
Private Const TITLE_NAME = "รายงานรายละเอียดผลการใช้จ่ายเงินงบประมาณ (ตามวันที่บันทึกข้อมูลในระบบ)"
Private Const C_ORIENTATION = orLandscape

Private C_HEAD_FILE_FORMAT As String   '= "<100;"
Private COLUMN_FORMAT  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private COLUMN_FORMAT2  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private DETAIL_H_FORMAT As String '= "^!10|^!50|<!20|^!20;"
Private DETAIL_FORMAT As String '= "^!10|^!50|<!20|^!20;"
Private TOT_FORMAT As String

Private mCArray As CgrdArray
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

Dim Rowcount As Long
Dim tmpi As Long
Dim tmphead As String


Private Enum COL
   C_ORG_ID
   C_ORG_FULLCODE
   C_ORG_NAME
   C_DOC_ID
   C_DOC_DATE
   C_REQ_NO
   C_DOC_NO
   C_EXP_NAME
   C_RETURN_AMT
   C_TRANSFER_AMT
   C_ACC_CODE
   C_USE_AMT
   C_CREATE_USER
   C_CREATE_DATETIME
   C_COUNT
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

Private Function GetData(erlngSout As Long) As Boolean
On Error GoTo ErrHandle

   Dim pData() As String
   Dim lngSin As Long
   Dim lngSout As Long
   Dim i As Long
   Dim j As Long
   Dim cls As clsPipeData
   Dim Rowcount As Long
   
   GetData = False

   Set mCArray = New CgrdArray
   Call mCArray.init(COL.C_COUNT)
   Set cls = New clsPipeData
   lngSin = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT

   'Input Data
   If Not SASDAddVar(gSaSc, lngSin, "SERVICE_OPTION", "D") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CREATE_DATE_FR", mParam("CREATE_DATE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "CREATE_DATE_TO", mParam("CREATE_DATE_TO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "EXP_ID", mParam("EXP_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_CODE_FR", mParam("ORG_CODE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "ORG_CODE_TO", mParam("ORG_CODE_TO")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A1_RepACCR132", lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   

   'Check data
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   Rowcount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, COL.C_COUNT, lngSout)
   Call cls.SetValue(COL.C_ORG_ID, "ORG_ID")
   Call cls.SetValue(COL.C_ORG_FULLCODE, "ORG_FULLCODE")
   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_DOC_ID, "DOC_ID")
   Call cls.SetValue(COL.C_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.C_REQ_NO, "REQ_NO")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_EXP_NAME, "EXP_NAME")
   Call cls.SetValue(COL.C_RETURN_AMT, "RETURN_AMT")
   Call cls.SetValue(COL.C_TRANSFER_AMT, "TRANSFER_AMT")
   Call cls.SetValue(COL.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(COL.C_USE_AMT, "USE_AMT")
   Call cls.SetValue(COL.C_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(COL.C_CREATE_DATETIME, "CREATE_DATETIME")

   'Output
   For i = 0 To Rowcount - 1
      ReDim pData(COL.C_COUNT) As String
      ReDim pData(0 To COL.C_COUNT) As String
      pData(COL.C_ORG_ID) = cls.GetValue(COL.C_ORG_ID)
      pData(COL.C_ORG_FULLCODE) = cls.GetValue(COL.C_ORG_FULLCODE)
      pData(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
      pData(COL.C_DOC_ID) = cls.GetValue(COL.C_DOC_ID)
      pData(COL.C_DOC_DATE) = cls.GetValue(COL.C_DOC_DATE)
      pData(COL.C_REQ_NO) = cls.GetValue(COL.C_REQ_NO)
      pData(COL.C_DOC_NO) = cls.GetValue(COL.C_DOC_NO)
      pData(COL.C_EXP_NAME) = cls.GetValue(COL.C_EXP_NAME)
      pData(COL.C_RETURN_AMT) = cls.GetValue(COL.C_RETURN_AMT)
      pData(COL.C_TRANSFER_AMT) = cls.GetValue(COL.C_TRANSFER_AMT)
      pData(COL.C_ACC_CODE) = cls.GetValue(COL.C_ACC_CODE)
      pData(COL.C_USE_AMT) = cls.GetValue(COL.C_USE_AMT)
      pData(COL.C_CREATE_USER) = cls.GetValue(COL.C_CREATE_USER)
      pData(COL.C_CREATE_DATETIME) = cls.GetValue(COL.C_CREATE_DATETIME)
      mCArray.Add pData
   Next i

   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function

Private Sub PrintDetail()
On Error GoTo ErrHandle
   Dim i As Long
   Dim sPrint As String
   Dim pCol() As Long
   
   Dim sTmpOrg As String
   Dim sTmpDocID As String
   Dim sTmpExpName As String
   
   Dim dSumR As Double
   Dim dSumT As Double
   Dim dSumU As Double
   
   Dim sDocDate As String
   Dim sDocNo As String
   Dim sExpName As String
   Dim sReturnAmt As String
   Dim sTransferAmt As String
   Dim sCreateUser As String
   Dim sCreateDatetime As String
   
   Dim bPrintReqNo As Boolean

   
   C_HEAD_FILE_FORMAT = "^100|;"
   COLUMN_FORMAT = "!0|^8|^14|^20|^20|^0|^6|^10|^10|^!12;"
   COLUMN_FORMAT2 = "!0|^!8|^14|^20|^10|^10|^6|^10|^10|^!12;"
   
   DETAIL_H_FORMAT = "<100|;"
   DETAIL_FORMAT = "!0|^8|<14|<20|>10|>10|^6|>10|^10|^!12;"
   TOT_FORMAT = "^0|^0|^0|>42|>10|>10|^6|>10|^10|^12;"

   With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      
      .StartDoc (True)
      
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL - 1
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbAll
      
      
      sTmpOrg = ""
      sTmpDocID = ""
      dSumR = 0
      dSumT = 0
      dSumU = 0
      
      For i = 1 To mCArray.ItemCount
         If mCArray(i, COL.C_ORG_FULLCODE) <> sTmpOrg Then
            If sTmpOrg <> "" Then
               .TableBorder = tbAll
               Call .StartTable
               sPrint = "|||รวม " & FormatOrgCodeName(mCArray(i - 1, COL.C_ORG_FULLCODE), "") & mCArray(i - 1, COL.C_ORG_NAME) _
                                           & "|" & Format_Money(CStr(dSumR), , , , "-") _
                                           & "|" & Format_Money(CStr(dSumT), , , , "-") _
                                           & "|" _
                                           & "|" & Format_Money(CStr(dSumU), , , , "-") _
                                           & "||"
               Call .AddTable_MAdj(TOT_FORMAT, sPrint, pCol(), "")
               Call .TableCell(True, tcFontBold, 1, 1, 1, 7)
               Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 7)
               Call .EndTable
            End If
            
            .TableBorder = tbAll
            sPrint = FormatOrgCodeName(mCArray(i, COL.C_ORG_FULLCODE), mCArray(i, COL.C_ORG_NAME)) & "|"
            Call .AddTable(DETAIL_H_FORMAT, "", sPrint, pCol())

            dSumR = 0
            dSumT = 0
            dSumU = 0
         End If
         
         If mCArray(i, COL.C_DOC_ID) <> sTmpDocID Then
            sDocDate = ThaiDate(mCArray(i, COL.C_DOC_DATE))
            If Len(Trim$(mCArray(i, COL.C_REQ_NO))) <> 0 Then
               sDocNo = mCArray(i, COL.C_REQ_NO)
               bPrintReqNo = True
            Else
               sDocNo = mCArray(i, COL.C_DOC_NO)
            End If
            
            sExpName = mCArray(i, COL.C_EXP_NAME)
            sReturnAmt = Format_Money(mCArray(i, COL.C_RETURN_AMT), , , , "-")
            sTransferAmt = Format_Money(mCArray(i, COL.C_TRANSFER_AMT), , , , "-")
            sCreateUser = mCArray(i, COL.C_CREATE_USER)
            sCreateDatetime = ThaiDate(mCArray(i, COL.C_CREATE_DATETIME))
            
            dSumR = dSumR + val(mCArray(i, COL.C_RETURN_AMT))
            dSumT = dSumT + val(mCArray(i, COL.C_TRANSFER_AMT))
            
            Call DrawLineHorizonSpecial(mvsp, pCol(), DETAIL_FORMAT, 1, 10)
         Else
            sDocDate = ""
            If bPrintReqNo Then
               sDocNo = mCArray(i, COL.C_DOC_NO)
               bPrintReqNo = False
            Else
               sDocNo = ""
            End If
            sCreateUser = ""
            sCreateDatetime = ""
                        
            If mCArray(i, COL.C_EXP_NAME) <> sTmpExpName Then
               sExpName = mCArray(i, COL.C_EXP_NAME)
               sReturnAmt = Format_Money(mCArray(i, COL.C_RETURN_AMT), , , , "-")
               sTransferAmt = Format_Money(mCArray(i, COL.C_TRANSFER_AMT), , , , "-")
               
               Call DrawLineHorizonSpecial(mvsp, pCol(), DETAIL_FORMAT, 4, 8)
            Else
               sExpName = ""
               sReturnAmt = ""
               sTransferAmt = ""
               
               Call DrawLineHorizonSpecial(mvsp, pCol(), DETAIL_FORMAT, 7, 8)
            End If
         End If
         
         dSumU = dSumU + val(mCArray(i, COL.C_USE_AMT))
         
         .TableBorder = tbColumns
         sPrint = "|" & sDocDate & "|" & sDocNo & "|" & sExpName & "|" & sReturnAmt & "|" & sTransferAmt _
                     & "|" & mCArray(i, COL.C_ACC_CODE) _
                     & "|" & Format_Money(mCArray(i, COL.C_USE_AMT), , , , "-") _
                     & "|" & sCreateUser _
                     & "|" & sCreateDatetime
         Call .AddTable(DETAIL_FORMAT, "", sPrint, pCol())
         
         sTmpOrg = mCArray(i, COL.C_ORG_FULLCODE)
         sTmpDocID = mCArray(i, COL.C_DOC_ID)
         sTmpExpName = mCArray(i, COL.C_EXP_NAME)
         
         If mCArray(i + 1, COL.C_DOC_ID) <> sTmpDocID Or i = mCArray.ItemCount Then
            If bPrintReqNo Then
               sDocNo = mCArray(i, COL.C_DOC_NO)
               bPrintReqNo = False

               .TableBorder = tbColumns
               sPrint = "||" & sDocNo & "|||||||"
               Call .AddTable(DETAIL_FORMAT, "", sPrint, pCol())
            End If
         End If
      Next i

      If sTmpOrg <> "" Then
         .TableBorder = tbAll
         Call .StartTable
         sPrint = "|||รวม " & FormatOrgCodeName(mCArray(i - 1, COL.C_ORG_FULLCODE), "") & mCArray(i - 1, COL.C_ORG_NAME) _
                                     & "|" & Format_Money(CStr(dSumR), , , , "-") _
                                     & "|" & Format_Money(CStr(dSumT), , , , "-") _
                                     & "|" _
                                     & "|" & Format_Money(CStr(dSumU), , , , "-") _
                                     & "||"
         Call .AddTable_MAdj(TOT_FORMAT, sPrint, pCol(), "")
         Call .TableCell(True, tcFontBold, 1, 1, 1, 10)
         Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 10)
         Call .EndTable
      End If
      
      .EndDoc
      
      Call PrintOverlayPageNo(mvsp)
   
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Sub mvsp_EndPage()
   Dim pCol() As Long
   
   Call DrawLineHorizonSpecial(mvsp, pCol(), DETAIL_FORMAT, 1, 10)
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
   
   With mvsp
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP + 4
      .FontBold = G_FONTBOLDTOP

      strFormat = "ประจำปีงบประมาณ " & mParam("BUDGET_YEAR")
      Call PrintHeaderGlobal(mvsp, TITLE_NAME, strFormat, "")

      .FontBold = G_FONTBOLDHEADER
      .FontSize = G_FONTSIZETOP - 4
      strTmp = "เงื่อนไข :  วันที่บันทึกข้อมูลในระบบ " & ThaiDate(mParam("CREATE_DATE_FR")) & "  ถึง " & ThaiDate(mParam("CREATE_DATE_TO"))
      If mParam("ORG_CODE_FR") <> "" Then strTmp = strTmp & ", รหัสหน่วยงานจาก " & Format_Org(mParam("ORG_CODE_FR")) & " ถึง " & Format_Org(mParam("ORG_CODE_TO"))
      strTmp = strTmp & ", รูปแบบ แสดงข้อมูลแบบละเอียด"
      strTmp = strTmp & "|;"
      
      Call .AddTable("<100|;", "", strTmp, pCol())
      
      .FontBold = G_FONTBOLDTOP
      Call PrintHeader
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
      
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
   Dim strPrint  As String
   Dim sTableHead As String
   Dim fb As Long

   If Not mblnPrintHeader Then Exit Sub
   
   With mvsp
      .FontName = G_FONTNAMEHEADER
      .FontSize = G_FONTSIZEHEADER - 1
      .FontBold = True
      
      tbdTemp = .TableBorder
      .TableBorder = tbColumns
      
      fb = .FontBold
      .FontBold = False
      
      Call DrawLineHorizonSpecial(mvsp, pCol(), COLUMN_FORMAT, 1, 10)
      strPrint = "|วันที่ใบสำคัญ|เลขที่ใบสำคัญ|รายการค่าใช้จ่าย|จำนวนเงิน||รหัสบัญชี|จำนวนเงิน|ผู้บันทึกข้อมูล|วันเวลาที่บันทึก"
      Call .AddTable(COLUMN_FORMAT, "", strPrint, pCol())
      
      Call DrawLineHorizonSpecial(mvsp, pCol(), COLUMN_FORMAT2, 5, 6)
      strPrint = "||||โอนกลับ|ถัวจ่าย|เงินทุนฯ|เบิกจ่ายจริง||ข้อมูลในระบบ"
      Call .AddTable(COLUMN_FORMAT2, "", strPrint, pCol())
      Call DrawLineHorizonSpecial(mvsp, pCol(), COLUMN_FORMAT, 1, 10)
      
      .FontBold = fb
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub
