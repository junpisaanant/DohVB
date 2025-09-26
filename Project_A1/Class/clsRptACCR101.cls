VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptACCR101"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptACCR101"
Private Const SCREEN_ID = "ACCR101"
Private Const TITLE_NAME = "รายงานสรุปเอกสารโอนขายบิล"
Private Const C_ORIENTATION = orPortrait

Private C_HEAD_FILE_FORMAT As String   '= "<100;"
Private COLUMN_FORMAT  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
Private COLUMN_FORMAT2  As String  '= "^4|^7|^8|^8|^12|^26|^26|^9;"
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
   ORG_ID
   ORG_FULLCODE
   Org_Name
   send_doc_no
   send_doc_date
   PERSONAL_AMT
   OPERATE_AMT
   TOTAL_AMT
   SEND_NO
   ORDER_NO
   ORG_DESCRIPTION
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
Dim cls As clsPipeData
Dim Rowcount As Long

GetData = False

   Set mCArray = New CgrdArray
   Call mCArray.init(COL.count)
   Set cls = New clsPipeData
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'Input Data
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mParam("BUDGET_YEAR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_NO", mParam("SEND_NO")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", mParam("ORG_CODE_FR")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", mParam("ORG_CODE_TO")) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A1_RepACCR101", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, COL.count, rcode)
   Call cls.SetValue(COL.ORG_ID, "ORG_ID")
   Call cls.SetValue(COL.ORG_FULLCODE, "ORG_FULLCODE")
   Call cls.SetValue(COL.Org_Name, "ORG_NAME")
   Call cls.SetValue(COL.send_doc_no, "SEND_DOC_NO")
   Call cls.SetValue(COL.send_doc_date, "SEND_DOC_DATE")
   Call cls.SetValue(COL.PERSONAL_AMT, "PERSONAL_AMT")
   Call cls.SetValue(COL.OPERATE_AMT, "OPERATE_AMT")
   Call cls.SetValue(COL.TOTAL_AMT, "TOTAL_AMT")
   Call cls.SetValue(COL.SEND_NO, "SEND_NO")
   Call cls.SetValue(COL.ORDER_NO, "ORDER_NO")

'    'Output
   For i = 0 To Rowcount - 1
      ReDim pData(COL.count) As String
      ReDim pData(0 To COL.count) As String
      pData(COL.ORG_ID) = cls.GetValue(COL.ORG_ID)
      pData(COL.ORG_FULLCODE) = cls.GetValue(COL.ORG_FULLCODE)
      pData(COL.Org_Name) = cls.GetValue(COL.Org_Name)
      pData(COL.send_doc_no) = cls.GetValue(COL.send_doc_no)
      pData(COL.send_doc_date) = cls.GetValue(COL.send_doc_date)
      pData(COL.PERSONAL_AMT) = cls.GetValue(COL.PERSONAL_AMT)
      pData(COL.OPERATE_AMT) = cls.GetValue(COL.OPERATE_AMT)
      pData(COL.TOTAL_AMT) = cls.GetValue(COL.TOTAL_AMT)
      pData(COL.SEND_NO) = cls.GetValue(COL.SEND_NO)
      pData(COL.ORDER_NO) = cls.GetValue(COL.ORDER_NO)
      pData(COL.ORG_DESCRIPTION) = Format_Org(pData(COL.ORG_FULLCODE)) & " " & pData(COL.Org_Name)
      mCArray.Add pData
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
Dim strPrint As String
Dim pCol() As Long
Dim tmpDate As String
Dim strDate As String
Dim oldReqname As String
Dim count As Long
Dim tmpTotal As String
Dim tmpCash As String
Dim tmpBank As String
Dim tmpDebt As String
Dim tmpVoucher As String
Dim Psum As Double
Dim Osum As Double
Dim Tsum As Double
Dim sOrderNo As String
   
   C_HEAD_FILE_FORMAT = "^100|;"
   COLUMN_FORMAT = "^8|^24|^6|^11|^11|^12|^12|^16;"
   COLUMN_FORMAT2 = "^8|<24|^6|<11|^11|>12|>12|>16;"
   DETAIL_FORMAT = "^8|<24|^6|^11|^11|>12|>12|>16;"
   TOT_FORMAT = "^0|^0|^0|^0|>60|>12|>12|>16;"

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
         count = 1

         For i = 1 To mCArray.ItemCount
            sOrderNo = mCArray(i, COL.ORDER_NO)
            If sOrderNo = "1" Then
                  strPrint = FormatOrgCodeName(mCArray(i, COL.ORG_FULLCODE), "") & "|" & _
                           mCArray(i, COL.Org_Name) & "|" & _
                           mCArray(i, COL.SEND_NO) & "|" & _
                           mCArray(i, COL.send_doc_no) & "|" & _
                           ThaiDate(mCArray(i, COL.send_doc_date)) & "|" & _
                           Format_Money(mCArray(i, COL.PERSONAL_AMT)) & "|" & _
                           Format_Money(mCArray(i, COL.OPERATE_AMT)) & "|" & _
                           Format_Money(mCArray(i, COL.TOTAL_AMT)) & ";"
                                    
                Psum = Psum + mCArray(i, COL.PERSONAL_AMT)
                Osum = Osum + mCArray(i, COL.OPERATE_AMT)
                Tsum = Tsum + mCArray(i, COL.TOTAL_AMT)
                Call .AddTable_MAdj(DETAIL_FORMAT, strPrint, pCol(), "0|0.9|0|0|0|0|0|0")
                
           Else
                Call .StartTable
                strPrint = "||||รวม " & FormatOrgCodeName(mCArray(i, COL.ORG_FULLCODE), "") & mCArray(i, COL.Org_Name) & "|" & Format_Money(mCArray(i, COL.PERSONAL_AMT)) & "|" & Format_Money(mCArray(i, COL.OPERATE_AMT)) & "|" & Format_Money(mCArray(i, COL.TOTAL_AMT)) & ";"
                Call .AddTable_MAdj(TOT_FORMAT, strPrint, pCol(), "")
                Call .TableCell(True, tcFontBold, 1, 1, 1, 8)
                Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 8)
                Call .EndTable
           End If
                                    
         Next i
         
         Call .StartTable
         strPrint = "||||รวมทั้งสิ้น|" & Format_Money(CStr(Psum)) & "|" & Format_Money(CStr(Osum)) & "|" & Format_Money(CStr(Tsum)) & ";"
         Call .AddTable_MAdj(TOT_FORMAT, strPrint, pCol(), "")
'         Call .TableCell(5, tcColSpan, 1, 1, 1, 5)
'         Call .TableCell(taRightMiddle, tcAlign, 1, 1, 1, 8)
         Call .TableCell(True, tcFontBold, 1, 1, 1, 8)
         Call .TableCell(RGB(224, 224, 224), tcBackColor, 1, 1, 1, 8)
         Call .EndTable
      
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

      strFormat = "ปีงบประมาณ " & mParam("BUDGET_YEAR")
      If mParam("SEND_NO") <> "" Then
        strFormat = strFormat & " ครั้งที่ " & mParam("SEND_NO")
      End If
      Call PrintHeaderGlobal(mvsp, "รายงานสรุปเอกสารโอนขายบิล", strFormat, "")

      .FontBold = G_FONTBOLDHEADER
      .FontSize = G_FONTSIZETOP - 4
      strTmp = "เงื่อนไข :  ปีงบประมาณ " & mParam("BUDGET_YEAR")
      If mParam("SEND_NO") <> "" Then strTmp = strTmp & ", ครั้งที่ " & mParam("Send_NO")
      If mParam("ORG_CODE_FR") <> "" Then strTmp = strTmp & ", รหัสหน่วยงานจาก " & Format_Org(mParam("ORG_CODE_FR")) & " ถึง " & Format_Org(mParam("ORG_CODE_TO"))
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
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER - 1
   mvsp.FontBold = True
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbAll
   
   fb = mvsp.FontBold
   mvsp.FontBold = False
   
   strPrint = "รหัส" & vbCrLf & "หน่วยงาน|หน่วยงาน|ครั้งที่|เลขที่" & vbCrLf & "GFMIS|วันที่บันทึก" & vbCrLf & "เงินโอน GFMIS|งบบุคลากร|งบดำเนินงาน|รวม"
   Call mvsp.AddTable(COLUMN_FORMAT, "", strPrint, pCol())
   
   mvsp.FontBold = fb
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub
