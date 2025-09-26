VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsJournalTracking"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsJournalTracking"
Private Const SCREEN_ID = "JournalTracking"
Private Const TITLE_NAME = "รายงานรายละเอียดการลงบัญชี"
Private Const C_ORIENTATION = orLandscape

Private Const CREDIT = "C"
Private Const DEBIT = "D"
Private HEAD_FORMAT As String
Private COLUMN_FORMAT  As String
Private DETAIL_FORMAT As String

Private mCArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private mblnBfooter As Boolean
Private sLAST_DATE As String
Private mCollection As Collection
Dim sTmp As String
Dim tmpArray As CgrdArray

Dim RowCount As Long
Dim tmpi As Long
Dim tmphead As String
Dim sOldType As String
Dim sOldDoc As String
Dim strTmpJourDesc As String
Dim strTmpJourNo As String
Dim bFirstDetail As Boolean
Dim strprint As String
Dim pcol() As Long

Private Enum COL
 C_JOURNAL_STEP = 0
   C_JOURNAL_DATE
   C_JOURNAL_NO
   C_JOURNAL_DESC
   C_ACC_CODE
   C_DR_AMT
   C_CR_AMT
   C_DOC_TYPE
   C_ACC_NAME
   C_TYPE
   C_CHECK_NEW_NO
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

Private Property Set clsReport_CGridArray(RHS As CgrdArray)
   
'   Set mcgrdArray = RHS
'   mcgrdArray.Init (CONST_COL_COUNT)
   
End Property


Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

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
   Set mCArray = New CgrdArray
   If Not Operate(errcode) Then
      Previews = False
   Else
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

Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim i As Long
   Dim cls As clsPipeData
   Dim pData(0 To COL.C_COUNT) As String
   Dim oldJournalNo As String
   Dim newJournalNo As String
   Dim newJournalDesc As String
   Dim oldJournalDesc As String
   Dim newJournalStep As String
   Dim oldJournalStep As String
   Dim newJournalDate As String
   Dim oldJournalDate As String
   Dim accName As String
   Dim refDocType As String
   Dim oldRefDocType As String
   GetData = False
   
  
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
      
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mParam("ORG_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", mParam("ORG_CENTER")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_ID", mParam("DOC_ID")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE", mParam("DOC_TYPE")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mParam("SERVICE_OPTION")) Then GoTo BEFORE_EXIT
 
  
   If mParam("APP_CODE") = "A1" Then
       If Not modUtil.CallService(gSaSc, "A1_SrhJournalTracking", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   ElseIf mParam("APP_CODE") = "A2" Then
       If Not modUtil.CallService(gSaSc, "A2_SrhJournalTracking", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   ElseIf mParam("APP_CODE") = "A3" Then
       If Not modUtil.CallService(gSaSc, "A3_SrhJournalTracking", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode)
   
   Call cls.SetValue(COL.C_JOURNAL_STEP, "JOURNAL_STEP")
   Call cls.SetValue(COL.C_JOURNAL_DATE, "JOURNAL_DATE")
   Call cls.SetValue(COL.C_JOURNAL_NO, "JOURNAL_NO")
   Call cls.SetValue(COL.C_JOURNAL_DESC, "JOURNAL_DESC")
   Call cls.SetValue(COL.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(COL.C_ACC_NAME, "ACC_NAME")
   Call cls.SetValue(COL.C_DR_AMT, "DR_AMT")
   Call cls.SetValue(COL.C_CR_AMT, "CR_AMT")
   Call cls.SetValue(COL.C_TYPE, "JR_FLAG")
   Call cls.SetValue(COL.C_DOC_TYPE, "REF_DOC_TYPE")
   


Call mCArray.init(COL.C_COUNT)
   For i = 0 To RowCount - 1
      newJournalNo = cls.GetValue(COL.C_JOURNAL_NO)
      newJournalDesc = cls.GetValue(COL.C_JOURNAL_DESC)
      newJournalStep = cls.GetValue(COL.C_JOURNAL_STEP)
      newJournalDate = ThaiDate(cls.GetValue(COL.C_JOURNAL_DATE))
      refDocType = cls.GetValue(COL.C_DOC_TYPE)
      accName = cls.GetValue(COL.C_ACC_NAME)
      pData(COL.C_CHECK_NEW_NO) = newJournalNo
      If i = 0 Then
         oldJournalNo = newJournalNo
         oldJournalDesc = newJournalDesc
      End If
      
      If newJournalNo <> oldJournalNo Then
            pData(COL.C_JOURNAL_STEP) = ""
            pData(COL.C_JOURNAL_DATE) = ""
            pData(COL.C_JOURNAL_NO) = ""
            pData(COL.C_JOURNAL_DESC) = oldJournalDesc
            pData(COL.C_ACC_CODE) = ""
            pData(COL.C_DOC_TYPE) = IIf(oldRefDocType = mParam("DOC_TYPE"), mParam("DOC_TYPE"), "")
            pData(COL.C_DR_AMT) = ""
            pData(COL.C_CR_AMT) = ""
            pData(COL.C_TYPE) = ""
            pData(COL.C_CHECK_NEW_NO) = ""
            mCArray.Add pData
      End If
      
         If (newJournalNo <> oldJournalNo) Or i = 0 Then
         pData(COL.C_JOURNAL_STEP) = newJournalStep
         pData(COL.C_JOURNAL_DATE) = newJournalDate
         pData(COL.C_JOURNAL_NO) = newJournalNo
         pData(COL.C_CHECK_NEW_NO) = newJournalNo
         Else
          pData(COL.C_JOURNAL_STEP) = ""
          pData(COL.C_JOURNAL_DATE) = ""
          pData(COL.C_JOURNAL_NO) = ""

         End If

         pData(COL.C_JOURNAL_DESC) = accName
         pData(COL.C_ACC_CODE) = cls.GetValue(COL.C_ACC_CODE)
         pData(COL.C_ACC_NAME) = accName
         pData(COL.C_DR_AMT) = Format_Money(cls.GetValue(COL.C_DR_AMT))
         pData(COL.C_CR_AMT) = Format_Money(cls.GetValue(COL.C_CR_AMT))
         pData(COL.C_TYPE) = cls.GetValue(COL.C_TYPE)
         pData(COL.C_DOC_TYPE) = refDocType

      
      Select Case pData(COL.C_TYPE)
         Case "D"
            pData(COL.C_TYPE) = DEBIT
         Case "C"
            pData(COL.C_TYPE) = CREDIT
      End Select
      
      If sOldType <> pData(COL.C_TYPE) Or sOldType = "" Then
         bFirstDetail = True
         sOldType = pData(COL.C_TYPE)
      Else
         bFirstDetail = False
      End If
      
      strTmpJourDesc = pData(COL.C_JOURNAL_DESC)
      pData(COL.C_JOURNAL_DESC) = Format_Cr_Dr(pData(COL.C_ACC_NAME), pData(COL.C_TYPE), bFirstDetail)
           
      mCArray.Add pData
                     
      oldJournalNo = newJournalNo
      oldJournalDesc = newJournalDesc
      oldJournalStep = newJournalStep
      oldJournalDate = newJournalDate
      oldRefDocType = refDocType
      
   Next i
   
      pData(COL.C_JOURNAL_STEP) = ""
      pData(COL.C_JOURNAL_DATE) = ""
      pData(COL.C_JOURNAL_NO) = ""
      pData(COL.C_JOURNAL_DESC) = oldJournalDesc
      pData(COL.C_ACC_CODE) = ""
      pData(COL.C_ACC_NAME) = ""
      pData(COL.C_DOC_TYPE) = IIf(oldRefDocType = mParam("DOC_TYPE"), mParam("DOC_TYPE"), "")
      pData(COL.C_DR_AMT) = ""
      pData(COL.C_CR_AMT) = ""
      pData(COL.C_TYPE) = ""
      
      mCArray.Add pData
   
   
   GetData = True


BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function




Private Sub mVSP_EndPage()
   Call PrintFooterGlobal(mvsp, SCREEN_ID)
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim blnFBold As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strTmp As String
   Dim strDate As String
   Dim pcol() As Long
   Dim strFormat As String
   
   With mvsp

   
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
      
      
      .TableBorder = tbNone
      
      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP
      .FontBold = G_FONTBOLDTOP


      Call .AddTable("^100|;", "", "รายงานรายละเอียดการลงบัญชี |;", pcol())

      .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = G_FONTBOLDHEADER
      Call .AddTable(">100|;", "", "วันที่พิมพ์ : " & GetServerUserDate(True) & "|;", pcol())
      .FreeLine
      
   End With
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mvsp_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mvsp_NewPage", gErrhandler.LastErrMsg
End Sub

Private Sub PrintHeader()
On Error GoTo ErrHandle


Dim pcol() As Long
Dim tbdTemp As TableBorderSettings
Dim strprint  As String
Dim sTableHead As String
Dim dblTmpCurY As Double
Dim i As Long
   If Not mblnPrintHeader Then Exit Sub
   
   
   mvsp.FontName = G_FONTNAMEHEADER
   mvsp.FontSize = G_FONTSIZEHEADER
   mvsp.FontBold = True
   
   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbAll

   COLUMN_FORMAT = "^40|^20|^30|^70|^15|^25|^25;"
   
   Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 7)
   dblTmpCurY = mvsp.currentY
   
   strprint = "ขั้นตอน|วันที่ลงบัญชี|เลขที่อ้างอิงการลงบัญชี|รายการ|รหัสบัญชี|เดบิต|เครดิต"
   Call mvsp.AddTable(COLUMN_FORMAT, "", strprint, pcol())
   
      Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 7)
   Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 1, dblTmpCurY, mvsp.currentY)
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub

Private Function Operate(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strprint As String
Dim dblTmpCurY As Double
Dim lastJournal As String

   Operate = False
      With mvsp

      HEAD_FORMAT = "^10|^10|^20|^20|^10|^10|^10;"

      DETAIL_FORMAT = "<40|^20|^30|<70|^15|>25|>25;"
      COLUMN_FORMAT = "^10|^10|^20|^20|^10|^10|^10;"
      .MarginTop = G_MARGINTOP
      .MarginBottom = G_MARGINBOTTOM
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      .Orientation = C_ORIENTATION
      Call GetData(errcode)
      
'/////////////////////////////////StartDoc//////////////////////////////////////

      .StartDoc (True)
      Call PrintHeader
      
      If Not mCArray.ItemCount > 0 Then
         .EndDoc
         GoTo BEFORE_EXIT
      End If

      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbNone

   dblTmpCurY = mvsp.currentY

    
      
        For i = 1 To mCArray.ItemCount
       strprint = "ขั้นตอน|วันที่ลงบัญชี|เลขที่อ้างอิงการลงบัญชี|รายการ|รหัสบัญชี|เดบิต|เครดิต"
       
       If lastJournal = "" Then
           Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 7)
       End If
    
            strprint = "" & mCArray(i, COL.C_JOURNAL_STEP) & "|" & _
                       mCArray(i, COL.C_JOURNAL_DATE) & "|" & mCArray(i, COL.C_JOURNAL_NO) & " | " & _
                       mCArray(i, COL.C_JOURNAL_DESC) & "|" & mCArray(i, COL.C_ACC_CODE) & " |" & _
                       mCArray(i, COL.C_DR_AMT) & "|" & mCArray(i, COL.C_CR_AMT) & ""
            
               Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol, "0|0|0|0.9|0|0|0")
    
       Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 1, dblTmpCurY, mvsp.currentY)
       Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 2, dblTmpCurY, mvsp.currentY)
       Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 3, dblTmpCurY, mvsp.currentY)
       Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 4, dblTmpCurY, mvsp.currentY)
       Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 5, dblTmpCurY, mvsp.currentY)
       Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 6, dblTmpCurY, mvsp.currentY)
       Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 7, dblTmpCurY, mvsp.currentY)
       Call DrawLineVerticalSpecial(mvsp, pcol, COLUMN_FORMAT, 8, dblTmpCurY, mvsp.currentY)
   
   lastJournal = mCArray(i, COL.C_CHECK_NEW_NO)
            
         Next i
      
         Call DrawLineHorizonSpecial(mvsp, pcol, COLUMN_FORMAT, 1, 7)
         
             .FontName = G_FONTNAMETOP
      .FontSize = G_FONTSIZETOP - 4
      .FontBold = G_FONTBOLDHEADER
         Call PrintOverlayPageNo(mvsp, , 750)
      .EndDoc
      
      
      End With
          
   Operate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function
















