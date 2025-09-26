VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSS144"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport

Private Const MODULE_NAME = "clsRptEMSS144"
Private Const SCREEN_ID = "EMSS144"
Private Const TITLE_NAME = "รายงานคณะกรรมการตรวจสอบพัสดุคงคลัง"
Private Const TITLE_NAME2 = "ประจำปีงบประมาณ"

Private Const C_ORIENTATION = orPortrait
Private Const C_HEAD_FILE_FORMAT As String = "<15|^60|>25;"
'Private Const COLUMN_FORMAT  As String = "^2|^5|^5|^5|^5|^3|^6|^6|^6;"
Private Const DETAIL_FORMAT  As String = "<10|<30|<30|<30;"

Private Const CONST_COL_COUNT = 30

Private Enum COL
   Audit_Comm_ID = 0
   Org_ID
   Year_Budget
   Comm1_Card_ID
   Title_Name_1
   First_Name_1
   Last_Name_1
   Full_Name_1
   Pos_Code_1
   Pos_Name_1
   Comm2_Card_ID
   TITLE_NAME_2
   First_Name_2
   Last_Name_2
   Full_Name_2
   Pos_Code_2
   Pos_Name_2
   Comm3_Card_ID
   Title_Name_3
   First_Name_3
   Last_Name_3
   Full_Name_3
   Pos_Code_3
   Pos_Name_3
   Remark
   Status
   Create_User
   Create_Date
   Update_User
   Update_Date
End Enum

Private mCgrdArray As CgrdArray
Private mExcel As Object
Private WithEvents mVSP As SVSP
Attribute mVSP.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private lngTextHeight As Long
Private BudgetYear As String
Private mskOrgid_from As String
Private txtOrgName_From As String
Private mskOrgid_To As String
Private txtOrgName_To As String
Private mskNum_id As String
Dim flaglastrec As Boolean

Private mOverlayY As Double
Private strDate As String



Private Function Operate(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strprint As String
Dim Row_Num As String
Dim pCol() As Long
Dim StartY As Long
Dim sStatus As String

   Operate = False
   
   With mVSP
      .Orientation = C_ORIENTATION
      .MarginTop = G_SRH_MARGINTOP
      .MarginBottom = G_SRH_MARGINBOTTOM
      .MarginLeft = G_SRH_MARGINLEFT
      .MarginRight = G_SRH_MARGINRIGHT
      flaglastrec = False
      .StartDoc
      
      .FontName = G_SRH_FONTNAMEDETAIL
      .FontSize = G_SRH_FONTSIZEDETAIL
      .FontBold = G_SRH_FONTBOLDDETAIL
      
       StartY = mVSP.currentY
       lngTextHeight = mVSP.currentY - StartY   ' เก็บความสูงของ text
      .TableBorder = tbNone
      
      For i = 0 To 1
         strprint = "|||"
         Call mVSP.AddTable(DETAIL_FORMAT, "", strprint, pCol())
      Next i
      
      If mCgrdArray.ItemCount > 0 Then
      
         strprint = "|" & "1.   " & mCgrdArray(1, COL.Full_Name_1) & "|" & _
               "ตำแหน่ง   " & mCgrdArray(1, COL.Pos_Name_1) & "|" & _
               "ประธานกรรมการ"

         Call mVSP.AddTable(DETAIL_FORMAT, "", strprint, pCol())
      
      
         strprint = "|" & "2.   " & mCgrdArray(1, COL.Full_Name_2) & "|" & _
               "ตำแหน่ง   " & mCgrdArray(1, COL.Pos_Name_2) & "|" & _
               "กรรมการ"

         Call mVSP.AddTable(DETAIL_FORMAT, "", strprint, pCol())
      
      
         strprint = "|" & "3.   " & mCgrdArray(1, COL.Full_Name_3) & "|" & _
               "ตำแหน่ง   " & mCgrdArray(1, COL.Pos_Name_3) & "|" & _
               "กรรมการ"

         Call mVSP.AddTable(DETAIL_FORMAT, "", strprint, pCol())
      
      End If

      flaglastrec = True

      .EndDoc
      .TableBorder = tbNone
   
   End With

   Call modUtil.PrintOverlayPageNo(mVSP, , mOverlayY)

   Operate = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function

Private Sub PrintFooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim pCol() As Long
Dim strprint  As String
Dim mfontsize As Long
   
   mfontsize = mVSP.FontSize
   mVSP.FontName = G_SRH_FONTNAMEBOTTOM
   mVSP.FontSize = G_SRH_FONTSIZEBOTTOM
   mVSP.FontBold = G_SRH_FONTBOLDBOTTOM
   yy = mVSP.currentY
   XX = mVSP.currentX
   mVSP.currentX = mVSP.MarginLeft
   mVSP.currentY = mVSP.PageHeight - mVSP.MarginBottom + 50
'   mVSP.currentY = mVSP.PageHeight - (mVSP.MarginBottom + lngTextHeight)
   mVSP.DrawLine mVSP.MarginLeft, mVSP.currentY, mVSP.PageWidth - mVSP.MarginRight, mVSP.currentY
   mVSP.TextAlign = taLeftMiddle
   mVSP.Text = "รหัสรายงาน : " & SCREEN_ID
   mVSP.TextAlign = taCenterMiddle
   mVSP.Text = "กรมทางหลวง"
   mVSP.TextAlign = taRightMiddle
   mVSP.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
   mVSP.FontSize = mfontsize
   mVSP.currentX = XX
   mVSP.currentY = yy
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Initialize()
On Error GoTo ErrHandle
   
   mblnPrintHeader = True
   mblnNewPage = True
    
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Class_Initialize")
    Err.Raise gErrhandler.LastErrNo, "Class_Initialize", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Terminate()
On Error GoTo ErrHandle
   Call ClearParam
   Set mCgrdArray = Nothing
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
On Error GoTo ErrHandle
   Set mCgrdArray = RHS
   mCgrdArray.init (CONST_COL_COUNT)
   
   Exit Property
ErrHandle:
    Call gErrhandler.LogError("MODULE_NAME", "clsReport_CGridArray")
    Err.Raise gErrhandler.LastErrNo, "clsReport_CGridArray", gErrhandler.LastErrMsg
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

Private Function clsReport_ExcelPrint(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(ErrCode As Long) As Boolean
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
   Set mVSP = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Previews = Previews(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   If mVSP Is Nothing Then Exit Function
   clsReport_Prints = Prints(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(ErrCode As Long) As Boolean
On Error GoTo ErrHandle

   'Set mcgrdArray = New CgrdArray
   If Not Operate(ErrCode) Then
      Previews = False
   Else
      Previews = True
   End If
   
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(ErrCode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(ErrCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function


Private Sub mVSP_EndPage()
On Error GoTo ErrHandle
     
      If mVSP.SaveFile Then
        If Not mVSP.CancelPrintFile Then mVSP.CancelPrintFile = True
      End If
      
      If flaglastrec = True Then mVSP.CancelPrintFile = False
      
      Call PrintFooter
      
      If mVSP.SaveFile Then
         If mVSP.CancelPrintFile Then mVSP.CancelPrintFile = False
      End If
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_EndPage")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mVSP_NewPage()
On Error GoTo ErrHandle
   Dim TextAlign As TextAlignSettings
   Dim blnFBold As Boolean
   Dim blnFItalic As Boolean
   Dim blnFUnderLine As Boolean
   Dim intFSize As Integer
   Dim tblBorder As TableBorderSettings
   Dim strSortItem As String
   Dim strReportCode As String
   Dim strReportName As String
   Dim pCol() As Long
   Dim strprint As String
   With mVSP
   
'      TextAlign = .TextAlign
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder
   
      If Not mblnNewPage Then Exit Sub
      
      If Trim$(strDate) = Empty Then
         strDate = ModMain.GetServerUserDate(True)
      End If
      
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If Not .CancelPrintFile Then .CancelPrintFile = True
         End If
      End If
      
      
      ' ======= Default Report Head  ================
      mOverlayY = .currentY
      
      Call modUtil.PrintHeaderGlobal(mVSP, TITLE_NAME, TITLE_NAME2 & " " & mCgrdArray(1, COL.Year_Budget), strDate, , True)
      
      .TableBorder = tbNone
      
      .TextAlign = taRightTop
      .FontName = G_SRH_FONTNAMEPAGEDATE
      
      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold
  
      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If .CancelPrintFile Then .CancelPrintFile = False
         End If
      End If

   End With
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub
