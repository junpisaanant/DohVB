VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSS643"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

Option Base 1
Implements ClsReport

Private Const MODULE_NAME = "clsRptEMSS643"
Private Const SCREEN_ID = "EMSS643"
Private Const TITLE_NAME = "สืบค้นใบเบิก-จ่ายอะไหล่ (พ.1-04), ใบเบิกของ (พ.20)"

Private Const C_ORIENTATION = orLandscape


Private Const C_HEAD_FILE_FORMAT As String = "<15|^60|>25" & VSP_NEW_LINE



'"ลำ ดับที่|ศูนย์เครื่องจักรกล (ผู้ซื้อ)|เลขที่ พ.1-04|วันที่ พ.1-04|เลขที่ พ.20|วันที่ พ.20|เลขที่ EA2|วันที่ EA2|ศูนย์เครื่องจักรกล (ผู้เบิก)|เลขที่ พ.1-22|วันที่ พ.1-22|เลขที่ พ.1-28/1|วันที่ พ.1-28/1|จำนวนเงิน;"
'Private Const COLUMN_FORMAT As String = "^375| ^850| ^725| ^700| ^700| ^700| ^725| ^700| ^850| ^700| ^700| ^825| ^700| ^650|;"
'Private Const DETAIL_FORMAT As String = "^375| <850| <725| ^700| <700| ^700| <725| ^700| <850| <700| >700| <825| ^700| >650|;"

Private Const COLUMN_FORMAT As String = "^379|^859|^732|^707|^707|^707|^732|^707|^859|^707|^707|^833|^707|^657|" & VSP_NEW_LINE
Private Const DETAIL_FORMAT As String = "^379|<859|<732|^707|<707|^707|<732|^707|<859|<707|>707|<833|^707|>657|" & VSP_NEW_LINE

Private Const CONST_COL_COUNT = 14
Private Const CONS_ORG_NAME = 0
Private Const CONS_F104_NO = 1
Private Const CONS_F104_DATE = 2
Private Const CONS_F20_NO = 3
Private Const CONS_F20_DATE = 4
Private Const CONS_EA2_NO = 5
Private Const CONS_EA2_DATE = 6
Private Const CONS_BUY_ORG_NAME = 7
Private Const CONS_F122_NO = 8
Private Const CONS_F122_DATE = 9
Private Const CONS_F128_1_NO = 10
Private Const CONS_F128_1_DATE = 11
Private Const CONS_AMOUNT = 12
Private Const CONS_ORG_CODE = 13


Private Const FROM_ORG_REQUEST = 0
Private Const TO_ORG_REQUEST = 1
Private Const FROM_ORG_BUY = 2
Private Const TO_ORG_BUY = 3


Private mCgrdArray As CgrdArray
Private mExcel As Object
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private mblnPrintHeader As Boolean
Private mblnNewPage As Boolean
Private lngTextHeight As Long
Private mOrgCode As String
Private mOrgName As String
Private mOrgCentral As String
Private mMakeCode As String
Private mMakeName As String
Private mPartCode As String
Private mPartName As String
Private flagLastRec As Boolean
Private lngStartCurrentX As Double
Private lngStartCurrentY As Double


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

Private Function clsReport_ExcelPrint(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mExcel Is Nothing Then Exit Function
   clsReport_ExcelPrint = ExcelPrint(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_ExcelPrint")
   Err.Raise gErrhandler.LastErrNo, "clsReport_ExcelPrint", gErrhandler.LastErrMsg
End Function

Public Function ExcelPrint(Errcode As Long) As Boolean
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

Private Function clsReport_Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function
Public Function Previews(Errcode As Long) As Boolean
On Error GoTo ErrHandle

   'Set mcgrdArray = New CgrdArray
   If Not Operate(Errcode) Then
      Previews = False
   Else
      Previews = True
   End If


   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Public Function Prints(Errcode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = Operate(Errcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function


Private Sub mVSP_EndPage()
On Error GoTo ErrHandle


      If flagLastRec = True Then
         mvsp.CancelPrintFile = False
      Else
         mvsp.CancelPrintFile = True
      End If
      
      Call printfooter

      mvsp.CancelPrintFile = False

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
   Dim strDate As String
   Dim pCol() As Long
   Dim strprint As String
   With mvsp

'      TextAlign = .TextAlign
      blnFBold = .FontBold
      intFSize = .FontSize
      tblBorder = .TableBorder

      If Not mblnNewPage Then Exit Sub


      If .CurrentPage > 1 Then  ' Check ให้ print ลง file เฉพาะหน้าแรก
         If .SaveFile Then
            If Not .CancelPrintFile Then .CancelPrintFile = True
         End If
      Else
         lngStartCurrentX = mvsp.currentX
         lngStartCurrentY = mvsp.currentY
      End If

      mvsp.currentX = lngStartCurrentX
      mvsp.currentY = lngStartCurrentY


      ' ======= Default Report Head  ================

      .TableBorder = tbNone
       ' ROW 1
      .FontName = G_SRH_FONTNAMETOP
      .FontSize = G_SRH_FONTSIZETOP
      .FontBold = G_SRH_FONTBOLDTOP
      .TextAlign = taCenterTop
      .Text = TITLE_NAME
      .FontName = G_SRH_FONTNAMEPAGEDATE
      .FontSize = G_SRH_FONTSIZEPAGEDATE
      .FontBold = G_SRH_FONTBOLDPAGEDATE
      .TextAlign = taRightTop
      .Text = "" & vbCrLf
'
'       ' ROW 2
      .FontName = G_SRH_FONTNAMETOP
      .FontSize = G_SRH_FONTSIZETOP
      .FontBold = G_SRH_FONTBOLDTOP
      .TextAlign = taCenterTop
      If gCurrBudgetType = "F" Then
         .Text = gBudgetType.NonGov_Desc
      ElseIf gCurrBudgetType = "B" Then
         .Text = gBudgetType.Gov_Desc
      End If
      .TextAlign = taRightTop
      .FontName = G_SRH_FONTNAMEPAGEDATE
      .FontSize = G_SRH_FONTSIZEPAGEDATE
      .FontBold = G_SRH_FONTBOLDPAGEDATE
      strDate = GetServerUserDate(True)
      .Text = "วันที่พิมพ์ : " & strDate & vbCrLf


      .FontBold = False

      Call print_condition

      Call PrintHeader


      .TableBorder = tblBorder
      .FontSize = intFSize
      .FontBold = blnFBold

      
      .CancelPrintFile = False

   End With
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mVSP_NewPage")
   Err.Raise gErrhandler.LastErrNo, "mVSP_NewPage", gErrhandler.LastErrMsg
End Sub


Private Sub PrintHeader()
On Error GoTo ErrHandle

Dim pCol() As Long
Dim tbdTemp As TableBorderSettings
Dim sTableHead As String

   If Not mblnPrintHeader Then Exit Sub

   tbdTemp = mvsp.TableBorder
   mvsp.TableBorder = tbAll
   mvsp.FontName = G_SRH_FONTNAMEHEADER
   mvsp.FontSize = G_SRH_FONTSIZEHEADER
   mvsp.FontBold = G_SRH_FONTBOLDHEADER
   
   sTableHead = "ลำ ดับที่|ศูนย์เครื่องจักรกล" & vbCrLf & "(ผู้ซื้อ)|เลขที่" & vbCrLf & "พ.1-04|วันที่" & vbCrLf & "พ.1-04|เลขที่" & vbCrLf & "พ.20|วันที่" & vbCrLf & "พ.20|เลขที่ EA2|วันที่ EA2|ศูนย์เครื่องจักรกล" & vbCrLf & "(ผู้เบิก)|เลขที่" & vbCrLf & "พ.1-22|วันที่" & vbCrLf & "พ.1-22|เลขที่" & vbCrLf & "พ.1-28/1|วันที่" & vbCrLf & "พ.1-28/1|จำนวนเงิน" & VSP_NEW_LINE
   Call mvsp.AddTable(COLUMN_FORMAT, "", sTableHead, pCol())

   mvsp.TableBorder = tbNone

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeader")
   Err.Raise gErrhandler.LastErrNo, "PrintHeader", gErrhandler.LastErrMsg
End Sub




Private Function Operate(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim strprint As String
Dim Row_Num As String
Dim pCol() As Long
Dim startY As Long

   Operate = False

   With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = G_SRH_MARGINTOP
      .MarginBottom = G_SRH_MARGINBOTTOM
      .MarginLeft = G_SRH_MARGINLEFT
      .MarginRight = G_SRH_MARGINRIGHT
      .newlineSymbol = VSP_NEW_LINE
      .TableSep = VSP_TABLE_SEP
      flagLastRec = False
      .StartDoc

      .FontName = G_SRH_FONTNAMEDETAIL
      .FontSize = G_SRH_FONTSIZEDETAIL
      .FontBold = G_SRH_FONTBOLDDETAIL


       startY = mvsp.currentY
       lngTextHeight = mvsp.currentY - startY   ' เก็บความสูงของ text
      .TableBorder = tbAll

      For i = 1 To mCgrdArray.ItemCount
         Row_Num = i
         strprint = Row_Num & "|" & _
                     mCgrdArray(i, CONS_ORG_NAME) & "|" & _
                     mCgrdArray(i, CONS_F104_NO) & "|" & _
                     mCgrdArray(i, CONS_F104_DATE) & "|" & _
                     mCgrdArray(i, CONS_F20_NO) & "|" & _
                     mCgrdArray(i, CONS_F20_DATE) & "|" & _
                     mCgrdArray(i, CONS_EA2_NO) & "|" & _
                     mCgrdArray(i, CONS_EA2_DATE) & "|" & _
                     mCgrdArray(i, CONS_BUY_ORG_NAME) & "|" & _
                     mCgrdArray(i, CONS_F122_NO) & "|" & _
                     mCgrdArray(i, CONS_F122_DATE) & "|" & _
                     mCgrdArray(i, CONS_F128_1_NO) & "|" & _
                     mCgrdArray(i, CONS_F128_1_DATE) & "|" & mCgrdArray(i, CONS_AMOUNT)
         
         Call mvsp.AddTable_MAdj(DETAIL_FORMAT, strprint, pCol(), "0|0|0.91|0|0|0|0|0|0|0|0|0|0|0")
         'Call mVSP.AddTable(DETAIL_FORMAT, "", strprint, pCol())

      Next i
      flagLastRec = True

      .EndDoc
      .TableBorder = tbNone

   End With

Call PrintOverlayPageNo(mvsp, , 0)
   Operate = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Operate")
   Err.Raise gErrhandler.LastErrNo, "Operate", gErrhandler.LastErrMsg
End Function


Private Sub printfooter()
On Error GoTo ErrHandle
Dim yy As String
Dim XX As String
Dim pCol() As Long
Dim strprint  As String
Dim mfontsize As Long

   mfontsize = mvsp.FontSize
   mvsp.FontName = G_SRH_FONTNAMEBOTTOM
   mvsp.FontSize = G_SRH_FONTSIZEBOTTOM
   mvsp.FontBold = G_SRH_FONTBOLDBOTTOM
   yy = mvsp.currentY
   XX = mvsp.currentX
   mvsp.currentX = mvsp.MarginLeft
   mvsp.currentY = mvsp.PageHeight - mvsp.MarginBottom + 50
'   mVSP.currentY = mVSP.PageHeight - (mVSP.MarginBottom + lngTextHeight)
   mvsp.DrawLine mvsp.MarginLeft, mvsp.currentY, mvsp.PageWidth - mvsp.MarginRight, mvsp.currentY
   mvsp.TextAlign = taLeftMiddle
   mvsp.Text = "รหัสรายงาน : " & SCREEN_ID
   mvsp.TextAlign = taCenterMiddle
   mvsp.Text = "กรมทางหลวง"
   mvsp.TextAlign = taRightMiddle
   mvsp.Text = "ผู้พิมพ์ : " & gUser.UserName & " (" & gUser.Org_Code & "-" & gUser.Org_SubCode & ")"
   mvsp.FontSize = mfontsize
   mvsp.currentX = XX
   mvsp.currentY = yy


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "printfooter")
   Err.Raise gErrhandler.LastErrNo, "printfooter", gErrhandler.LastErrMsg
End Sub

Private Sub print_condition()
On Error GoTo ErrHandle

Dim strprintcon As String
Dim pCol() As Long
Dim strformat As String
Dim orgCode(0 To 4) As String

   
   strformat = "<100|" & VSP_NEW_LINE
   strprintcon = "เงื่อนไข : "

   orgCode(FROM_ORG_REQUEST) = frmEMSS643.mskOrgCode(FROM_ORG_REQUEST).Text
   orgCode(TO_ORG_REQUEST) = frmEMSS643.mskOrgCode(TO_ORG_REQUEST).Text
   orgCode(FROM_ORG_BUY) = frmEMSS643.mskOrgCode(FROM_ORG_BUY).Text
   orgCode(TO_ORG_BUY) = frmEMSS643.mskOrgCode(TO_ORG_BUY).Text

   If orgCode(FROM_ORG_REQUEST) <> "" And orgCode(TO_ORG_REQUEST) <> "" Then
      strprintcon = strprintcon & "ศูนย์เครื่องจักรกล ผู้เบิก จาก " & _
                    frmEMSS643.mskOrgCode(FROM_ORG_REQUEST).Text & " : " & _
                    frmEMSS643.txtOrgName(FROM_ORG_REQUEST).Text & " ถึง " & _
                    frmEMSS643.mskOrgCode(TO_ORG_REQUEST).Text & " : " & _
                    frmEMSS643.txtOrgName(TO_ORG_REQUEST).Text & " ,"
   ElseIf orgCode(FROM_ORG_REQUEST) <> "" Then
      strprintcon = strprintcon & "ศูนย์เครื่องจักรกล ผู้เบิก " & _
              frmEMSS643.mskOrgCode(FROM_ORG_REQUEST).Text & " : " & _
              frmEMSS643.txtOrgName(FROM_ORG_REQUEST).Text & " ,"
   End If
   
   If frmEMSS643.mskDate(2).Text <> gConstMskDate And frmEMSS643.mskDate(3).Text <> gConstMskDate Then
      strprintcon = strprintcon & " วันที่ พ.1-04/EA2 จาก " & frmEMSS643.mskDate(2).Text & " ถึง " & frmEMSS643.mskDate(3).Text & ","
   ElseIf frmEMSS643.mskDate(2).Text <> gConstMskDate Then
      strprintcon = strprintcon & " วันที่ พ.1-04/EA2 " & frmEMSS643.mskDate(2).Text & ","
   End If
   
   If frmEMSS643.mskOrgCode(FROM_ORG_REQUEST).Text <> "" Then
      strprintcon = strprintcon & vbCrLf
   End If

   If orgCode(FROM_ORG_BUY) <> "" And orgCode(TO_ORG_BUY) <> "" Then
      strprintcon = strprintcon & "  ศูนย์เครื่องจักรกล ผู้ซื้อ จาก " & _
                    frmEMSS643.mskOrgCode(FROM_ORG_BUY).Text & " : " & _
                    frmEMSS643.txtOrgName(FROM_ORG_BUY).Text & " ถึง " & _
                    frmEMSS643.mskOrgCode(TO_ORG_BUY).Text & " : " & _
                    frmEMSS643.txtOrgName(TO_ORG_BUY).Text & " ,"
   ElseIf orgCode(FROM_ORG_BUY) <> "" Then
      strprintcon = strprintcon & " ศูนย์เครื่องจักรกล ผู้ซื้อ " & _
              frmEMSS643.mskOrgCode(FROM_ORG_BUY).Text & " : " & _
              frmEMSS643.txtOrgName(FROM_ORG_BUY).Text & " ,"
   End If
   
   If frmEMSS643.mskDate(0).Text <> gConstMskDate And frmEMSS643.mskDate(1).Text <> gConstMskDate Then
      strprintcon = strprintcon & " วันที่ พ.1-28/1 จาก " & frmEMSS643.mskDate(0).Text & " ถึง " & frmEMSS643.mskDate(1).Text & ","
   ElseIf frmEMSS643.mskDate(0).Text <> gConstMskDate Then
      strprintcon = strprintcon & " วันที่ พ.1-28/1 " & frmEMSS643.mskDate(0).Text & ","
   End If

   If frmEMSS643.txtF128_NO.Text <> "" Then
       strprintcon = strprintcon & " เลขที่ พ.1-28 : " & frmEMSS643.txtF128_NO.Text & " ,"
   End If

'   If frmEMSS643.mskDateFrom.Text <> gConstMskDate Then
'
'       strprintcon = strprintcon & " วันที่ พ.1-28 : " & frmEMSS643.mskDateFrom.Text & " , "
'   End If
'

   If Right$(strprintcon, 1) = "," Then strprintcon = Left$(strprintcon, Len(strprintcon) - 1)
   strprintcon = strprintcon & "|"
   Call mvsp.AddTable(strformat, "", strprintcon, pCol())

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "print_condition")
   Err.Raise gErrhandler.LastErrNo, "print_condition", gErrhandler.LastErrMsg
End Sub





