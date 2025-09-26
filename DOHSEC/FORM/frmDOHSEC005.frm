VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Begin VB.Form frmDOHSEC005 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00D5F8FB&
   BorderStyle     =   0  'None
   Caption         =   "จัดการ version เครื่องลูกข่าย"
   ClientHeight    =   8175
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11865
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   8175
   ScaleWidth      =   11865
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin SmartUI.SUIFrame fraSearch 
      Height          =   930
      Left            =   405
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   180
      Width           =   11040
      _ExtentX        =   19473
      _ExtentY        =   1640
      enabled         =   -1  'True
      borderstyle     =   1
      caption         =   ""
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captioncolor    =   0
      bordercolor1    =   4210752
      bordercolor2    =   8421504
      bordercolor3    =   14737632
      backcolor       =   16777215
      backstyle       =   1
      Begin DOHSEC.usrLookupApp2 usrAppCode 
         Height          =   375
         Left            =   240
         TabIndex        =   0
         Top             =   360
         Width           =   2595
         _extentx        =   4577
         _extenty        =   661
         clr_bk          =   16777215
         caption         =   "รหัสระบบงาน :"
      End
      Begin DOHSEC.usrLookupOrg2 usrOrgCode 
         Height          =   375
         Left            =   3000
         TabIndex        =   1
         Top             =   360
         Width           =   2100
         _extentx        =   3704
         _extenty        =   661
         clr_bk          =   16777215
         caption         =   "รหัสหน่วยงาน :"
      End
      Begin VB.CommandButton cmdSearch 
         Appearance      =   0  'Flat
         Caption         =   "ค้นหา"
         Height          =   360
         Left            =   9720
         MaskColor       =   &H80000012&
         TabIndex        =   2
         Top             =   315
         WhatsThisHelpID =   2
         Width           =   1170
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3630
      Left            =   405
      TabIndex        =   3
      Top             =   1230
      Width           =   11040
      _ExtentX        =   19473
      _ExtentY        =   6403
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      ContScroll      =   -1  'True
      BorderStyle     =   3
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmDOHSEC005.frx":0000
      Column(2)       =   "frmDOHSEC005.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmDOHSEC005.frx":016C
      FormatStyle(2)  =   "frmDOHSEC005.frx":0228
      FormatStyle(3)  =   "frmDOHSEC005.frx":0384
      FormatStyle(4)  =   "frmDOHSEC005.frx":0434
      FormatStyle(5)  =   "frmDOHSEC005.frx":04E8
      FormatStyle(6)  =   "frmDOHSEC005.frx":05C0
      ImageCount      =   0
      PrinterProperties=   "frmDOHSEC005.frx":0678
   End
   Begin SmartUI.SUIFrame SUIFrame1 
      Height          =   2610
      Left            =   405
      TabIndex        =   21
      TabStop         =   0   'False
      Top             =   4980
      Width           =   11025
      _ExtentX        =   19447
      _ExtentY        =   4604
      enabled         =   -1  'True
      borderstyle     =   1
      caption         =   "รายละเอียด"
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captioncolor    =   0
      bordercolor1    =   4210752
      bordercolor2    =   8421504
      bordercolor3    =   14737632
      backcolor       =   16777215
      backstyle       =   1
      Begin SmartUI.SUITextCtrl txtDetail 
         Height          =   345
         Index           =   0
         Left            =   480
         TabIndex        =   4
         Top             =   300
         Width           =   3495
         _ExtentX        =   6165
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "50"
         inputstyle      =   "7"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1300"
         caption         =   "MAC Address : "
         captioncolor    =   -2147483640
         backcolor       =   -2147483633
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtDetail 
         Height          =   345
         Index           =   3
         Left            =   480
         TabIndex        =   9
         Top             =   1335
         Width           =   3495
         _ExtentX        =   6165
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "0"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1300"
         caption         =   "Version : "
         captioncolor    =   -2147483640
         backcolor       =   -2147483633
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtDetail 
         Height          =   345
         Index           =   4
         Left            =   480
         TabIndex        =   10
         Top             =   1680
         Width           =   3495
         _ExtentX        =   6165
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "0"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1300"
         caption         =   "วันที่แก้ไข : "
         captioncolor    =   -2147483640
         backcolor       =   -2147483633
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   2
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtDetail 
         Height          =   345
         Index           =   5
         Left            =   480
         TabIndex        =   11
         Top             =   2025
         Width           =   8415
         _ExtentX        =   14843
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "0"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1300"
         caption         =   "หมายเหตุ : "
         captioncolor    =   -2147483640
         backcolor       =   -2147483633
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin DOHSEC.usrLookupApp2 usrAppEdit 
         Height          =   375
         Left            =   480
         TabIndex        =   6
         Top             =   645
         Visible         =   0   'False
         Width           =   2595
         _extentx        =   4577
         _extenty        =   661
         clr_bk          =   16777215
         clr_cap         =   16711680
         caption         =   "รหัสระบบงาน : "
      End
      Begin SmartUI.SUITextCtrl txtDetail 
         Height          =   345
         Index           =   1
         Left            =   480
         TabIndex        =   5
         Top             =   645
         Width           =   2595
         _ExtentX        =   4577
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "250"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1300"
         caption         =   "รหัสระบบงาน : "
         captioncolor    =   -2147483640
         backcolor       =   16777215
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtDetail 
         Height          =   345
         Index           =   2
         Left            =   480
         TabIndex        =   7
         Top             =   990
         Width           =   2100
         _ExtentX        =   3704
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "250"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1300"
         caption         =   "รหัสหน่วยงาน : "
         captioncolor    =   16711680
         backcolor       =   -2147483633
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin DOHSEC.usrLookupOrg2 usrOrgEdit 
         Height          =   375
         Left            =   480
         TabIndex        =   8
         Top             =   990
         Visible         =   0   'False
         Width           =   2100
         _extentx        =   3704
         _extenty        =   661
         clr_bk          =   16777215
         clr_cap         =   16711680
         caption         =   "รหัสหน่วยงาน : "
      End
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   390
      Left            =   405
      TabIndex        =   22
      Top             =   7665
      Width           =   11070
      Begin DOHSEC.usrLookupOrg2 usrOrgLog 
         Height          =   375
         Left            =   5280
         TabIndex        =   16
         Top             =   0
         Width           =   2100
         _extentx        =   3704
         _extenty        =   661
         clr_bk          =   16777215
         clr_cap         =   16711680
         caption         =   "รหัสหน่วยงาน :"
         enabled         =   0   'False
      End
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         Caption         =   "ลบ"
         Enabled         =   0   'False
         Height          =   360
         Index           =   2
         Left            =   2580
         MaskColor       =   &H80000012&
         TabIndex        =   14
         Tag             =   "0"
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         Caption         =   "แก้ไข"
         Enabled         =   0   'False
         Height          =   360
         Index           =   1
         Left            =   1290
         MaskColor       =   &H80000012&
         TabIndex        =   13
         Tag             =   "0"
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         Caption         =   "เพิ่ม"
         Enabled         =   0   'False
         Height          =   360
         Index           =   0
         Left            =   0
         MaskColor       =   &H80000012&
         TabIndex        =   12
         Tag             =   "0"
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         Caption         =   "หน้าหลัก"
         Height          =   360
         HelpContextID   =   1
         Index           =   3
         Left            =   9840
         MaskColor       =   &H80000012&
         TabIndex        =   19
         Top             =   30
         WhatsThisHelpID =   1
         Width           =   1170
      End
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         Caption         =   "เพิ่มจาก Log"
         Enabled         =   0   'False
         Height          =   360
         Index           =   4
         Left            =   3870
         MaskColor       =   &H80000012&
         TabIndex        =   15
         Tag             =   "0"
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
   End
   Begin VB.Frame fraAct 
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   405
      TabIndex        =   23
      Top             =   7665
      Visible         =   0   'False
      Width           =   5145
      Begin VB.CommandButton cmdAct 
         Appearance      =   0  'Flat
         Caption         =   "ยกเลิก"
         Height          =   360
         Index           =   1
         Left            =   1260
         MaskColor       =   &H80000012&
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdAct 
         Appearance      =   0  'Flat
         Caption         =   "ตกลง"
         Height          =   360
         Index           =   0
         Left            =   0
         MaskColor       =   &H80000012&
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
   End
End
Attribute VB_Name = "frmDOHSEC005"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME$ = "frmDOHSEC005"
Private Const OBJECT_CODE$ = "SECS006"
Private Const MA_MAC_ADDRESS& = 0
Private Const MA_ORG_CODE& = 1
Private Const MA_APP_CODE& = 2
Private Const MA_APP_VERSION& = 3
Private Const MA_UPDATE_DATETIME& = 4
Private Const MA_REMARK& = 5
Private Const MA_COL_COUNT& = 6
Private mLock As clsLockUI
Private m_arr As CgrdArray
Private WithEvents m_grd As CGridEX
Attribute m_grd.VB_VarHelpID = -1
Private m_sMode As String
Private Function Assign_Permission(ByRef ErrMsg As String) As Boolean
   On Error GoTo ErrHandle
   Dim i As Long, n As Long
   Dim s As String
   Dim Service As String
   Assign_Permission = False
   'Prepair service input
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", g_UserInfo.AppID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_CODE", g_UserInfo.AppCode, ErrMsg) Then Exit Function
   If Not SASC_AddValue("OBJ_CODE", OBJECT_CODE, ErrMsg) Then Exit Function

   If g_LkAdminForApp.SgValue("ADMIN_SEC_FLAG") = "1" Then
      If Not SASC_AddValue("APP_ID", g_UserInfo.AppID, ErrMsg) Then Exit Function
      If Not SASC_AddValue("APP_CODE", g_UserInfo.AppCode, ErrMsg) Then Exit Function
      Service = "SEC_GetPermission"
   Else
      Service = "SEC_GetAdminPerm"
   End If
   If Not SASC_AddValue("OBJ_CODE", OBJECT_CODE, ErrMsg) Then Exit Function

   'Call service
   If Not SASC_CallService(Service, ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function

   n = val(g_SASC.GetValue("RECORD_COUNT"))
   For i = 0 To n - 1
      Select Case g_SASC.GetValue("SERVICE_CODE", i)
         Case "ADD-VERSION"
            cmdMain(0).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdMain(0).Enabled = cmdMain(0).Tag
            
         Case "EDIT-VERSION"
            cmdMain(1).Tag = val(g_SASC.GetValue("STATUS", i))
                                 
         Case "DELETE-VERSION"
            cmdMain(2).Tag = val(g_SASC.GetValue("STATUS", i))
                        
         Case "ADD-FROM-LOG"
            cmdMain(4).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdMain(4).Enabled = cmdMain(4).Tag
            usrOrgLog.Enabled = cmdMain(4).Tag
      End Select
   Next i

   
   Assign_Permission = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Assign_Permission")
   Err.Raise gErrhandler.LastErrNo, "Assign_Permission", gErrhandler.LastErrMsg
End Function


Public Property Get ObjCode()
On Error GoTo ErrHandle
   ObjCode = OBJECT_CODE
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_ObjCode")
   Err.Raise gErrhandler.LastErrNo, "PropGet_ObjCode", gErrhandler.LastErrMsg
End Property

Private Sub Init_Control()
On Error GoTo ErrHandle
   Dim col As JSColumn
   Dim i As Long
   Dim arr(0 To 3) As String

   GridEX1.AllowAddNew = False
   GridEX1.AllowDelete = False
   GridEX1.AllowEdit = False

   GridEX1.Columns.Clear
   Set col = GridEX1.Columns.Add("MAC Address", jgexText, jgexEditTextBox)
   col.Width = 2000
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter

   Set col = GridEX1.Columns.Add("รหัสหน่วยงาน", jgexText, jgexEditTextBox)
   col.Width = 2000
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter

   Set col = GridEX1.Columns.Add("รหัสระบบงาน", jgexText, jgexEditTextBox)
   col.Width = 2000
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter

   Set col = GridEX1.Columns.Add("Version", jgexText, jgexEditTextBox)
   col.Width = 2000
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter


   Set m_arr = New CgrdArray
   m_arr.Init MA_COL_COUNT
   Set m_grd = New CGridEX
   Call m_grd.InitObject(GridEX1, m_arr, , True)
   Theme_SetGrid m_grd

   m_grd.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Init_Control")
   Err.Raise gErrhandler.LastErrNo, "Init_Control", gErrhandler.LastErrMsg
End Sub


Private Sub cmdAct_Click(Index As Integer)
On Error GoTo ErrHandle
Dim r As Boolean, ErrMsg As String, ctrl As Control
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Select Case Index
      Case 0 'OK
         If m_sMode = "INSERT" Then
            r = SEC_InsMacVersion(ErrMsg, ctrl)
         ElseIf m_sMode = "UPDATE" Then
            r = SEC_UpdMacVersion(ErrMsg, ctrl)
         ElseIf m_sMode = "DELETE" Then
            r = SEC_DelMacVersion(ErrMsg, ctrl)
         End If
         If Not r Then
            ShowMsg ErrMsg, vbInformation
            If Not ctrl Is Nothing Then
               mLock.UnlockUI
               ctrl.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         RefreshInfo
      Case 1 'Cancel
         RefreshInfo
   End Select
   m_sMode = ""
   fraSearch.Enabled = True
   fraMain.Visible = True
   fraAct.Visible = False

   txtDetail(1).Visible = True
   txtDetail(2).Visible = True
   
   txtDetail(0).Locked = True
   txtDetail(1).Locked = True
   txtDetail(2).Locked = True
   txtDetail(3).Locked = True
   txtDetail(5).Locked = True
   
   usrAppEdit.Visible = False
   usrOrgEdit.Visible = False

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAct_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMain_Click(Index As Integer)
On Error GoTo ErrHandle
Dim ErrMsg As String
Dim frm As frmVersionLog
Dim Row As Long

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case 0 'insert
         m_sMode = "INSERT"
         fraSearch.Enabled = False
         fraMain.Visible = False
         fraAct.Visible = True
         txtDetail(0).Text = ""
         txtDetail(1).Text = ""
         txtDetail(2).Text = ""
         txtDetail(3).Text = ""
         txtDetail(4).Text = ""
         txtDetail(5).Text = ""

         txtDetail(0).Locked = False
         txtDetail(1).Locked = False
         txtDetail(2).Locked = False
         txtDetail(3).Locked = False
         txtDetail(5).Locked = False
         
         txtDetail(1).Visible = False
         txtDetail(2).Visible = False
         
         usrAppEdit.AssignRawCode ""
         usrAppEdit.Visible = True
         usrOrgEdit.AssignRawCode ""
         
         usrOrgEdit.Visible = True
         mLock.UnlockUI
         txtDetail(0).SetFocus
         
      Case 1 'Update
         Row = GridEX1.RowIndex(GridEX1.Row)
         If Row = 0 Then
            ShowMsg "โปรดเลือกรายการที่ต้องการแก้ไข", vbInformation
            GoTo BEFORE_EXIT
         End If
         
         m_sMode = "UPDATE"
         fraSearch.Enabled = False
         fraMain.Visible = False
         fraAct.Visible = True

         txtDetail(0).Locked = False
         txtDetail(1).Locked = False
         txtDetail(2).Locked = False
         txtDetail(3).Locked = False
         txtDetail(5).Locked = False

         txtDetail(1).Visible = False
         txtDetail(2).Visible = False
         
         usrAppEdit.AssignRawCode txtDetail(1).Text
         usrAppEdit.Visible = True
         usrOrgEdit.AssignRawCode txtDetail(2).Text
         usrOrgEdit.Visible = True
         mLock.UnlockUI
         txtDetail(0).SetFocus
         
      Case 2 'Delete
         Row = GridEX1.RowIndex(GridEX1.Row)
         If Row = 0 Then
            ShowMsg "โปรดเลือกรายการที่ต้องการลบ", vbInformation
            GoTo BEFORE_EXIT
         End If
         
         m_sMode = "DELETE"
         fraSearch.Enabled = False
         fraMain.Visible = False
         fraAct.Visible = True

      Case 3 'Exit
         mLock.UnlockUI
         Unload Me
         Exit Sub
         
      Case 4 'Add from log
         'ORG_CODE
         If Validate_Range(usrOrgLog.RawCode, 1, SIZE_ORG_CODE, "รหัสหน่วยงาน", ErrMsg) Then
            If Not usrOrgLog.GetOrg(ErrMsg) Then
               ShowMsg Format_MSG(MSG_SEC_ERR_0035, "รหัสหน่วยงาน"), vbInformation
               mLock.UnlockUI
               usrOrgLog.SetFocus
               Exit Sub
            End If
         Else
            ShowMsg Format_MSG(MSG_SEC_ERR_0034, "รหัสหน่วยงาน"), vbInformation
            mLock.UnlockUI
            usrOrgLog.SetFocus
            Exit Sub
         End If
         Set frm = New frmVersionLog
         frm.OrgCode = usrOrgLog.ORG_CODE
         frm.Show vbModal, Me
         Unload frm
   End Select
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If Not frm Is Nothing Then
      Unload frm
   End If
   Call gErrhandler.LogError(MODULE_NAME, "cmdMain_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim ErrMsg As String, ctrl As Control
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If SEC_LstMacVersion(ErrMsg, ctrl) Then
      cmdMain(1).Enabled = cmdMain(1).Tag
      cmdMain(2).Enabled = cmdMain(2).Tag
   Else
      cmdMain(1).Enabled = False
      cmdMain(2).Enabled = False
      ShowMsg ErrMsg, vbInformation
      If Not ctrl Is Nothing Then
         mLock.UnlockUI
         ctrl.SetFocus
      End If
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
Static i As Integer
   If i = 0 Then
      i = 1
      usrAppCode.SetFocus
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Dim s As String

   Set mLock = New clsLockUI
   mLock.Init Me
   Theme_SetForm Me
   txtDetail(0).CaptionColor = &HFF0000
   txtDetail(1).CaptionColor = &HFF0000
   txtDetail(2).CaptionColor = &HFF0000
   
   Call Init_Control
   
   If Not Assign_Permission(s) Then
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set m_arr = Nothing
   Set m_grd = Nothing
   Set mLock = Nothing
   RestoreStatus
   Set frmDOHSEC005 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub


Private Function SEC_LstMacVersion(ByRef ErrMsg As String, ByRef ctrl As Control, Optional ByVal MacAddress As String = "") As Boolean
On Error GoTo ErrHandle
Dim AppCode As String, OrgCode As String
Dim i As Long, n As Long
Dim arr(0 To MA_COL_COUNT - 1) As String
Dim v As Variant
   'Validate parameter
   If Validate_Range(usrAppCode.RawCode, 0, SIZE_APP_CODE, "รหัสระบบงาน", ErrMsg) Then
      If Len(usrAppCode.RawCode) > 0 Then
         If Not usrAppCode.GetApp(ErrMsg) Then
            ErrMsg = Format_MSG(MSG_SEC_ERR_0035, "รหัสระบบงาน")
            Set ctrl = usrAppCode
            Exit Function
         End If
         AppCode = usrAppCode.APP_CODE
      Else
         AppCode = ""
      End If
   Else
      Set ctrl = usrAppCode
      Exit Function
   End If
   
   
   If Validate_Range(usrOrgCode.RawCode, 0, SIZE_ORG_CODE, "รหัสหน่วยงาน", ErrMsg) Then
      If Len(usrOrgCode.RawCode) > 0 Then
         If Not usrOrgCode.GetOrg(ErrMsg) Then
            ErrMsg = Format_MSG(MSG_SEC_ERR_0035, "รหัสหน่วยงาน")
            Set ctrl = usrOrgCode
            Exit Function
         End If
         OrgCode = usrOrgCode.ORG_CODE
      Else
         OrgCode = ""
      End If
   Else
      Set ctrl = usrOrgCode
      Exit Function
   End If
   
   
   If Len(AppCode) = 0 And Len(OrgCode) = 0 Then
      ErrMsg = "กรุณาระบุเงื่อนไขการค้นหาอย่างน้อย 1 อย่าง"
      Set ctrl = usrAppCode
      Exit Function
   End If

   'Call Service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_CODE", AppCode, ErrMsg) Then Exit Function
   If Not SASC_AddValue("ORG_CODE", OrgCode, ErrMsg) Then Exit Function

   If Not SASC_CallService("SEC_LstMacVersion", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   m_arr.Clear
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   If n = 0 Then
      m_grd.Rebind
      ErrMsg = "ไม่พบข้อมูล"
      Exit Function
   End If
   For i = 0 To n - 1
      arr(MA_MAC_ADDRESS) = g_SASC.GetValue("MAC_ADDRESS", i)
      arr(MA_ORG_CODE) = g_SASC.GetValue("ORG_CODE", i)
      arr(MA_APP_CODE) = g_SASC.GetValue("APP_CODE", i)
      arr(MA_APP_VERSION) = g_SASC.GetValue("APP_VERSION", i)
      arr(MA_UPDATE_DATETIME) = g_SASC.GetValue("UPDATE_DATETIME", i)
      arr(MA_REMARK) = g_SASC.GetValue("REMARK", i)
      m_arr.Add arr
   Next i
   m_grd.Rebind
   If Len(MacAddress) > 0 Then
      For i = 1 To m_arr.ItemCount
         If m_arr(i, MA_MAC_ADDRESS) = MacAddress Then
            GridEX1.Row = i
            GridEX1.EnsureVisible i
            Exit For
         End If
      Next i
   End If

   SEC_LstMacVersion = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_LstMacVersion")
   Err.Raise gErrhandler.LastErrNo, "SEC_LstMacVersion", gErrhandler.LastErrMsg
End Function


Private Sub RefreshInfo()
On Error GoTo ErrHandle
Dim Row As Long
   Row = GridEX1.RowIndex(GridEX1.Row)
   If Row <= 0 Then
      txtDetail(0).Text = ""
      txtDetail(1).Text = ""
      txtDetail(2).Text = ""
      txtDetail(3).Text = ""
      txtDetail(4).Text = ""
      txtDetail(5).Text = ""
   Else
      txtDetail(0).Text = m_arr(Row, MA_MAC_ADDRESS)
      txtDetail(1).Text = m_arr(Row, MA_APP_CODE)
      txtDetail(2).Text = m_arr(Row, MA_ORG_CODE)
      txtDetail(3).Text = m_arr(Row, MA_APP_VERSION)
      txtDetail(4).Text = DateFormat(m_arr(Row, MA_UPDATE_DATETIME), dfVarStrYYYYMMDD_ENG, dfVarStrDDMMYYYY_THA, True)
      txtDetail(5).Text = m_arr(Row, MA_REMARK)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RefreshInfo")
   Err.Raise gErrhandler.LastErrNo, "RefreshInfo", gErrhandler.LastErrMsg
End Sub

Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   RefreshInfo
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridEX1_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function SEC_InsMacVersion(ByRef ErrMsg As String, ByRef ctrl As Control) As Boolean
On Error GoTo ErrHandle
Dim MAC As String, AppCode As String, OrgCode As String, Version As String, Remark As String

   '===========================
   'Validate input
   'MAC_ADDRESS
   If Not Validate_Range(txtDetail(0).Text, 1, SIZE_MAC_ADDRESS, " MAC Address ", ErrMsg) Then
      Set ctrl = txtDetail(0)
      Exit Function
   End If
   MAC = Trim$(txtDetail(0).Text)

   'APP_CODE
   If Validate_Range(usrAppEdit.RawCode, 1, SIZE_APP_CODE, "รหัสระบบงาน", ErrMsg) Then
      If Not usrAppEdit.GetApp(ErrMsg) Then
         ErrMsg = Format_MSG(MSG_SEC_ERR_0035, "รหัสระบบงาน")
         Set ctrl = usrAppEdit
         Exit Function
      End If
   Else
      Set ctrl = usrAppEdit
      Exit Function
   End If
   AppCode = usrAppEdit.APP_CODE
   
   'ORG_CODE
   If Validate_Range(usrOrgEdit.RawCode, 1, SIZE_ORG_CODE, "รหัสหน่วยงาน", ErrMsg) Then
      If Not usrOrgEdit.GetOrg(ErrMsg) Then
         ErrMsg = Format_MSG(MSG_SEC_ERR_0035, "รหัสหน่วยงาน")
         Set ctrl = usrOrgEdit
         Exit Function
      End If
   Else
      Set ctrl = usrOrgEdit
      Exit Function
   End If
   OrgCode = usrOrgEdit.ORG_CODE
   

   'APP_VERSION
   If Not Validate_Range(txtDetail(3).Text, 0, SIZE_APP_VERSION, "Version", ErrMsg) Then
      Set ctrl = txtDetail(3)
      Exit Function
   End If
   Version = txtDetail(3).Text

   'REMARK
   If Not Validate_Range(txtDetail(5).Text, 0, SIZE_REMARK, "หมายเหตุ", ErrMsg) Then
      Set ctrl = txtDetail(5)
      Exit Function
   End If
   Remark = txtDetail(5).Text

   '===========================
   'Call service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("MAC_ADDRESS", MAC, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_CODE", AppCode, ErrMsg) Then Exit Function
   If Not SASC_AddValue("ORG_CODE", OrgCode, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_VERSION", Version, ErrMsg) Then Exit Function
   If Not SASC_AddValue("REMARK", Remark, ErrMsg) Then Exit Function

   If Not SASC_CallService("SEC_InsMacVersion", ErrMsg, g_lTOTrans) Then Exit Function
      
   If Not SASC_RetOK(ErrMsg) Then
      ErrMsg = Replace(ErrMsg, "$0", " MAC Address ")
      Set ctrl = txtDetail(0)
      Exit Function
   End If
   '===========================
   'Refresh grid
   Call SEC_LstMacVersion(ErrMsg, ctrl, MAC)
   SEC_InsMacVersion = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_InsMacVersion")
   Err.Raise gErrhandler.LastErrNo, "SEC_InsMacVersion", gErrhandler.LastErrMsg
End Function

Private Function SEC_UpdMacVersion(ByRef ErrMsg As String, ByRef ctrl As Control) As Boolean
On Error GoTo ErrHandle
Dim newMAC As String, newAppCode As String, OrgCode As String, Version As String, Remark As String
Dim Row As Long
Dim MAC As String, AppCode As String
   '===========================
   'Validate input

   Row = GridEX1.RowIndex(GridEX1.Row)
   If Row = 0 Then
      ErrMsg = "โปรดเลือกรายการที่ต้องการลบ"
      Set ctrl = GridEX1
      Exit Function
   End If
   MAC = m_arr(Row, MA_MAC_ADDRESS)
   AppCode = m_arr(Row, MA_APP_CODE)
   
   'MAC_ADDRESS
   If Not Validate_Range(txtDetail(0).Text, 1, SIZE_MAC_ADDRESS, " MAC Address ", ErrMsg) Then
      Set ctrl = txtDetail(0)
      Exit Function
   End If
   newMAC = Trim$(txtDetail(0).Text)

      'APP_CODE
   If Validate_Range(usrAppEdit.RawCode, 1, SIZE_APP_CODE, "รหัสระบบงาน", ErrMsg) Then
      If Not usrAppEdit.GetApp(ErrMsg) Then
         ErrMsg = Format_MSG(MSG_SEC_ERR_0035, "รหัสระบบงาน")
         Set ctrl = usrAppEdit
         Exit Function
      End If
   Else
      Set ctrl = usrAppEdit
      Exit Function
   End If
   newAppCode = usrAppEdit.APP_CODE
   
   'ORG_CODE
   If Validate_Range(usrOrgEdit.RawCode, 1, SIZE_ORG_CODE, "รหัสหน่วยงาน", ErrMsg) Then
      If Not usrOrgEdit.GetOrg(ErrMsg) Then
         ErrMsg = Format_MSG(MSG_SEC_ERR_0035, "รหัสหน่วยงาน")
         Set ctrl = usrOrgEdit
         Exit Function
      End If
   Else
      Set ctrl = usrOrgEdit
      Exit Function
   End If
   OrgCode = usrOrgEdit.ORG_CODE

   'APP_VERSION
   If Not Validate_Range(txtDetail(3).Text, 0, SIZE_APP_VERSION, "Version", ErrMsg) Then
      Set ctrl = txtDetail(3)
      Exit Function
   End If
   Version = txtDetail(3).Text

   'REMARK
   If Not Validate_Range(txtDetail(5).Text, 0, SIZE_REMARK, "หมายเหตุ", ErrMsg) Then
      Set ctrl = txtDetail(5)
      Exit Function
   End If
   Remark = txtDetail(5).Text

   '===========================
   'Call service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("MAC_ADDRESS", MAC, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_CODE", AppCode, ErrMsg) Then Exit Function
   If Not SASC_AddValue("NEW_MAC_ADDRESS", newMAC, ErrMsg) Then Exit Function
   If Not SASC_AddValue("NEW_APP_CODE", newAppCode, ErrMsg) Then Exit Function
   If Not SASC_AddValue("ORG_CODE", OrgCode, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_VERSION", Version, ErrMsg) Then Exit Function
   If Not SASC_AddValue("REMARK", Remark, ErrMsg) Then Exit Function

   If Not SASC_CallService("SEC_UpdMacVersion", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function

   '===========================
   'Refresh grid
   Call SEC_LstMacVersion(ErrMsg, ctrl, MAC)
   SEC_UpdMacVersion = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_UpdMacVersion")
   Err.Raise gErrhandler.LastErrNo, "SEC_UpdMacVersion", gErrhandler.LastErrMsg
End Function


Private Function SEC_DelMacVersion(ByRef ErrMsg As String, ByRef ctrl As Control) As Boolean
On Error GoTo ErrHandle
Dim Row As Long
Dim MAC As String, AppCode As String

   '===========================
   'Validate input
   'MAC_ADDRESS
   Row = GridEX1.RowIndex(GridEX1.Row)
   If Row = 0 Then
      ErrMsg = "โปรดเลือกรายการที่ต้องการลบ"
      Set ctrl = GridEX1
      Exit Function
   End If
   MAC = m_arr(Row, MA_MAC_ADDRESS)
   AppCode = m_arr(Row, MA_APP_CODE)

   '===========================
   'Call service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("MAC_ADDRESS", MAC, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_CODE", AppCode, ErrMsg) Then Exit Function

   If Not SASC_CallService("SEC_DelMacVersion", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function

   '===========================
   'Refresh grid
   Call SEC_LstMacVersion(ErrMsg, ctrl)
   SEC_DelMacVersion = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_DelMacVersion")
   Err.Raise gErrhandler.LastErrNo, "SEC_DelMacVersion", gErrhandler.LastErrMsg
End Function






