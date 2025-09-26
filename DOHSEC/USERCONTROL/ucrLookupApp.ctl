VERSION 5.00
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.UserControl ucrLookupApp 
   ClientHeight    =   375
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6195
   ClipControls    =   0   'False
   ScaleHeight     =   375
   ScaleWidth      =   6195
   Begin VB.CommandButton cmdOrg 
      Appearance      =   0  'Flat
      Caption         =   "..."
      Height          =   345
      Left            =   2520
      MaskColor       =   &H80000012&
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   0
      WhatsThisHelpID =   2
      Width           =   360
   End
   Begin MSMask.MaskEdBox mskCode 
      Height          =   300
      Left            =   1350
      TabIndex        =   1
      Top             =   30
      Width           =   1170
      _ExtentX        =   2064
      _ExtentY        =   529
      _Version        =   393216
      MaxLength       =   10
      PromptChar      =   "_"
   End
   Begin SmartUI.SUITextCtrl txtDesc 
      Height          =   345
      Left            =   2880
      TabIndex        =   2
      Top             =   15
      Width           =   3285
      _ExtentX        =   5794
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
      captionwidth    =   "0"
      caption         =   ""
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
      textlockedcolor =   16709867
      textalignment   =   0
      bordercolor     =   -2147483642
      hinttext        =   ""
      tabonenter      =   -1  'True
      locked          =   -1  'True
      appearance      =   0
   End
   Begin VB.Label lblCaption 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ชื่อระบบงาน :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   225
      Left            =   0
      TabIndex        =   3
      Top             =   75
      Width           =   1335
   End
End
Attribute VB_Name = "ucrLookupApp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private m_clr_bk As Ole_Color
Private m_clr_txt As Ole_Color
Private m_clr_cap As Ole_Color
Private m_isEnabled As Boolean
Private m_sAPP_ID  As String
Private m_sAPP_CODE As String
Private m_sAPP_NAME As String
Public Event CodeChange()

Public Sub Clear()
   m_sAPP_ID = ""
   m_sAPP_CODE = ""
   m_sAPP_NAME = ""
   mskCode.Text = ""
   txtDesc.Text = ""
End Sub


Private Sub cmdOrg_Click()
On Error GoTo ERR_HANDLER
   Dim frm As frmLookup
   Dim s As String
   If Not UserControl.Ambient.UserMode Then Exit Sub
   
   Set frm = New frmLookup
   If g_LkAdminForApp.SgValue("ADMIN_SEC_FLAG") = "1" Then
      frm.Init "ชื่อระบบงาน ", g_LkApp, "รหัสระบบงาน|ชื่อระบบงาน", "APP_CODE|APP_NAME"
   Else
      frm.Init "ชื่อระบบงาน ", g_LkAdminForApp, "รหัสระบบงาน|ชื่อระบบงาน", "APP_CODE|APP_NAME"
   End If
   frm.Show vbModal, UserControl.Parent
   If frm.RetVal = ev_RET_OK Then
      If g_LkAdminForApp.SgValue("ADMIN_SEC_FLAG") = "1" Then
         m_sAPP_ID = g_LkApp.ValueEx(frm.RetRow - 1, "APP_ID")
         m_sAPP_CODE = g_LkApp.ValueEx(frm.RetRow - 1, "APP_CODE")
         m_sAPP_NAME = g_LkApp.ValueEx(frm.RetRow - 1, "APP_NAME")
      Else
         m_sAPP_ID = g_LkAdminForApp.ValueEx(frm.RetRow - 1, "APP_ID")
         m_sAPP_CODE = g_LkAdminForApp.ValueEx(frm.RetRow - 1, "APP_CODE")
         m_sAPP_NAME = g_LkAdminForApp.ValueEx(frm.RetRow - 1, "APP_NAME")
      End If
   
      mskCode.Text = UCase$(m_sAPP_CODE)
      txtDesc.Text = m_sAPP_NAME
      Unload frm
      RaiseEvent CodeChange
   Else
      Unload frm
   End If
   
   Exit Sub
ERR_HANDLER:
   If Not (frm Is Nothing) Then
      Unload frm
   End If
End Sub

Private Sub mskCode_GotFocus()
   If Not UserControl.Ambient.UserMode Then Exit Sub
   mskCode.SelStart = 0
   mskCode.SelLength = Len(mskCode.Text)
End Sub

Private Sub mskCode_KeyPress(KeyAscii As Integer)
On Error GoTo ERR_HANDLER
   Dim s As String
   
   If Not UserControl.Ambient.UserMode Then Exit Sub
   UserControl.Parent.Enabled = False
   Screen.MousePointer = vbHourglass
   
   If KeyAscii = vbKeyReturn Then
      KeyAscii = 0
      If Not GetApp(s) Then
         Call ShowMsg(s, vbInformation, g_SASC.fmtDBErrMsg)
      Else
         SendKeys "{TAB}"
      End If
   ElseIf KeyAscii >= 97 And KeyAscii <= 122 Then
      KeyAscii = KeyAscii - 32
   End If
   
   Screen.MousePointer = vbDefault
   UserControl.Parent.Enabled = True
   
   Exit Sub
ERR_HANDLER:
   Screen.MousePointer = vbDefault
   UserControl.Parent.Enabled = True
End Sub

Private Sub mskCode_Validate(Cancel As Boolean)
On Error Resume Next
   Dim s As String
   
   If Not UserControl.Ambient.UserMode Then Exit Sub
   s = Trim$(mskCode.Text)
   If Len(s) = 0 And Len(m_sAPP_ID) > 0 Then
      m_sAPP_ID = ""
      m_sAPP_CODE = ""
      m_sAPP_NAME = ""
      txtDesc.Text = ""
      RaiseEvent CodeChange
   ElseIf s <> m_sAPP_CODE And Len(m_sAPP_ID) > 0 Then
      mskCode.Text = m_sAPP_CODE
   End If
End Sub


Private Sub UserControl_ExitFocus()
On Error Resume Next
   Dim s As String
   
   If Not UserControl.Ambient.UserMode Then Exit Sub
   s = Trim$(mskCode.Text)
   If Len(s) = 0 And Len(m_sAPP_ID) > 0 Then
      m_sAPP_ID = ""
      m_sAPP_CODE = ""
      m_sAPP_NAME = ""
      txtDesc.Text = ""
      RaiseEvent CodeChange
   ElseIf s <> m_sAPP_CODE And Len(m_sAPP_ID) > 0 Then
      mskCode.Text = m_sAPP_CODE
   End If
End Sub

Private Sub UserControl_InitProperties()
   m_clr_bk = vbButtonFace
   m_clr_txt = vbWindowText
   m_clr_cap = vbWindowText
   m_isEnabled = True
   
   Me.BackColor = m_clr_bk
   Me.TextColor = m_clr_txt
   lblCaption.ForeColor = m_clr_cap
   UserControl.Height = 375
   UserControl.Width = 6180
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
   m_clr_bk = PropBag.ReadProperty("clr_bk", vbButtonFace)
   UserControl.BackColor = m_clr_bk
   txtDesc.BackColor = m_clr_bk
   
   m_clr_txt = PropBag.ReadProperty("clr_txt", vbWindowText)
   mskCode.ForeColor = m_clr_txt
   txtDesc.TextColor = m_clr_txt
   
   m_clr_cap = PropBag.ReadProperty("clr_cap", vbWindowText)
   lblCaption.ForeColor = m_clr_cap
   
   lblCaption.Caption = PropBag.ReadProperty("caption", "ชื่อระบบงาน :")
   
   m_isEnabled = PropBag.ReadProperty("enabled", True)
   mskCode.Enabled = m_isEnabled
   cmdOrg.Enabled = m_isEnabled
End Sub


Private Sub UserControl_Resize()
   If UserControl.Width > 2670 Then
      txtDesc.Width = UserControl.Width - txtDesc.Left
   End If
   UserControl.Height = 375
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
   PropBag.WriteProperty "clr_bk", m_clr_bk, vbButtonFace
   PropBag.WriteProperty "clr_txt", m_clr_txt, vbWindowText
   PropBag.WriteProperty "clr_cap", m_clr_cap, vbWindowText
   PropBag.WriteProperty "caption", lblCaption.Caption, ""
   PropBag.WriteProperty "enabled", m_isEnabled, True
End Sub

Public Property Get BackColor() As Ole_Color
   BackColor = m_clr_bk
End Property

Public Property Let BackColor(ByVal c As Ole_Color)
   m_clr_bk = c
   UserControl.BackColor = m_clr_bk
   txtDesc.BackColor = m_clr_bk
   PropertyChanged "clr_bk"
End Property

Public Property Get TextColor() As Ole_Color
   TextColor = m_clr_txt
End Property

Public Property Let TextColor(ByVal c As Ole_Color)
   m_clr_txt = c
   mskCode.ForeColor = m_clr_txt
   txtDesc.TextColor = m_clr_txt
   PropertyChanged "clr_txt"
End Property

Public Property Get CaptionColor() As Ole_Color
   CaptionColor = m_clr_cap
End Property

Public Property Let CaptionColor(ByVal c As Ole_Color)
   m_clr_cap = c
   lblCaption.ForeColor = m_clr_cap
   PropertyChanged "clr_txt"
End Property

Public Property Get Enabled() As Boolean
   Enabled = m_isEnabled
End Property

Public Property Let Enabled(ByVal B As Boolean)
   m_isEnabled = B
   mskCode.Enabled = m_isEnabled
   cmdOrg.Enabled = m_isEnabled
   PropertyChanged "enabled"
End Property

Public Property Get Caption() As String
   Caption = lblCaption.Caption
End Property

Public Property Let Caption(ByVal s As String)
   lblCaption.Caption = s
   PropertyChanged "caption"
End Property

Public Property Get APP_ID() As String
   APP_ID = m_sAPP_ID
End Property

Public Property Get APP_CODE() As String
   APP_CODE = m_sAPP_CODE
End Property

Public Property Get Text() As String
   Text = mskCode.Text
End Property


Public Property Get APP_NAME() As String
   APP_NAME = m_sAPP_NAME
End Property


Public Property Get isValidCode() As Boolean
   Dim s As String
      
   s = Trim$(mskCode.Text)
   If s <> m_sAPP_CODE Then
      If Len(s) = 0 Then
         isValidCode = True 'Code is Empty
      Else
         isValidCode = False
      End If
   Else
      isValidCode = True
   End If
End Property
   
   
Public Function GetApp(ByRef ErrMsg As String, Optional ByVal APP_ID As String = "") As Boolean
   Dim code As String
   Dim n As Long, i As Long
   Dim B As Boolean
   Dim lookup As CLookup
   
   GetApp = False
   
   If Len(APP_ID) = 0 Then
      code = Trim$(mskCode.Text)
      If Len(code) = 0 Then
         If Len(m_sAPP_ID) > 0 Then
            B = True
         End If
         m_sAPP_ID = ""
         m_sAPP_CODE = ""
         m_sAPP_NAME = ""
         mskCode.Text = ""
         txtDesc.Text = ""
         If B Then
            RaiseEvent CodeChange
         End If
         GetApp = True
         Exit Function
      End If
   
      If g_LkAdminForApp.SgValue("ADMIN_SEC_FLAG") = "1" Then
         Set lookup = g_LkApp
      Else
         Set lookup = g_LkAdminForApp
      End If
      B = False
      For i = 0 To lookup.Count - 1
         If lookup.ValueEx(i, "APP_CODE") = code Then
            B = True
            Exit For
         End If
      Next i
      If Not B Then 'not found
         RaiseEvent CodeChange
         m_sAPP_ID = ""
         m_sAPP_CODE = ""
         m_sAPP_NAME = ""
         mskCode.Text = ""
         txtDesc.Text = ""
         ErrMsg = "ไม่พบข้อมูลชื่อระบบงาน " & code
         Exit Function
      End If
   End If
      
   
   
   If Not SASC_AddValue("USER_ID", CStr(g_UserInfo.UserID), ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Len(APP_ID) = 0 Then
      If Not SASC_AddValue("APP_CODE", code, ErrMsg) Then Exit Function
   Else
      If Not SASC_AddValue("APP_ID", APP_ID, ErrMsg) Then Exit Function
   End If
   If Not SASC_AddValue("STATUS", CODE_STATUS_E, ErrMsg) Then Exit Function
   
   'Call service
   If Not g_SASC.CallService("SEC_LstApp", g_lTOSearch) Then
      ErrMsg = g_SASC.ErrMsg
      Exit Function
   End If
   
   If g_SASC.ReturnCode <> rcOK Then
      ErrMsg = g_SASC.fmtErrMsg
      Exit Function
   End If
   
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   If n > 0 Then
      m_sAPP_ID = g_SASC.GetValue("APP_ID", 0)
      m_sAPP_CODE = g_SASC.GetValue("APP_CODE", 0)
      m_sAPP_NAME = g_SASC.GetValue("APP_NAME", 0)
      mskCode.Text = m_sAPP_CODE
      txtDesc.Text = m_sAPP_NAME
      GetApp = True
   Else
      m_sAPP_ID = ""
      m_sAPP_CODE = ""
      m_sAPP_NAME = ""
      txtDesc.Text = ""
      ErrMsg = ERR_FormatMsg(MSG_SEC_ERR_0036, "ระบบงาน")
   End If
   RaiseEvent CodeChange
   
End Function



Public Function AssignByAppCode(ByVal AppCode As String, ByRef ErrMsg As String) As Boolean
   mskCode.Text = AppCode
   If Not GetApp(ErrMsg) Then Exit Function
   AssignByAppCode = True
End Function
