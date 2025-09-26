VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.UserControl usrLookupApp2 
   ClientHeight    =   375
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2595
   ClipControls    =   0   'False
   LockControls    =   -1  'True
   ScaleHeight     =   375
   ScaleWidth      =   2595
   Begin MSMask.MaskEdBox mskCode 
      Height          =   300
      Left            =   1330
      TabIndex        =   0
      Top             =   30
      Width           =   1210
      _ExtentX        =   2117
      _ExtentY        =   529
      _Version        =   393216
      MaxLength       =   10
      PromptChar      =   "_"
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
      TabIndex        =   1
      Top             =   30
      Width           =   1300
   End
End
Attribute VB_Name = "usrLookupApp2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private m_clr_bk As OLE_COLOR
Private m_clr_txt As OLE_COLOR
Private m_clr_cap As OLE_COLOR
Private m_isEnabled As Boolean

Private m_sAPP_ID  As String
Private m_sAPP_CODE As String
Private m_sAPP_NAME As String

Public Sub Clear()
   m_sAPP_ID = ""
   m_sAPP_CODE = ""
   m_sAPP_NAME = ""
   mskCode.Text = ""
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
   If KeyAscii = vbKeyReturn Then
      KeyAscii = 0
      SendKeys "{TAB}"
   ElseIf KeyAscii >= 97 And KeyAscii <= 122 Then
      KeyAscii = KeyAscii - 32
   End If
   
   Exit Sub
ERR_HANDLER:
   Screen.MousePointer = vbDefault
   UserControl.Parent.Enabled = True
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
   
   m_clr_txt = PropBag.ReadProperty("clr_txt", vbWindowText)
   mskCode.ForeColor = m_clr_txt
   
   m_clr_cap = PropBag.ReadProperty("clr_cap", vbWindowText)
   lblCaption.ForeColor = m_clr_cap
   
   lblCaption.Caption = PropBag.ReadProperty("caption", "ชื่อระบบงาน :")
   
   m_isEnabled = PropBag.ReadProperty("enabled", True)
   mskCode.Enabled = m_isEnabled
End Sub


Private Sub UserControl_Resize()
   UserControl.Width = 2595
   UserControl.Height = 375
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
   PropBag.WriteProperty "clr_bk", m_clr_bk, vbButtonFace
   PropBag.WriteProperty "clr_txt", m_clr_txt, vbWindowText
   PropBag.WriteProperty "clr_cap", m_clr_cap, vbWindowText
   PropBag.WriteProperty "caption", lblCaption.Caption, ""
   PropBag.WriteProperty "enabled", m_isEnabled, True
End Sub

Public Property Get BackColor() As OLE_COLOR
   BackColor = m_clr_bk
End Property

Public Property Let BackColor(ByVal c As OLE_COLOR)
   m_clr_bk = c
   UserControl.BackColor = m_clr_bk
   PropertyChanged "clr_bk"
End Property

Public Property Get TextColor() As OLE_COLOR
   TextColor = m_clr_txt
End Property

Public Property Let TextColor(ByVal c As OLE_COLOR)
   m_clr_txt = c
   mskCode.ForeColor = m_clr_txt
   PropertyChanged "clr_txt"
End Property

Public Property Get CaptionColor() As OLE_COLOR
   CaptionColor = m_clr_cap
End Property

Public Property Let CaptionColor(ByVal c As OLE_COLOR)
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
   Dim lookup As CLookup
   Dim B As Boolean
   
   GetApp = False
   
   If Len(APP_ID) = 0 Then
      code = Trim$(mskCode.Text)
      If Len(code) = 0 Then
         m_sAPP_ID = ""
         m_sAPP_CODE = ""
         m_sAPP_NAME = ""
         mskCode.Text = ""
         GetApp = True
         Exit Function
      End If
   
      If g_LkAdminForApp.SgValue("ADMIN_SEC_FLAG") = "1" Then
         Set lookup = g_LkApp
      Else
         Set lookup = g_LkAdminForApp
      End If

      B = False
      For i = 0 To lookup.count - 1
         If lookup.ValueEx(i, "APP_CODE") = code Then
            B = True
            Exit For
         End If
      Next i
      If Not B Then 'not found
         m_sAPP_ID = ""
         m_sAPP_CODE = ""
         m_sAPP_NAME = ""
         mskCode.Text = ""
         ErrMsg = "ไม่มีสิทธิ์จัดการระบบ " & code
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
      GetApp = True
   Else
      m_sAPP_ID = ""
      m_sAPP_CODE = ""
      m_sAPP_NAME = ""
      ErrMsg = ERR_FormatMsg(MSG_SEC_ERR_0036, "ระบบงาน")
   End If
   
End Function

Public Function AssignByAppCode(ByVal AppCode As String, ByRef ErrMsg As String) As Boolean
   mskCode.Text = AppCode
   If Not GetApp(ErrMsg) Then Exit Function
   AssignByAppCode = True
End Function

Public Property Get RawCode() As String
   RawCode = mskCode.Text
End Property

Public Sub AssignRawCode(ByVal code As String)
   mskCode.Text = code
End Sub

