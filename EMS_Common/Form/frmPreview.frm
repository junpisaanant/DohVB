VERSION 5.00
Begin VB.Form frmPreview 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "รายงาน"
   ClientHeight    =   7470
   ClientLeft      =   825
   ClientTop       =   1665
   ClientWidth     =   12390
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7470
   ScaleWidth      =   12390
   ShowInTaskbar   =   0   'False
   Begin EMS.SVSP mSVSP 
      Height          =   6555
      Left            =   60
      TabIndex        =   1
      Top             =   90
      Width           =   11565
      _ExtentX        =   20399
      _ExtentY        =   11562
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10155
      TabIndex        =   0
      Top             =   6705
      Width           =   1425
   End
   Begin VB.Shape ShapControl 
      Height          =   435
      Left            =   165
      Top             =   210
      Width           =   11415
   End
End
Attribute VB_Name = "frmPreview"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmPreview"
Private Const FORM_TITLE = "รายงาน"

Private Const CONST_SHAPE_TOP = 210
Private Const CONST_SHAPE_LEFT = 165
Private Const CONST_SHAPE_WIDTH = 11415
Private Const CONST_SHAPE_HEIGHT = 435

Private Const CONST_CONTROL_TOP = 90
Private Const CONST_CONTROL_LEFT = 60
Private Const CONST_CONTROL_WIDTH = 11565
Private Const CONST_CONTROL_HEIGHT = 6555

Private Const CONST_BUTTON_TOP = 6705
Private Const CONST_BUTTON_LEFT = 10155
Private Const CONST_BUTTON_WIDTH = 1425
Private Const CONST_BUTTON_HEIGHT = 375

Public Event UnloadForm()

'Property Let Document(vdata As Object)
'On Error GoTo ErrHandle
'
''   Set m_ObjPrint = vdata
''   VSPrint.Device = m_ObjPrint.Device
''   If m_ObjPrint.Paper <> 0 Then
''      VSPrint.PaperSize = m_ObjPrint.Paper
''   End If
''   m_ObjPrint.SetVp = VSPrint
'
'BEFORE_EXIT:
'   Exit Property
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "PropSet_Document")
'   Err.Raise gErrhandler.LastErrNo, "PropSet_Document", gErrhandler.LastErrMsg
'End Property
'
'Public Sub ShowReport()
'On Error GoTo ErrHandle
''   m_ObjPrint.ViewDoc
''   If Me.MousePointer <> vbDefault Then
''      Me.MousePointer = vbDefault
''   End If
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "ShowReport")
'   Err.Raise gErrhandler.LastErrNo, "ShowReport", gErrhandler.LastErrMsg
'End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle

RaiseEvent UnloadForm
Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SETUI()
On Error GoTo ErrHandle

ShapControl.Top = CONST_SHAPE_TOP
ShapControl.Left = CONST_SHAPE_LEFT
ShapControl.Width = CONST_SHAPE_WIDTH
ShapControl.Height = CONST_SHAPE_HEIGHT

mSVSP.Top = CONST_CONTROL_TOP
mSVSP.Left = CONST_CONTROL_LEFT
mSVSP.Width = CONST_CONTROL_WIDTH
mSVSP.Height = CONST_CONTROL_HEIGHT


cmdClose.Top = CONST_BUTTON_TOP
cmdClose.Left = CONST_BUTTON_LEFT
cmdClose.Width = CONST_BUTTON_WIDTH
cmdClose.Height = CONST_BUTTON_HEIGHT


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SETUI")
   Err.Raise gErrhandler.LastErrNo, "SETUI", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Call InitForm_Style(Me, True, True)
   Call SETUI
   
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

   'Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


