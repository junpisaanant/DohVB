VERSION 5.00
Begin VB.Form frmMainMenu80 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   8745
   ClientLeft      =   345
   ClientTop       =   1830
   ClientWidth     =   13665
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8745
   ScaleWidth      =   13665
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraMainMenu 
      BackColor       =   &H00FFFFFF&
      Height          =   7245
      Left            =   15
      TabIndex        =   19
      Top             =   -60
      Width           =   11730
      Begin VB.Frame fraQuery 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   6855
         Left            =   330
         TabIndex        =   21
         Top             =   150
         Visible         =   0   'False
         Width           =   11010
         Begin VB.CommandButton cmdQuery12 
            Caption         =   "สืบค้นข้อมูลบัญชีครุภัณฑ์  ที่ควรจำหน่าย (จน.5) "
            Height          =   675
            Left            =   5580
            TabIndex        =   14
            Top             =   3960
            Width           =   5100
         End
         Begin VB.CommandButton cmdQuery13 
            Caption         =   "สืบค้นความคืบหน้าในการแทงจำหน่ายครุภัณฑ์"
            Height          =   675
            Left            =   5580
            TabIndex        =   15
            Top             =   4710
            Width           =   5100
         End
         Begin VB.CommandButton cmdQuery14 
            Caption         =   "สืบค้นสถานะการจำหน่ายครุภัณฑ์"
            Height          =   675
            Left            =   5580
            TabIndex        =   16
            Top             =   5445
            Width           =   5100
         End
         Begin VB.CommandButton cmdQuery11 
            Caption         =   "สืบค้นเครื่องจักรกล ที่ยังไม่ยืนยันการส่งมอบ"
            Height          =   675
            Left            =   5580
            TabIndex        =   9
            Top             =   300
            Width           =   5100
         End
         Begin VB.CommandButton cmdQuery10 
            Caption         =   "สืบค้นสถานะการจำหน่ายวัสดุเครื่องจักรกล"
            Height          =   675
            Left            =   5580
            TabIndex        =   13
            Top             =   3240
            Width           =   5100
         End
         Begin VB.CommandButton cmdQuery9 
            Caption         =   "สืบค้นผลการจำหน่ายเครื่องจักรกล ที่อยู่ระหว่างจำหน่ายหรือจำหน่ายแล้ว"
            Height          =   675
            Left            =   180
            TabIndex        =   7
            Top             =   4710
            Width           =   5100
         End
         Begin VB.CommandButton cmdQuery3 
            Caption         =   "สืบค้นความคืบหน้าในการแทงจำหน่ายวัสดุเครื่องจักรกล"
            Height          =   675
            Left            =   5580
            TabIndex        =   12
            Top             =   2500
            Width           =   5100
         End
         Begin VB.CommandButton cmdFraQ_Hide 
            Caption         =   "กลับสู่เมนูก่อนหน้า"
            Height          =   495
            Left            =   8745
            TabIndex        =   17
            Top             =   6345
            Width           =   1995
         End
         Begin VB.CommandButton cmdQuery1 
            Caption         =   "สืบค้นเครื่องจักรกลที่ควรจำหน่าย ตามรายงานครุภัณฑ์ ประจำปี"
            Height          =   675
            Left            =   180
            TabIndex        =   1
            Top             =   300
            Width           =   5100
         End
         Begin VB.CommandButton cmdQuery2 
            Caption         =   "สืบค้นข้อมูลบัญชีวัสดุเครื่องจักรกล  ที่ควรจำหน่าย"
            Height          =   675
            Left            =   5580
            TabIndex        =   11
            Top             =   1770
            Width           =   5100
         End
         Begin VB.CommandButton cmdQuery4 
            Caption         =   "สืบค้นสรุปค่าเสื่อมของเครื่องจักรกลแต่ละรายการ"
            Height          =   675
            Left            =   180
            TabIndex        =   3
            Top             =   1770
            Width           =   5100
         End
         Begin VB.CommandButton cmdQuery5 
            Caption         =   "สืบค้นสถานะการจำหน่ายเครื่องจักรกล"
            Height          =   675
            Left            =   180
            TabIndex        =   5
            Top             =   3240
            Width           =   5100
         End
         Begin VB.CommandButton cmdQuery6 
            Caption         =   "สืบค้น ค่าเช่ารวม,ค่าใช้จ่ายรวม, มิเตอร์สะสม เครื่องจักรกลตลอดอายุ"
            Height          =   675
            Left            =   180
            TabIndex        =   8
            Top             =   5445
            Width           =   5100
         End
         Begin VB.CommandButton cmdQuery7 
            Caption         =   "สืบค้นความคืบหน้าในการแทงจำหน่ายเครื่องจักรกล"
            Height          =   675
            Left            =   180
            TabIndex        =   6
            Top             =   3960
            Width           =   5100
         End
         Begin VB.CommandButton cmdQuery8 
            Caption         =   "สืบค้นการจำหน่ายอะไหล่ที่บันทึกผลขายทอดตลาด ที่ยังไม่ตัดออกจากคงคลัง"
            Height          =   675
            Left            =   5580
            TabIndex        =   10
            Top             =   1030
            Width           =   5100
         End
         Begin VB.CommandButton cmdIn_Bud6 
            Caption         =   "สืบค้นข้อมูลค่าเช่าและค่าใช้จ่ายเครื่องจักรกลที่ขอจำหน่าย"
            Height          =   675
            Left            =   180
            TabIndex        =   4
            Top             =   2500
            Width           =   5100
         End
         Begin VB.CommandButton cmdIn_Bud5 
            Caption         =   "สืบค้นข้อมูลเครื่องจักรกลที่ขอจำหน่าย"
            Height          =   675
            Left            =   180
            TabIndex        =   2
            Top             =   1030
            Width           =   5100
         End
      End
      Begin VB.Frame frmEquipment 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   6735
         Left            =   690
         TabIndex        =   35
         Top             =   120
         Visible         =   0   'False
         Width           =   10875
         Begin VB.CommandButton cmdOut_Bud8 
            Caption         =   "เริ่ม / สิ้นสุด จัดทำบัญชีเครื่องจักรกลที่ควรจำหน่าย"
            Height          =   675
            Left            =   870
            TabIndex        =   37
            Top             =   1035
            Width           =   4560
         End
         Begin VB.CommandButton cmdOut_Bud4 
            Caption         =   "บันทึกวิธีจำหน่าย"
            Height          =   675
            Left            =   5670
            TabIndex        =   42
            Top             =   1035
            Width           =   4560
         End
         Begin VB.CommandButton cmdOut_Bud6 
            Caption         =   "บันทึกข้อมูลผลการขายทอดตลาด"
            Height          =   675
            Left            =   5670
            TabIndex        =   44
            Top             =   2730
            Width           =   4560
         End
         Begin VB.CommandButton cmdOut_Bud7 
            Caption         =   "บันทึกข้อมูลการจำหน่าย โดยวิธีอื่น"
            Height          =   675
            Left            =   5670
            TabIndex        =   45
            Top             =   3570
            Width           =   4560
         End
         Begin VB.CommandButton cmdOut_Bud3 
            Caption         =   "บันทึกอนุมัติ"
            Height          =   675
            Left            =   870
            TabIndex        =   41
            Top             =   4440
            Width           =   4560
         End
         Begin VB.CommandButton Command8 
            Caption         =   "กลับสู่เมนูก่อนหน้า"
            Height          =   495
            Left            =   8580
            TabIndex        =   46
            Top             =   5280
            Width           =   1995
         End
         Begin VB.CommandButton cmdOut_Bud2 
            Caption         =   "การตรวจสภาพเครื่องจักรกล เพื่อจำหน่าย"
            Height          =   675
            Left            =   870
            TabIndex        =   40
            Top             =   3570
            Width           =   4560
         End
         Begin VB.CommandButton cmdOut_Bud0 
            Caption         =   "บัญชีเครื่องจักรกล ที่ควรจำหน่าย"
            Height          =   675
            Left            =   870
            TabIndex        =   38
            Top             =   1890
            Width           =   4560
         End
         Begin VB.CommandButton cmdOut_Bud1 
            Caption         =   "ข้อมูลคณะกรรมการสอบหาข้อเท็จจริง"
            Height          =   675
            Left            =   870
            TabIndex        =   39
            Top             =   2730
            Width           =   4560
         End
         Begin VB.CommandButton cmdOut_Bud5 
            Caption         =   "ประกาศขายทอดตลาด"
            Height          =   675
            Left            =   5670
            TabIndex        =   43
            Top             =   1890
            Width           =   4560
         End
      End
      Begin VB.Frame fraPart 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   6855
         Left            =   -210
         TabIndex        =   20
         Top             =   -180
         Visible         =   0   'False
         Width           =   11010
         Begin VB.CommandButton cmdMaterial1 
            Caption         =   "บัญชีวัสดุเครื่องจักรกล ที่ควรจำหน่าย (จน.5)"
            Height          =   675
            Left            =   1710
            TabIndex        =   47
            Top             =   1170
            Width           =   3720
         End
         Begin VB.CommandButton cmdMaterial3 
            Caption         =   "การตรวจสอบวัสดุเครื่องจักรกล เพื่อจำหน่าย (จน.6)"
            Height          =   675
            Left            =   1710
            TabIndex        =   49
            Top             =   2655
            Width           =   3720
         End
         Begin VB.CommandButton cmdMaterial4 
            Caption         =   "บันทึกอนุมัติ"
            Height          =   675
            Left            =   1710
            TabIndex        =   50
            Top             =   3390
            Width           =   3720
         End
         Begin VB.CommandButton cmdMaterial6 
            Caption         =   "บันทึกข้อมูลผลการขายทอดตลาด"
            Height          =   675
            Left            =   5790
            TabIndex        =   53
            Top             =   2655
            Width           =   3705
         End
         Begin VB.CommandButton cmdMaterial7 
            Caption         =   "ประกาศขายทอดตลาด"
            Height          =   675
            Left            =   5790
            TabIndex        =   52
            Top             =   1920
            Width           =   3705
         End
         Begin VB.CommandButton cmdMaterial10 
            Caption         =   "บันทึกวิธีจำหน่าย"
            Height          =   675
            Left            =   5790
            TabIndex        =   51
            Top             =   1170
            Width           =   3720
         End
         Begin VB.CommandButton cmdMaterial2 
            Caption         =   "ข้อมูลคณะกรรมการสอบหาข้อเท็จจริง"
            Height          =   675
            Left            =   1710
            TabIndex        =   48
            Top             =   1920
            Width           =   3720
         End
         Begin VB.CommandButton cmdMaterial11 
            Caption         =   "บันทึกข้อมูลการจำหน่าย โดยวิธีอื่น"
            Height          =   675
            Left            =   5790
            TabIndex        =   54
            Top             =   3390
            Width           =   3705
         End
         Begin VB.CommandButton cmdFra3_Hide 
            Caption         =   "กลับสู่เมนูก่อนหน้า"
            Height          =   495
            Left            =   2565
            TabIndex        =   0
            Top             =   6255
            Width           =   1995
         End
      End
      Begin VB.Frame fraEquip 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   6735
         Left            =   570
         TabIndex        =   22
         Top             =   1020
         Visible         =   0   'False
         Width           =   10455
         Begin VB.CommandButton cmdIn_Bud4 
            Caption         =   "กำหนดจำนวนเท่าของอายุการใช้งาน"
            Height          =   675
            Left            =   930
            TabIndex        =   27
            Top             =   3915
            Width           =   4560
         End
         Begin VB.CommandButton cmdIn_Bud10 
            Caption         =   "บันทึกวิธีจำหน่าย"
            Height          =   675
            Left            =   5670
            TabIndex        =   31
            Top             =   2220
            Width           =   4560
         End
         Begin VB.CommandButton cmdIn_Bud11 
            Caption         =   "บันทึกข้อมูลผลการขายทอดตลาด"
            Height          =   675
            Left            =   5670
            TabIndex        =   33
            Top             =   3915
            Width           =   4560
         End
         Begin VB.CommandButton cmdIn_Bud12 
            Caption         =   "บันทึกข้อมูลการจำหน่าย โดยวิธีอื่น"
            Height          =   675
            Left            =   5640
            TabIndex        =   34
            Top             =   4740
            Width           =   4560
         End
         Begin VB.CommandButton cmdIn_Bud9 
            Caption         =   "บันทึกอนุมัติ"
            Height          =   675
            Left            =   5670
            TabIndex        =   30
            Top             =   1350
            Width           =   4560
         End
         Begin VB.CommandButton cmdIn_Bud7 
            Caption         =   "กำหนดครั้งที่พิจารณาเสนออนุมัติ"
            Height          =   675
            Left            =   930
            TabIndex        =   28
            Top             =   4740
            Width           =   4560
         End
         Begin VB.CommandButton cmdFra1_Hide 
            Caption         =   "กลับสู่เมนูก่อนหน้า"
            Height          =   495
            Left            =   7320
            TabIndex        =   36
            Top             =   6200
            Width           =   1995
         End
         Begin VB.CommandButton cmdIn_Bud3 
            Caption         =   "การตรวจสภาพเครื่องจักรกล เพื่อจำหน่าย (จน.2)"
            Height          =   675
            Left            =   930
            TabIndex        =   26
            Top             =   3045
            Width           =   4560
         End
         Begin VB.CommandButton cmdIn_Bud1 
            Caption         =   "บัญชีเครื่องจักรกลที่ควรจำหน่าย (จน.1)"
            Height          =   675
            Left            =   900
            TabIndex        =   24
            Top             =   1380
            Width           =   4560
         End
         Begin VB.CommandButton cmdIn_Bud2 
            Caption         =   "ข้อมูลคณะกรรมการสอบหาข้อเท็จจริง"
            Height          =   675
            Left            =   930
            TabIndex        =   25
            Top             =   2220
            Width           =   4560
         End
         Begin VB.CommandButton cmdIn_Bud13 
            Caption         =   "ประกาศขายทอดตลาด"
            Height          =   675
            Left            =   5670
            TabIndex        =   32
            Top             =   3045
            Width           =   4560
         End
         Begin VB.CommandButton cmdIn_Bud8 
            Caption         =   "พิจารณาเสนอ"
            Height          =   675
            Left            =   5700
            TabIndex        =   29
            Top             =   510
            Width           =   4560
         End
         Begin VB.CommandButton cmdIn_Bud0 
            Caption         =   "เริ่ม / สิ้นสุด จัดทำบัญชีเครื่องจักรกลที่ควรจำหน่าย (จน.1)"
            Height          =   675
            Left            =   930
            TabIndex        =   23
            Top             =   510
            Width           =   4560
         End
      End
      Begin VB.Shape ShapeMain 
         BackColor       =   &H00E0E0E0&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00000000&
         FillColor       =   &H00FFFFFF&
         FillStyle       =   0  'Solid
         Height          =   6885
         Left            =   90
         Top             =   90
         Width           =   11355
      End
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "ระบบบริหารเครื่องจักรกล"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   225
      Left            =   0
      TabIndex        =   18
      Top             =   0
      Width           =   3975
   End
   Begin VB.Image imgBorderRight 
      Height          =   8745
      Left            =   11970
      Stretch         =   -1  'True
      Top             =   390
      Width           =   150
   End
End
Attribute VB_Name = "frmMainMenu80"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmMainMenu80"
Private Const SCREEN_ID = "EMSM800"
Private Const TITLE_NAME = "เมนูหลัก"

Private Const FRAME_TOP = 100
Private Const FRAME_LEFT = 100
Private Const BUTT_FRA_LEFT = 700
Private Const BUTT_FRA_LEFT_CEN = 3187
Private Const BUTT_FRA_TOP = 800
Private Const BUTT_FRA_DUE_BUTT = 850
Private Const FRAME_WIDTH = 11200
Private Const IN_Bud = "ในเงินทุนหมุนเวียน"
Private Const OUT_Bud = "นอกเงินทุนหมุนเวียน"
Private Const SHAPE_LEFT = 0
Private Const SHAPE_WIDTH = 11710
Private Const SHAPE_TOP = 0
Private Const SHAPE_HEIGTH = 7250

Private mJN As String
Private mIn_Out As String
Private mJN_Type As String
Private mOBJECT_CODE As String

'################# จำหน่ายเครื่องจักร #################
Private Const CONST_EMSS801 = "EMSS801-"
Private Const CONST_EMSS802 = "EMSS802-"
Private Const CONST_EMSS803 = "EMSS803-"
Private Const CONST_EMSS804 = "EMSS804-"
Private Const CONST_EMSS807 = "EMSS807-"
Private Const CONST_EMSS808 = "EMSS808-"
Private Const CONST_EMSS810 = "EMSS810-"
Private Const CONST_EMSS840 = "EMSS840-"
Private Const CONST_EMSS852 = "EMSS852-"
Private Const CONST_EMSS853 = "EMSS853-"
Private Const CONST_EMSS842 = "EMSS842-"
Private Const CONST_EMSS858 = "EMSS858-"
Private Const CONST_EMSS866 = "EMSS866-"
'#######################################################

'################# จำหน่ายพัสดุ #################
Private Const CONST_EMSS817 = "EMSS817-"
Private Const CONST_EMSS818 = "EMSS818-"
Private Const CONST_EMSS824 = "EMSS824-"
Private Const CONST_EMSS854 = "EMSS854-"
Private Const CONST_EMSS855 = "EMSS855-"
Private Const CONST_EMSS859 = "EMSS859-"
Private Const CONST_EMSS860 = "EMSS860-"
Private Const CONST_EMSS863 = "EMSS863-"
'#######################################################

'################# เมนูสืบค้นข้อมูล #################
Private Const CONST_EMSS833 = "EMSS833-"
Private Const CONST_EMSS805 = "EMSS805-"
Private Const CONST_EMSS806 = "EMSS806-"
Private Const CONST_EMSS837 = "EMSS837-"
Private Const CONST_EMSS838 = "EMSS838-"
Private Const CONST_EMSS839 = "EMSS839-"
Private Const CONST_EMSS812 = "EMSS812-"
Private Const CONST_EMSS835 = "EMSS835-"
Private Const CONST_EMSS836 = "EMSS836-"
Private Const CONST_EMSS825 = "EMSS825-"
Private Const CONST_EMSS864 = "EMSS864-"
Private Const CONST_EMSS865 = "EMSS865-"
Private Const CONST_EMSS867 = "EMSS867-"
Private Const CONST_EMSS868 = "EMSS868-"
'#######################################################


Public Property Let gOBJECT_CODE(pData As String)
      mOBJECT_CODE = pData
End Property

Public Property Let pJN(pData As String)
      mJN = pData
End Property

Public Property Get pJN() As String
     pJN = mJN
End Property

Public Property Let pIn_Out(pData As String)
      mIn_Out = pData
End Property

Public Property Get pIn_Out() As String
      pIn_Out = mIn_Out
End Property

Public Property Let JN_Type(pData As String)
      mJN_Type = pData
End Property
Public Property Get JN_Type() As String
      JN_Type = mJN_Type
End Property

Private Sub cmdFra1_Hide_Click()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFra1_Hide_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdFra1_Hide_Click", gErrhandler.LastErrMsg
End Sub



Private Sub cmdFra3_Hide_Click()
On Error GoTo ErrHandle

   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFra3_Hide_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdFra3_Hide_Click", gErrhandler.LastErrMsg
End Sub



Private Sub cmdFraQ_Hide_Click()
On Error GoTo ErrHandle

   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFraQ_Hide_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdFraQ_Hide_Click", gErrhandler.LastErrMsg
End Sub

Sub ShowFrameEquip()
On Error GoTo ErrHandle
      
    
    fraPart.Visible = False
    fraQuery.Visible = False
    frmEquipment.Visible = False
    'fraEquip.Top = FRAME_TOP
    'fraEquip.Width = FRAME_WIDTH - 500: fraEquip.Left = FRAME_LEFT + 300
    
    fraEquip.Height = ShapeMain.Height - 150
    fraEquip.Width = ShapeMain.Width - 200
    fraEquip.left = ShapeMain.left + 100
    fraEquip.Top = ShapeMain.Top + 100
    
'#################################  FRAM fraEquip   เครื่องจักรกล #############################3
    
'    cmdIn_Bud1.Top = BUTT_FRA_TOP - 100: cmdIn_Bud9.Top = BUTT_FRA_TOP - 100
'    cmdIn_Bud2.Top = cmdIn_Bud1.Top + BUTT_FRA_DUE_BUTT: cmdIn_Bud10.Top = cmdIn_Bud9.Top + BUTT_FRA_DUE_BUTT
'    cmdIn_Bud3.Top = cmdIn_Bud2.Top + BUTT_FRA_DUE_BUTT: cmdIn_Bud13.Top = cmdIn_Bud10.Top + BUTT_FRA_DUE_BUTT
'    cmdIn_Bud4.Top = cmdIn_Bud3.Top + BUTT_FRA_DUE_BUTT: cmdIn_Bud11.Top = cmdIn_Bud13.Top + BUTT_FRA_DUE_BUTT
'    cmdIn_Bud7.Top = cmdIn_Bud4.Top + BUTT_FRA_DUE_BUTT: cmdIn_Bud12.Top = cmdIn_Bud11.Top + BUTT_FRA_DUE_BUTT
'    cmdIn_Bud8.Top = cmdIn_Bud7.Top + BUTT_FRA_DUE_BUTT
'
'    cmdIn_Bud1.Left = BUTT_FRA_LEFT: cmdIn_Bud2.Left = BUTT_FRA_LEFT
'    cmdIn_Bud3.Left = BUTT_FRA_LEFT: cmdIn_Bud4.Left = BUTT_FRA_LEFT
'    cmdIn_Bud7.Left = BUTT_FRA_LEFT: cmdIn_Bud8.Left = BUTT_FRA_LEFT
'
'    cmdIn_Bud9.Left = BUTT_FRA_LEFT + 5000: cmdIn_Bud10.Left = BUTT_FRA_LEFT + 5000
'    cmdIn_Bud13.Left = BUTT_FRA_LEFT + 5000: cmdIn_Bud11.Left = BUTT_FRA_LEFT + 5000
'    cmdIn_Bud12.Left = BUTT_FRA_LEFT + 5000
    
    
    cmdFra1_Hide.Top = fraEquip.Height - 800
    cmdFra1_Hide.left = fraEquip.Width - 2500
    
    fraEquip.Visible = True
    

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowFrameEquip")
   Err.Raise gErrhandler.LastErrNo, "ShowFrameEquip", gErrhandler.LastErrMsg
End Sub

Sub ShowFrameEquipment()
On Error GoTo ErrHandle
      
    
    fraPart.Visible = False
    fraQuery.Visible = False
    fraEquip.Visible = False
    'fraEquip.Top = FRAME_TOP
    'fraEquip.Width = FRAME_WIDTH - 500: fraEquip.Left = FRAME_LEFT + 300
    
    frmEquipment.Height = ShapeMain.Height - 150
    frmEquipment.Width = ShapeMain.Width - 200
    frmEquipment.left = ShapeMain.left + 100
    frmEquipment.Top = ShapeMain.Top + 100
    
'#################################  FRAM fraEquipment   เครื่องจักรกล #############################3
    Command8.Top = fraEquip.Height - 800
    Command8.left = fraEquip.Width - 2500
    
    frmEquipment.Visible = True
    

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowFrameEquip")
   Err.Raise gErrhandler.LastErrNo, "ShowFrameEquip", gErrhandler.LastErrMsg
End Sub
Private Sub cmdIn_Bud1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      
    frmEMSS801.gOBJECT_CODE = CONST_EMSS801 & gCurrBudgetEquipType
    Call Openform_Child(frmEMSS801, frmMain.hwnd, True)
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_Bud1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIn_Bud13_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
    
   frmEMSS852.gOBJECT_CODE = CONST_EMSS852 & gCurrBudgetEquipType
   Call Openform_Child(frmEMSS852, frmMain.hwnd, True)
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_Bud13_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIn_Bud12_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      
    frmEMSS842.gOBJECT_CODE = CONST_EMSS842 & gCurrBudgetEquipType
    Call Openform_Child(frmEMSS842, frmMain.hwnd, True)
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_Bud12_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIn_Bud10_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
'    frmEMSS840.gOUT = "IN"
    frmEMSS840.gOBJECT_CODE = CONST_EMSS840 & gCurrBudgetEquipType
    Call Openform_Child(frmEMSS840, frmMain.hwnd, True)
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_Bud10_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIn_Bud11_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   frmEMSS853.gOBJECT_CODE = CONST_EMSS853 & gCurrBudgetEquipType
   Call Openform_Child(frmEMSS853, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_Bud11_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIn_Bud2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

    pJN = "JN1"
    frmEMSS802.gOBJECT_CODE = CONST_EMSS802 & gCurrBudgetEquipType
    Call Openform_Child(frmEMSS802, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_Bud2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIn_Bud3_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      
    frmEMSS803.gOBJECT_CODE = CONST_EMSS803 & gCurrBudgetEquipType
    Call Openform_Child(frmEMSS803, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_Bud3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIn_Bud4_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   frmEMSS804.gOBJECT_CODE = CONST_EMSS804 & gCurrBudgetEquipType
   Call Openform_Child(frmEMSS804, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_Bud4_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIn_Bud5_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS805, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_Bud5_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIn_Bud6_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS806, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_Bud6_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIn_Bud7_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   frmEMSS807.gOBJECT_CODE = CONST_EMSS807 & gCurrBudgetEquipType
   Call Openform_Child(frmEMSS807, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_Bud7_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIn_Bud8_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   frmEMSS808.gOBJECT_CODE = CONST_EMSS808 & gCurrBudgetEquipType
   Call Openform_Child(frmEMSS808, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_Bud8_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIn_Bud9_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   frmEMSS810.gOBJECT_CODE = CONST_EMSS810 & gCurrBudgetEquipType
   Call Openform_Child(frmEMSS810, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_Bud9_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowFramPart()
On Error GoTo ErrHandle
    
    
    fraEquip.Visible = False
    fraQuery.Visible = False
   frmEquipment.Visible = False
    fraPart.Height = ShapeMain.Height - 200
    fraPart.Width = ShapeMain.Width - 200
    fraPart.left = ShapeMain.left + 100
    fraPart.Top = ShapeMain.Top + 100
    
    cmdMaterial3.Width = cmdMaterial1.Width: cmdMaterial3.Height = cmdMaterial1.Height
    cmdMaterial4.Width = cmdMaterial1.Width: cmdMaterial4.Height = cmdMaterial1.Height
    cmdMaterial7.Width = cmdMaterial1.Width: cmdMaterial7.Height = cmdMaterial1.Height
    cmdMaterial6.Width = cmdMaterial1.Width: cmdMaterial6.Height = cmdMaterial1.Height
    
    cmdFra3_Hide.Top = fraPart.Height - 800
    cmdFra3_Hide.left = fraPart.Width - 2500
    fraPart.Visible = True
  
    'show label ในหรือนอก เงินทุน
    pIn_Out = IN_Bud
     pJN = "จน. 5"

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowFramPart")
   Err.Raise gErrhandler.LastErrNo, "ShowFramPart", gErrhandler.LastErrMsg
End Sub


Private Sub cmdMaterial1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   pIn_Out = IN_Bud
   frmEMSS817.gOBJECT_CODE = CONST_EMSS817 & gCurrBudgetEquipType
   Call Openform_Child(frmEMSS817, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMaterial10_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   pIn_Out = IN_Bud
   frmEMSS860.gOBJECT_CODE = CONST_EMSS860 & gCurrBudgetEquipType
   Call Openform_Child(frmEMSS860, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMaterial11_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

      pIn_Out = IN_Bud
      frmEMSS863.gOBJECT_CODE = CONST_EMSS863 & gCurrBudgetEquipType
      Call Openform_Child(frmEMSS863, frmMain.hwnd, True)
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial6_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMaterial2_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   pIn_Out = IN_Bud
   frmEMSS859.gOBJECT_CODE = CONST_EMSS859 & gCurrBudgetEquipType
   Call Openform_Child(frmEMSS859, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMaterial3_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

    pIn_Out = IN_Bud
    frmEMSS818.gOBJECT_CODE = CONST_EMSS818 & gCurrBudgetEquipType
    Call Openform_Child(frmEMSS818, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMaterial4_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

      pIn_Out = IN_Bud
      frmEMSS824.gOBJECT_CODE = CONST_EMSS824 & gCurrBudgetEquipType
      Call Openform_Child(frmEMSS824, frmMain.hwnd, True)
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial4_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMaterial6_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

      pIn_Out = IN_Bud
      frmEMSS855.gOBJECT_CODE = CONST_EMSS855 & gCurrBudgetEquipType
      Call Openform_Child(frmEMSS855, frmMain.hwnd, True)
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial6_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub ShowFrameQuery()
On Error GoTo ErrHandle
    fraEquip.Visible = False
    fraPart.Visible = False
    frmEquipment.Visible = False
    fraQuery.Height = ShapeMain.Height - 200
    fraQuery.Width = ShapeMain.Width - 200
    fraQuery.left = ShapeMain.left + 100
    fraQuery.Top = ShapeMain.Top + 100
    cmdQuery2.Width = cmdQuery1.Width: cmdQuery2.Height = cmdQuery1.Height
    cmdQuery3.Width = cmdQuery1.Width: cmdQuery3.Height = cmdQuery1.Height
    cmdQuery4.Width = cmdQuery1.Width: cmdQuery4.Height = cmdQuery1.Height
    cmdQuery5.Width = cmdQuery1.Width: cmdQuery5.Height = cmdQuery1.Height
    cmdQuery6.Width = cmdQuery1.Width: cmdQuery6.Height = cmdQuery1.Height
    cmdQuery7.Width = cmdQuery1.Width: cmdQuery7.Height = cmdQuery1.Height
    cmdQuery8.Width = cmdQuery1.Width: cmdQuery8.Height = cmdQuery1.Height
    cmdQuery9.Width = cmdQuery1.Width: cmdQuery9.Height = cmdQuery1.Height
    cmdQuery10.Width = cmdQuery1.Width: cmdQuery10.Height = cmdQuery1.Height
    cmdQuery11.Width = cmdQuery1.Width: cmdQuery11.Height = cmdQuery1.Height
    cmdQuery12.Width = cmdQuery1.Width: cmdQuery12.Height = cmdQuery1.Height
    cmdQuery13.Width = cmdQuery1.Width: cmdQuery13.Height = cmdQuery1.Height
    cmdQuery14.Width = cmdQuery1.Width: cmdQuery14.Height = cmdQuery1.Height
    cmdIn_Bud5.Width = cmdQuery1.Width: cmdIn_Bud5.Height = cmdQuery1.Height
    cmdIn_Bud6.Width = cmdQuery1.Width: cmdIn_Bud6.Height = cmdQuery1.Height

    cmdQuery1.left = BUTT_FRA_LEFT - 150
    cmdIn_Bud5.left = cmdQuery1.left
    cmdIn_Bud6.left = cmdQuery1.left
    cmdQuery4.left = cmdQuery1.left
    cmdQuery5.left = cmdQuery1.left
    cmdQuery6.left = cmdQuery1.left
    cmdQuery7.left = cmdQuery1.left
    cmdQuery9.left = cmdQuery1.left
    
    cmdQuery11.left = BUTT_FRA_LEFT + 5300
    cmdQuery8.left = cmdQuery11.left
    cmdQuery2.left = cmdQuery11.left
    cmdQuery3.left = cmdQuery11.left
    cmdQuery10.left = cmdQuery11.left
    cmdQuery12.left = cmdQuery11.left
    cmdQuery13.left = cmdQuery11.left
    cmdQuery14.left = cmdQuery11.left
    
    cmdFraQ_Hide.Top = fraQuery.Height - 800
    cmdFraQ_Hide.left = fraQuery.Width - 2400
    
    frmMain.lblScreenName.Caption = "เมนู สืบค้นข้อมูล(ในเงินทุนฯ)"
    fraQuery.Visible = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowFrameQuery")
   Err.Raise gErrhandler.LastErrNo, "ShowFrameQuery", gErrhandler.LastErrMsg
End Sub
Private Sub ShowFrameQueryOld()
On Error GoTo ErrHandle
    fraEquip.Visible = False
    fraPart.Visible = False
     frmEquipment.Visible = False
    fraQuery.Height = ShapeMain.Height - 200
    fraQuery.Width = ShapeMain.Width - 200
    fraQuery.left = ShapeMain.left + 100
    fraQuery.Top = ShapeMain.Top + 100
    cmdQuery2.Width = cmdQuery1.Width: cmdQuery2.Height = cmdQuery1.Height
   ' cmdQuery3.Width = cmdQuery1.Width: cmdQuery3.Height = cmdQuery1.Height
    cmdQuery4.Width = cmdQuery1.Width: cmdQuery4.Height = cmdQuery1.Height
    cmdQuery5.Width = cmdQuery1.Width: cmdQuery5.Height = cmdQuery1.Height
    cmdQuery6.Width = cmdQuery1.Width: cmdQuery6.Height = cmdQuery1.Height
    cmdQuery11.Width = cmdQuery1.Width: cmdQuery11.Height = cmdQuery1.Height
'    Command17.Width = cmdQuery1.Width: Command17.Height = cmdQuery1.Height
    cmdQuery7.Width = cmdQuery1.Width: cmdQuery7.Height = cmdQuery1.Height
    cmdIn_Bud5.Width = cmdQuery1.Width: cmdIn_Bud6.Width = cmdQuery1.Width
    cmdQuery8.Width = cmdQuery1.Width: cmdQuery3.Width = cmdQuery1.Width
    cmdQuery9.Width = cmdQuery1.Width: cmdQuery10.Width = cmdQuery1.Width
    cmdQuery8.Height = cmdQuery1.Height
    cmdQuery9.Height = cmdQuery1.Height: cmdQuery10.Height = cmdQuery1.Height
'    Command2.Width = cmdQuery1.Width
'    Command3.Width = cmdQuery1.Width

        cmdQuery1.Top = 500 - 100: cmdQuery2.Top = 500 - 100
'    cmdQuery1.Top = BUTT_FRA_TOP - 100: cmdQuery2.Top = BUTT_FRA_TOP - 100
    cmdIn_Bud5.Top = cmdQuery2.Top + BUTT_FRA_DUE_BUTT
    cmdQuery3.Top = cmdIn_Bud5.Top
    'cmdIn_Bud5.Top = cmdQuery1.Top + BUTT_FRA_DUE_BUTT: cmdQuery3.Top = cmdQuery2.Top + BUTT_FRA_DUE_BUTT
    cmdIn_Bud6.Top = cmdIn_Bud5.Top + BUTT_FRA_DUE_BUTT
    cmdQuery8.Top = cmdIn_Bud6.Top
'    Command1.Top = cmdIn_Bud5.Top + BUTT_FRA_DUE_BUTT
'    cmdIn_Bud6.Top = cmdIn_Bud5.Top + BUTT_FRA_DUE_BUTT: cmdMaterial5.Top = cmdQuery3.Top + BUTT_FRA_DUE_BUTT
    cmdQuery4.Top = cmdIn_Bud6.Top + BUTT_FRA_DUE_BUTT
'    Command2.Top = cmdIn_Bud6.Top + BUTT_FRA_DUE_BUTT
    cmdQuery5.Top = cmdQuery4.Top + BUTT_FRA_DUE_BUTT
'    Command3.Top = cmdQuery4.Top + BUTT_FRA_DUE_BUTT
    cmdQuery6.Top = cmdQuery5.Top + BUTT_FRA_DUE_BUTT
    cmdQuery11.Top = cmdQuery6.Top
    cmdQuery7.Top = cmdQuery6.Top + BUTT_FRA_DUE_BUTT
    
    cmdQuery9.Top = cmdQuery4.Top
    cmdQuery10.Top = cmdQuery5.Top
'        Command17.Top = cmdQuery6.Top
    cmdQuery1.left = BUTT_FRA_LEFT - 150: cmdQuery4.left = BUTT_FRA_LEFT - 150
    cmdIn_Bud5.left = BUTT_FRA_LEFT - 150: cmdQuery5.left = BUTT_FRA_LEFT - 150
    cmdIn_Bud6.left = BUTT_FRA_LEFT - 150: cmdQuery6.left = BUTT_FRA_LEFT - 150
    cmdQuery7.left = BUTT_FRA_LEFT - 150
    
    cmdQuery2.left = BUTT_FRA_LEFT + 5000: cmdQuery3.left = cmdQuery2.left

    cmdQuery8.left = cmdQuery2.left
    cmdQuery9.left = cmdQuery2.left
    cmdQuery10.left = cmdQuery2.left
    cmdQuery11.left = cmdQuery2.left
'   Command1.Left = BUTT_FRA_LEFT + 5000
'   Command3.Left = BUTT_FRA_LEFT + 5000
'   Command2.Left = BUTT_FRA_LEFT + 5000
'        Command17.Left = BUTT_FRA_LEFT + 5000
        
'    cmdQuery1.Top = 400: cmdQuery2.Top = 400
'    cmdIn_Bud5.Top = cmdQuery1.Top + 800: cmdQuery3.Top = cmdQuery2.Top + 800
'    cmdIn_Bud6.Top = cmdIn_Bud5.Top + 800: cmdMaterial5.Top = cmdQuery3.Top + 800
'    cmdQuery4.Top = cmdIn_Bud6.Top + 800
'    cmdQuery5.Top = cmdQuery4.Top + 800
'    cmdQuery6.Top = cmdQuery5.Top + 800
'    cmdQuery7.Top = cmdQuery6.Top + 800
'
'
'    cmdQuery1.Left = BUTT_FRA_LEFT_CEN
'    cmdQuery2.Left = 5595
'    cmdQuery3.Left = 5595
'    cmdMaterial5.Left = 5595
'    cmdIn_Bud5.Left = BUTT_FRA_LEFT_CEN
'    cmdIn_Bud6.Left = BUTT_FRA_LEFT_CEN
'    cmdQuery4.Left = BUTT_FRA_LEFT_CEN
'    cmdQuery5.Left = BUTT_FRA_LEFT_CEN
'    cmdQuery6.Left = BUTT_FRA_LEFT_CEN
'    cmdQuery7.Left = BUTT_FRA_LEFT_CEN
    
    cmdFraQ_Hide.Top = fraQuery.Height - 800
    cmdFraQ_Hide.left = fraQuery.Width - 2500
    
    frmMain.lblScreenName.Caption = "เมนู สืบค้นข้อมูล(ในเงินทุนฯ)"
    fraQuery.Visible = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowFrameQuery")
   Err.Raise gErrhandler.LastErrNo, "ShowFrameQuery", gErrhandler.LastErrMsg
End Sub

Private Sub cmdMaterial7_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   pIn_Out = IN_Bud
   frmEMSS854.gOBJECT_CODE = CONST_EMSS854 & gCurrBudgetEquipType
   Call Openform_Child(frmEMSS854, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial7_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub cmdOut_Bud8_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   frmEMSS858.gOBJECT_CODE = CONST_EMSS858 & gCurrBudgetEquipType
   Call Openform_Child(frmEMSS858, frmMain.hwnd, True)
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOut_Bud8_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdQuery1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS833, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdQuery1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdQuery10_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call Openform_Child(frmEMSS865, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdQuery10_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdQuery11_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call Openform_Child(frmEMSS868, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdQuery10_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdQuery12_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call Openform_Child(frmEMSSD09, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdQuery12_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdQuery13_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call Openform_Child(frmEMSSD10, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdQuery13_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdQuery14_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call Openform_Child(frmEMSSD11, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdQuery14_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdQuery2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call Openform_Child(frmEMSS835, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdQuery2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdQuery3_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      pIn_Out = IN_Bud
      Call Openform_Child(frmEMSS825, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial5_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdQuery4_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call Openform_Child(frmEMSS837, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdQuery4_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdQuery5_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call Openform_Child(frmEMSS838, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdQuery5_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdQuery6_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS839, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdQuery6_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdQuery7_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS812, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdQuery7_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'Private Sub Command1_Click()
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'     Call Openform_Child(frmEMSS863, frmMain.hwnd, True)
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial5_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub Command10_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
'    frmEMSS840.gOUT = "PRICE"
    frmEMSS840.gOBJECT_CODE = CONST_EMSS840 & gCurrBudgetEquipType
    Call Openform_Child(frmEMSS840, frmMain.hwnd, True)
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_Bud10_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdOut_Bud3_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   frmEMSS866.gOBJECT_CODE = CONST_EMSS866 & gCurrBudgetEquipType
   Call Openform_Child(frmEMSS866, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOut_Bud3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOut_Bud7_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      
'    frmEMSS868.gOBJECT_CODE = CONST_EMSS842 & gCurrBudgetEquipType
   frmEMSS842.gOBJECT_CODE = CONST_EMSS842 & gCurrBudgetEquipType
    Call Openform_Child(frmEMSS842, frmMain.hwnd, True)
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOut_Bud7_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOut_Bud6_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
'   frmEMSS853.gOUT = "OUT"
   frmEMSS853.gOBJECT_CODE = CONST_EMSS853 & gCurrBudgetEquipType
   Call Openform_Child(frmEMSS853, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOut_Bud6_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOut_Bud4_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If JN_Type = gE8_TYPE_PART & gCurrBudgetEquipType Then
'   frmEMSS840.gOUT = "PRICE"
   Else
'    frmEMSS840.gOUT = "OUT"
    End If
    frmEMSS840.gOBJECT_CODE = CONST_EMSS840 & gCurrBudgetEquipType
    Call Openform_Child(frmEMSS840, frmMain.hwnd, True)
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOut_Bud4_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Command15_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
'*'KACHANBADIN 03/11/2553 : แยกเงินทุนนอก ในมี frm ที่ยังไม่ได้เพิ่มเข้ามา
'    pJN = "JN1"
'    frmEMSS859.gOBJECT_CODE = CONST_EMSS802 & gCurrBudgetEquipType
'    Call Openform_Child(frmEMSS859, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_Bud2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Command16_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
'*'KACHANBADIN 03/11/2553 : แยกเงินทุน นอก ใน มี frm ที่ยังไม่ได้เพิ่มเข้ามา
'    frmEMSS868.gOBJECT_CODE = CONST_EMSS842 & gCurrBudgetEquipType
'    Call Openform_Child(frmEMSS868, frmMain.hwnd, True)
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_Bud12_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Command17_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   '*'KACHANBADIN 03/11/2553 : แยกเงินทุน นอก ใน มี frm ที่ยังไม่ได้เพิ่มเข้ามา
'     Call Openform_Child(frmEMSS867, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial5_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Command2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   '*'KACHANBADIN 03/11/2553 : แยกเงินทุน นอก ใน มี frm ที่ยังไม่ได้เพิ่มเข้ามา
'     Call Openform_Child(frmEMSS864, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial5_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Command3_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   '*'KACHANBADIN 03/11/2553 : แยกเงินทุน นอก ใน มี frm ที่ยังไม่ได้เพิ่มเข้ามา
'     Call Openform_Child(frmEMSS865, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial5_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdOut_Bud5_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   '*'KACHANBADIN 03/11/2553 : แยกเงินทุน นอก ใน เพิ่ม flag
'    frmEMSS852.gOUT = "OUT"
   frmEMSS852.gOBJECT_CODE = CONST_EMSS852 & gCurrBudgetEquipType
   Call Openform_Child(frmEMSS852, frmMain.hwnd, True)
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOut_Bud5_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOut_Bud1_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   pJN = "JN1"
   frmEMSS802.gOBJECT_CODE = CONST_EMSS802 & gCurrBudgetEquipType
   Call Openform_Child(frmEMSS802, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOut_Bud1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOut_Bud0_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   frmEMSS801.gOBJECT_CODE = CONST_EMSS801 & gCurrBudgetEquipType
    Call Openform_Child(frmEMSS801, frmMain.hwnd, True)
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOut_Bud0_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOut_Bud2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   frmEMSS803.gOBJECT_CODE = CONST_EMSS803 & gCurrBudgetEquipType
    Call Openform_Child(frmEMSS803, frmMain.hwnd, True)
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOut_Bud2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdQuery8_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call Openform_Child(frmEMSS867, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdQuery8_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdQuery9_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call Openform_Child(frmEMSS864, frmMain.hwnd, True)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdQuery9_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Command1_Click()

End Sub

Private Sub Command8_Click()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFra1_Hide_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdFra1_Hide_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdIn_Bud0_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   frmEMSS858.gOBJECT_CODE = CONST_EMSS858 & gCurrBudgetEquipType
   Call Openform_Child(frmEMSS858, frmMain.hwnd, True)
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_Bud0_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   If mJN_Type = gE8_TYPE_EQUIP & gCurrBudgetEquipType Then
      frmMain.lblScreenName.Caption = "เมนู การจำหน่ายเครื่องจักรกล"
   
   ElseIf mJN_Type = gE8_TYPE_PART & gCurrBudgetEquipType Then
      frmMain.lblScreenName.Caption = "เมนู การจำหน่ายวัสดุเครื่องจักรกล"
      
'      If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
'         cmdMaterial1.Caption = "บัญชีวัสดุเครื่องจักรกล ที่ควรจำหน่าย (จน.5)"
'         cmdMaterial3.Caption = "การตรวจสอบวัสดุเครื่องจักรกล เพื่อจำหน่าย (จน.6)"
'      Else
'         cmdMaterial1.Caption = "บัญชีวัสดุเครื่องจักรกล ที่ควรจำหน่าย"
'         cmdMaterial3.Caption = "การตรวจสอบวัสดุเครื่องจักรกล เพื่อจำหน่าย"
'      End If
      
   Else
      frmMain.lblScreenName.Caption = "สืบค้นข้อมูล"
   End If
   
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   Call HideMainMenu
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SET_UI()
On Error GoTo ErrHandle

ShapeMain.Top = SHAPE_TOP
ShapeMain.left = SHAPE_LEFT
ShapeMain.Width = SHAPE_WIDTH
ShapeMain.Height = SHAPE_HEIGTH
ShapeMain.BorderStyle = 0
frmEquipment.Height = SHAPE_HEIGTH - 100
fraEquip.Height = SHAPE_HEIGTH - 100
fraPart.Height = SHAPE_HEIGTH - 100
fraQuery.Height = SHAPE_HEIGTH - 100
fraMainMenu.BorderStyle = 0
frmEquipment.BorderStyle = 0
fraEquip.BorderStyle = 0
fraPart.BorderStyle = 0
fraQuery.BorderStyle = 0


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_UI")
   Err.Raise gErrhandler.LastErrNo, "SET_UI", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ControlPermission
   Call InitForm_Style(Me, , True)
   Call SET_UI
   
   If mJN_Type = gE8_TYPE_EQUIP & "B" Then
      Call ShowFrameEquipment
   ElseIf mJN_Type = gE8_TYPE_EQUIP & gCurrBudgetEquipType Then
      Call ShowFrameEquip
   ElseIf mJN_Type = gE8_TYPE_PART & gCurrBudgetEquipType Then
      Call ShowFramPart
   Else
    Call ShowFrameQuery
   End If
   
   frmEquipment.BackColor = COLOR_TAB_PANEL
   fraEquip.BackColor = COLOR_TAB_PANEL
   fraMainMenu.BackColor = COLOR_TAB_PANEL
   fraPart.BackColor = COLOR_TAB_PANEL
   fraQuery.BackColor = COLOR_TAB_PANEL
'   fraEquip.BorderStyle = 0
'   fraMainMenu.BorderStyle = 0
'   fraPart.BorderStyle = 0
'   fraQuery.BorderStyle = 0
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ControlPermission() As Boolean
On Error GoTo ErrHandle
   Me.tag = mOBJECT_CODE
 If mJN_Type = gE8_TYPE_EQUIP & gCurrBudgetEquipType Then
      '#### จำหน่ายเครื่องจักร #####
      cmdIn_Bud0.tag = CONST_EMSS858 & gCurrBudgetEquipType
      cmdIn_Bud1.tag = CONST_EMSS801 & gCurrBudgetEquipType
      cmdIn_Bud2.tag = CONST_EMSS802 & gCurrBudgetEquipType
      cmdIn_Bud3.tag = CONST_EMSS803 & gCurrBudgetEquipType
      cmdIn_Bud4.tag = CONST_EMSS804 & gCurrBudgetEquipType
      cmdIn_Bud7.tag = CONST_EMSS807 & gCurrBudgetEquipType
      cmdIn_Bud8.tag = CONST_EMSS808 & gCurrBudgetEquipType
      cmdIn_Bud9.tag = CONST_EMSS810 & gCurrBudgetEquipType
      cmdIn_Bud10.tag = CONST_EMSS840 & gCurrBudgetEquipType
      cmdIn_Bud13.tag = CONST_EMSS852 & gCurrBudgetEquipType
      cmdIn_Bud11.tag = CONST_EMSS853 & gCurrBudgetEquipType
      cmdIn_Bud12.tag = CONST_EMSS842 & gCurrBudgetEquipType
      
      cmdOut_Bud8.tag = CONST_EMSS858 & gCurrBudgetEquipType
      cmdOut_Bud0.tag = CONST_EMSS801 & gCurrBudgetEquipType
      cmdOut_Bud1.tag = CONST_EMSS802 & gCurrBudgetEquipType
      cmdOut_Bud2.tag = CONST_EMSS803 & gCurrBudgetEquipType
      cmdOut_Bud3.tag = CONST_EMSS866 & gCurrBudgetEquipType
      cmdOut_Bud4.tag = CONST_EMSS840 & gCurrBudgetEquipType
      cmdOut_Bud5.tag = CONST_EMSS852 & gCurrBudgetEquipType
      cmdOut_Bud6.tag = CONST_EMSS853 & gCurrBudgetEquipType
      cmdOut_Bud7.tag = CONST_EMSS842 & gCurrBudgetEquipType
      Call SetTagPermission(Me, SCREEN_ID & "-" & gCurrBudgetEquipType & "1", True)
ElseIf mJN_Type = gE8_TYPE_PART & gCurrBudgetEquipType Then
      '#### จำหน่ายพัสดุ #####
      cmdMaterial1.tag = CONST_EMSS817 & gCurrBudgetEquipType
      cmdMaterial2.tag = CONST_EMSS859 & gCurrBudgetEquipType
      cmdMaterial3.tag = CONST_EMSS818 & gCurrBudgetEquipType
      cmdMaterial4.tag = CONST_EMSS824 & gCurrBudgetEquipType
      cmdMaterial7.tag = CONST_EMSS854 & gCurrBudgetEquipType
      cmdMaterial6.tag = CONST_EMSS855 & gCurrBudgetEquipType
      cmdMaterial10.tag = CONST_EMSS860 & gCurrBudgetEquipType
      cmdMaterial11.tag = CONST_EMSS863 & gCurrBudgetEquipType
      Call SetTagPermission(Me, SCREEN_ID & "-" & gCurrBudgetEquipType & "2", True)
ElseIf mJN_Type = gE8_TYPE_QUERY & gCurrBudgetEquipType Then
      '#### สืบค้น #####
      cmdQuery1.tag = CONST_EMSS833 & gCurrBudgetEquipType
      cmdIn_Bud5.tag = CONST_EMSS805 & gCurrBudgetEquipType
      cmdIn_Bud6.tag = CONST_EMSS806 & gCurrBudgetEquipType
      cmdQuery4.tag = CONST_EMSS837 & gCurrBudgetEquipType
      cmdQuery5.tag = CONST_EMSS838 & gCurrBudgetEquipType
      cmdQuery6.tag = CONST_EMSS839 & gCurrBudgetEquipType
      cmdQuery7.tag = CONST_EMSS812 & gCurrBudgetEquipType
      cmdQuery2.tag = CONST_EMSS835 & gCurrBudgetEquipType
      cmdQuery3.tag = CONST_EMSS825 & gCurrBudgetEquipType
      cmdQuery8.tag = CONST_EMSS867 & gCurrBudgetEquipType
      cmdQuery8.Caption = "สืบค้นการจำหน่ายอะไหล่ที่บันทึกผลขายทอดตลาด" & vbCrLf & "ที่ยังไม่ตัดออกจากคงคลัง"
      cmdQuery9.tag = CONST_EMSS864 & gCurrBudgetEquipType
      cmdQuery10.tag = CONST_EMSS865 & gCurrBudgetEquipType
      cmdQuery11.tag = CONST_EMSS868 & gCurrBudgetEquipType
      If gCurrBudgetEquipType = "F" Then
            cmdQuery12.Visible = True
            cmdQuery13.Visible = True
            cmdQuery14.Visible = True
            cmdQuery12.tag = "EMSSD09"
            cmdQuery13.tag = "EMSSD10"
            cmdQuery14.tag = "EMSSD11"
      Else
            cmdQuery12.Visible = False
            cmdQuery13.Visible = False
            cmdQuery14.Visible = False
      End If
      Call SetTagPermission(Me, SCREEN_ID & "-" & gCurrBudgetEquipType & "3", True)
End If



BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
    If Not mLock Is Nothing Then Set mLock = Nothing
    Set frmMainMenu80 = Nothing
    Call ShowMainMenu
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub



