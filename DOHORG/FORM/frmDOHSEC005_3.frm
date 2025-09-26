VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmDOHSEC005_3 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "เลือกหน่วยงาน"
   ClientHeight    =   6780
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7320
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6780
   ScaleWidth      =   7320
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Command2 
      Appearance      =   0  'Flat
      Caption         =   "ยกเลิก"
      Height          =   360
      Left            =   3758
      MaskColor       =   &H80000012&
      TabIndex        =   2
      Top             =   6180
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton Command1 
      Appearance      =   0  'Flat
      Caption         =   "ตกลง"
      Height          =   360
      Left            =   2393
      MaskColor       =   &H80000012&
      TabIndex        =   1
      Top             =   6180
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin MSComctlLib.TreeView TreeView1 
      Height          =   5775
      Left            =   330
      TabIndex        =   0
      Top             =   225
      Width           =   6675
      _ExtentX        =   11774
      _ExtentY        =   10186
      _Version        =   393217
      LabelEdit       =   1
      LineStyle       =   1
      Style           =   7
      Appearance      =   1
   End
End
Attribute VB_Name = "frmDOHSEC005_3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click()
   Unload Me
End Sub

Private Sub Command2_Click()
   Unload Me
End Sub


Private Sub Form_Load()
   init_tree
End Sub

Private Sub init_tree()
Dim n As Node

   TreeView1.Nodes.Clear
   Set n = TreeView1.Nodes.Add(, , "root", "กรมทางหลวง")
   Set n = TreeView1.Nodes.Add("root", tvwChild, "root_lv1_1", "030 : กองการเงินและบัญชี")
   Set n = TreeView1.Nodes.Add("root", tvwChild, "root_lv1_2", "060 : กองสารสนเทศ")
   Set n = TreeView1.Nodes.Add("root", tvwChild, "root_lv1_3", "220 : สำนักบริหารบำรุงทาง")
   Set n = TreeView1.Nodes.Add("root", tvwChild, "root_lv1_4", "240 : สำนักเครื่องกลและสื่อสาร")
   Set n = TreeView1.Nodes.Add("root", tvwChild, "root_lv1_5", "520 : สำนักทางหลวงที่ 1")
   Set n = TreeView1.Nodes.Add("root_lv1_5", tvwChild, "root_lv1_5_lv2_1", "521: แขวงฯเชียงใหม่ที่ 1")
   Set n = TreeView1.Nodes.Add("root_lv1_5", tvwChild, "root_lv1_5_lv2_2", "522 : แขวงฯเชียงใหม่ที่ 2       ")
   Set n = TreeView1.Nodes.Add("root_lv1_5", tvwChild, "root_lv1_5_lv2_3", "523 : แขวงฯลำปาง                ")
   Set n = TreeView1.Nodes.Add("root_lv1_5", tvwChild, "root_lv1_5_lv2_4", "524 : แขวงฯลำพูน                ")
   Set n = TreeView1.Nodes.Add("root_lv1_5", tvwChild, "root_lv1_5_lv2_5", "526 : แขวงฯแม่ฮองสอน            ")
   Set n = TreeView1.Nodes.Add("root_lv1_5", tvwChild, "root_lv1_5_lv2_6", "527 : แขวงฯเชียงใหม่ที่ 3       ")
   Set n = TreeView1.Nodes.Add("root_lv1_5", tvwChild, "root_lv1_5_lv2_7", "528 : สำนักงานบำรุงทางลำปางที่ 2")
   Set n = TreeView1.Nodes.Add("root", tvwChild, "root_lv1_6", "151 : ศูนย์สร้างทางลำปาง                    ")
   Set n = TreeView1.Nodes.Add("root", tvwChild, "root_lv1_7", "152 : ศูนย์สร้างทางตาก                      ")
   Set n = TreeView1.Nodes.Add("root", tvwChild, "root_lv1_8", "718 : ศูนย์สร้างและบูรณะสะพานที่ 1 (พิจิตร) ")
   Set n = TreeView1.Nodes.Add("root", tvwChild, "root_lv1_9", "719 : ศูนย์สร้างและบูรณะสะพานที่ 2 (ขอนแก่น)")
   n.EnsureVisible
End Sub







Private Sub Form_Unload(Cancel As Integer)
   Set frmDOHSEC005_3 = Nothing
End Sub


