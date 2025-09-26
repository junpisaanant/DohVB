VERSION 5.00
Begin VB.Form frmMainMenu 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7095
   ClientLeft      =   105
   ClientTop       =   105
   ClientWidth     =   11700
   LinkTopic       =   "Form1"
   ScaleHeight     =   7095
   ScaleWidth      =   11700
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraQuery 
      BackColor       =   &H00FFFFFF&
      Height          =   6990
      Left            =   1125
      TabIndex        =   49
      Top             =   0
      Visible         =   0   'False
      Width           =   4470
      Begin VB.CommandButton cmdQuery8 
         Caption         =   "สืบค้นความคืบหน้าในการแทงจำหน่ายเครื่องจักรกลฯ"
         Height          =   675
         Left            =   675
         TabIndex        =   61
         Top             =   5040
         Width           =   5010
      End
      Begin VB.CommandButton cmdQuery7 
         Caption         =   "สืบค้น ค่าเช่ารวม,ค่าใช้จ่ายรวม, มิเตอร์สะสม ของเครื่องจักรตลอดอายุ"
         Height          =   675
         Left            =   315
         TabIndex        =   57
         Top             =   4320
         Width           =   5010
      End
      Begin VB.CommandButton cmdQuery6 
         Caption         =   "สืบค้นสถานะการจำหน่ายเครื่องจักรฯ "
         Height          =   675
         Left            =   315
         TabIndex        =   56
         Top             =   3600
         Width           =   5010
      End
      Begin VB.CommandButton cmdQuery5 
         Caption         =   "สืบค้นสรุปค่าเสื่อมของเครื่องจักรแต่ละรายการ"
         Height          =   675
         Left            =   315
         TabIndex        =   55
         Top             =   2880
         Width           =   5010
      End
      Begin VB.CommandButton cmdQuery4 
         Caption         =   "สืบค้นข้อมูลบัญชีพัสดุอื่นๆ  เพื่อจำหน่าย (จน.6) "
         Height          =   675
         Left            =   315
         TabIndex        =   54
         Top             =   2160
         Width           =   5010
      End
      Begin VB.CommandButton cmdQuery3 
         Caption         =   "สืบค้นข้อมูลบัญชีพัสดุอื่นๆ  ที่ควรจำหน่าย (จน.5) "
         Height          =   675
         Left            =   315
         TabIndex        =   53
         Top             =   1440
         Width           =   5010
      End
      Begin VB.CommandButton cmdQuery1 
         Caption         =   "สืบค้นเครื่องจักรกลที่ควรจำหน่าย ตามรายงานครุภัณฑ์ ประจำปี"
         Height          =   675
         Left            =   360
         TabIndex        =   52
         Top             =   720
         Width           =   5010
      End
      Begin VB.CommandButton cmdQuery2 
         Caption         =   "สืบค้นข้อมูลตรวจสอบสภาพเครื่องจักร(จน.2)"
         Height          =   675
         Left            =   360
         TabIndex        =   51
         Top             =   6030
         Visible         =   0   'False
         Width           =   5010
      End
      Begin VB.CommandButton cmdFraQ_Hide 
         Caption         =   "กลับสู่เมนูก่อนหน้า"
         Height          =   495
         Left            =   2385
         TabIndex        =   50
         Top             =   6345
         Width           =   1995
      End
   End
   Begin VB.Frame fraMaster 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ข้อมูลหลัก"
      Height          =   6990
      Left            =   8865
      TabIndex        =   25
      Top             =   0
      Visible         =   0   'False
      Width           =   4470
      Begin VB.CommandButton cmdMas5 
         Caption         =   "ข้อมูลเหตุผลการระงับ"
         Height          =   675
         Left            =   405
         TabIndex        =   67
         Top             =   4545
         Width           =   3660
      End
      Begin VB.CommandButton cmdMas4 
         Caption         =   "ข้อมูลเหตุผลการจำหน่าย"
         Height          =   675
         Left            =   360
         TabIndex        =   66
         Top             =   3645
         Width           =   3660
      End
      Begin VB.CommandButton cmdMas3 
         Caption         =   "ข้อมูลวิธีจำหน่ายเครื่องจักรฯ"
         Height          =   675
         Left            =   360
         TabIndex        =   65
         Top             =   2745
         Width           =   3660
      End
      Begin VB.CommandButton cmdMas1 
         Caption         =   "ข้อมูลดัชนีราคาผู้บริโภค"
         Height          =   675
         Left            =   360
         TabIndex        =   28
         Top             =   1035
         Width           =   3660
      End
      Begin VB.CommandButton cmdMas2 
         Caption         =   "ข้อมูลหลักเกณฑ์การพิจารณาดัชนี แบบจน.2 (จน.4)"
         Height          =   675
         Left            =   360
         TabIndex        =   27
         Top             =   1890
         Width           =   3660
      End
      Begin VB.CommandButton cmdFra4_Hide 
         Caption         =   "กลับสู่เมนูก่อนหน้า"
         Height          =   495
         Left            =   2385
         TabIndex        =   26
         Top             =   6345
         Width           =   1995
      End
   End
   Begin VB.Frame fraMaterial 
      BackColor       =   &H00FFFFFF&
      Height          =   6990
      Left            =   1035
      TabIndex        =   8
      Top             =   45
      Visible         =   0   'False
      Width           =   4875
      Begin VB.Frame fraMaterial_In 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "การจำหน่ายพัสดุอื่นๆ ในเงินทุนหมุนเวียน"
         Height          =   5955
         Left            =   2250
         TabIndex        =   42
         Top             =   360
         Width           =   4470
         Begin VB.CommandButton cmdMaterial1_In 
            Caption         =   "บัญชีพัสดุอื่น ๆ ที่ควรจำหน่าย (จน.5)"
            Height          =   675
            Left            =   450
            TabIndex        =   48
            Top             =   675
            Width           =   3660
         End
         Begin VB.CommandButton cmdMaterial3_In 
            Caption         =   "การตรวจพัสดุอื่น ๆ เพื่อจำหน่าย (จน.6)"
            Height          =   675
            Left            =   450
            TabIndex        =   47
            Top             =   2385
            Width           =   3660
         End
         Begin VB.CommandButton cmdMaterial2_In 
            Caption         =   "ข้อมูลคณะกรรมการสอบหาข้อเท็จจริง"
            Height          =   675
            Left            =   450
            TabIndex        =   46
            Top             =   1530
            Width           =   3660
         End
         Begin VB.CommandButton cmdMaterial4_In 
            Caption         =   "บันทึกอนุมัติ"
            Height          =   675
            Left            =   450
            TabIndex        =   45
            Top             =   3240
            Width           =   3660
         End
         Begin VB.CommandButton cmdMaterial6_In 
            Caption         =   "บันทึกข้อมูลขายทอดตลาด"
            Height          =   675
            Left            =   405
            TabIndex        =   44
            Top             =   4950
            Width           =   3705
         End
         Begin VB.CommandButton cmdMaterial5_In 
            Caption         =   "ความคืบหน้าในการแทงจำหน่ายเครื่องจักรกลฯ"
            Height          =   675
            Left            =   405
            TabIndex        =   43
            Top             =   4095
            Width           =   3705
         End
         Begin VB.Label Label1 
            Caption         =   "in"
            Height          =   465
            Left            =   90
            TabIndex        =   59
            Top             =   1035
            Visible         =   0   'False
            Width           =   375
         End
      End
      Begin VB.Frame fraMaterial_Out 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "การจำหน่ายพัสดุอื่นๆ นอกเงินทุนหมุนเวียน"
         Height          =   5955
         Left            =   45
         TabIndex        =   29
         Top             =   360
         Width           =   4425
         Begin VB.CommandButton cmdMaterial1_Out 
            Caption         =   "บัญชีพัสดุอื่น ๆ ที่ควรจำหน่าย (จน.5)"
            Height          =   675
            Left            =   405
            TabIndex        =   35
            Top             =   675
            Width           =   3660
         End
         Begin VB.CommandButton cmdMaterial3_Out 
            Caption         =   "การตรวจพัสดุอื่น ๆ เพื่อจำหน่าย (จน.6)"
            Height          =   675
            Left            =   405
            TabIndex        =   34
            Top             =   2385
            Width           =   3660
         End
         Begin VB.CommandButton cmdMaterial2_Out 
            Caption         =   "ข้อมูลคณะกรรมการสอบหาข้อเท็จจริง"
            Height          =   675
            Left            =   405
            TabIndex        =   33
            Top             =   1530
            Width           =   3660
         End
         Begin VB.CommandButton cmdMaterial4_Out 
            Caption         =   "บันทึกอนุมัติ"
            Height          =   675
            Left            =   405
            TabIndex        =   32
            Top             =   3240
            Width           =   3660
         End
         Begin VB.CommandButton cmdMaterial6_Out 
            Caption         =   "บันทึกข้อมูลขายทอดตลาด"
            Height          =   675
            Left            =   360
            TabIndex        =   31
            Top             =   4950
            Width           =   3705
         End
         Begin VB.CommandButton cmdMaterial5_Out 
            Caption         =   "ความคืบหน้าในการแทงจำหน่ายเครื่องจักรกลฯ"
            Height          =   675
            Left            =   360
            TabIndex        =   30
            Top             =   4095
            Width           =   3705
         End
         Begin VB.Label Label3 
            Caption         =   "out"
            Height          =   420
            Left            =   360
            TabIndex        =   60
            Top             =   405
            Visible         =   0   'False
            Width           =   735
         End
      End
      Begin VB.CommandButton cmdFra3_Hide 
         Caption         =   "กลับสู่เมนูก่อนหน้า"
         Height          =   495
         Left            =   2385
         TabIndex        =   22
         Top             =   6345
         Width           =   1995
      End
   End
   Begin VB.Frame fraOut_Bud 
      BackColor       =   &H00FFFFFF&
      Height          =   6990
      Left            =   2925
      TabIndex        =   7
      Top             =   0
      Visible         =   0   'False
      Width           =   3570
      Begin VB.CommandButton cmdOut_Bud12 
         Caption         =   "บันทึกข้อมูลการจำหน่าย โดยวิธีอื่น"
         Height          =   675
         Left            =   1800
         TabIndex        =   64
         Top             =   5355
         Width           =   4560
      End
      Begin VB.CommandButton cmdOut_Bud6 
         Caption         =   "สอบถามข้อมูลค่าเช่าและค่าใช้จ่ายเครื่องจักรฯที่ขอจำหน่าย"
         Height          =   675
         Left            =   -1485
         TabIndex        =   36
         Top             =   5355
         Width           =   4560
      End
      Begin VB.CommandButton cmdOut_Bud11 
         Caption         =   "บันทึกข้อมูลขายทอดตลาด"
         Height          =   675
         Left            =   1800
         TabIndex        =   63
         Top             =   4500
         Width           =   4560
      End
      Begin VB.CommandButton cmdOut_Bud10 
         Caption         =   "บันทึกวิธีจำหน่าย"
         Height          =   675
         Left            =   1800
         TabIndex        =   62
         Top             =   3645
         Width           =   4560
      End
      Begin VB.CommandButton cmdOut_Bud7 
         Caption         =   "กำหนดครั้งที่พิจจารณาเสนออนุมัติ"
         Height          =   675
         Left            =   1800
         TabIndex        =   19
         Top             =   1080
         Width           =   4560
      End
      Begin VB.CommandButton cmdOut_Bud8 
         Caption         =   "พิจารณาเสนออนุมัติ"
         Height          =   675
         Left            =   1800
         TabIndex        =   20
         Top             =   1935
         Width           =   4560
      End
      Begin VB.CommandButton cmdOut_Bud9 
         Caption         =   "บันทึกอนุมัติ"
         Height          =   675
         Left            =   1800
         TabIndex        =   18
         Top             =   2790
         Width           =   4560
      End
      Begin VB.CommandButton cmdOut_Bud1 
         Caption         =   "บัญชีเครื่องจักรที่ควรจำหน่าย (จน.1)"
         Height          =   675
         Left            =   0
         TabIndex        =   41
         Top             =   1080
         Width           =   4560
      End
      Begin VB.CommandButton cmdOut_Bud3 
         Caption         =   "การตรวจสภาพเครื่องจักรกลฯ เพื่อจำหน่าย (จน.2)"
         Height          =   675
         Left            =   0
         TabIndex        =   40
         Top             =   2790
         Width           =   4560
      End
      Begin VB.CommandButton cmdOut_Bud2 
         Caption         =   "ข้อมูลคณะกรรมการสอบหาข้อเท็จจริง"
         Height          =   675
         Left            =   0
         TabIndex        =   39
         Top             =   1935
         Width           =   4560
      End
      Begin VB.CommandButton cmdOut_Bud4 
         Caption         =   "ข้อมูลเครื่องจักรที่มีอายุใช้งานเกินอายุมาตรฐานที่กำหนด"
         Height          =   675
         Left            =   0
         TabIndex        =   38
         Top             =   3645
         Width           =   4560
      End
      Begin VB.CommandButton cmdOut_Bud5 
         Caption         =   "สอบถามข้อมูลเครื่องจักรฯที่ขอจำหน่าย"
         Height          =   675
         Left            =   0
         TabIndex        =   37
         Top             =   4500
         Width           =   4560
      End
      Begin VB.CommandButton cmdFra2_Hide 
         Caption         =   "กลับสู่เมนูก่อนหน้า"
         Height          =   495
         Left            =   9135
         TabIndex        =   21
         Top             =   6345
         Width           =   1995
      End
   End
   Begin VB.Frame fraIn_Bud 
      BackColor       =   &H00FFFFFF&
      Height          =   6990
      Left            =   3600
      TabIndex        =   1
      Top             =   -45
      Visible         =   0   'False
      Width           =   3435
      Begin VB.CommandButton cmdIn_Bud10 
         Caption         =   "บันทึกวิธีจำหน่าย"
         Height          =   675
         Left            =   2700
         TabIndex        =   58
         Top             =   3600
         Width           =   4560
      End
      Begin VB.CommandButton cmdIn_Bud11 
         Caption         =   "บันทึกข้อมูลขายทอดตลาด"
         Height          =   675
         Left            =   2700
         TabIndex        =   23
         Top             =   4455
         Width           =   4560
      End
      Begin VB.CommandButton cmdIn_Bud12 
         Caption         =   "บันทึกข้อมูลการจำหน่าย โดยวิธีอื่น"
         Height          =   675
         Left            =   2700
         TabIndex        =   17
         Top             =   5310
         Width           =   4560
      End
      Begin VB.CommandButton cmdIn_Bud9 
         Caption         =   "บันทึกอนุมัติ"
         Height          =   675
         Left            =   2700
         TabIndex        =   16
         Top             =   2745
         Width           =   4560
      End
      Begin VB.CommandButton cmdIn_Bud7 
         Caption         =   "กำหนดครั้งที่พิจารณาเสนออนุมัติ"
         Height          =   675
         Left            =   2700
         TabIndex        =   15
         Top             =   1035
         Width           =   4560
      End
      Begin VB.CommandButton cmdIn_Bud6 
         Caption         =   "สอบถามข้อมูลค่าเช่าและค่าใช้จ่ายเครื่องจักรฯที่ขอจำหน่าย"
         Height          =   675
         Left            =   360
         TabIndex        =   14
         Top             =   5310
         Width           =   4560
      End
      Begin VB.CommandButton cmdIn_Bud5 
         Caption         =   "สอบถามข้อมูลเครื่องจักรฯที่ขอจำหน่าย"
         Height          =   675
         Left            =   360
         TabIndex        =   13
         Top             =   4455
         Width           =   4560
      End
      Begin VB.CommandButton cmdIn_Bud4 
         Caption         =   "กำหนดจำนวนเท่าของอายุการใช้งาน"
         Height          =   675
         Left            =   360
         TabIndex        =   12
         Top             =   3600
         Width           =   4560
      End
      Begin VB.CommandButton cmdIn_Bud8 
         Caption         =   "พิจารณาเสนออนุมัติ"
         Height          =   675
         Left            =   2700
         TabIndex        =   10
         Top             =   1890
         Width           =   4560
      End
      Begin VB.CommandButton cmdFra1_Hide 
         Caption         =   "กลับสู่เมนูก่อนหน้า"
         Height          =   495
         Left            =   9000
         TabIndex        =   9
         Top             =   6200
         Width           =   1995
      End
      Begin VB.CommandButton cmdIn_Bud15 
         Caption         =   "หลักเกณฑ์การพิจารณาดัชนี  แบบ จน.2 (จน.4)"
         Height          =   495
         Left            =   180
         TabIndex        =   4
         Top             =   6300
         Visible         =   0   'False
         Width           =   3660
      End
      Begin VB.CommandButton cmdIn_Bud3 
         Caption         =   "การตรวจสภาพเครื่องจักรกลฯ เพื่อจำหน่าย (จน.2)"
         Height          =   675
         Left            =   360
         TabIndex        =   3
         Top             =   2745
         Width           =   4560
      End
      Begin VB.CommandButton cmdIn_Bud1 
         Caption         =   "บัญชีเครื่องจักรที่ควรจำหน่าย (จน.1)"
         Height          =   675
         Left            =   360
         TabIndex        =   2
         Top             =   1035
         Width           =   4560
      End
      Begin VB.CommandButton cmdIn_Bud2 
         Caption         =   "ข้อมูลคณะกรรมการสอบหาข้อเท็จจริง"
         Height          =   675
         Left            =   360
         TabIndex        =   11
         Top             =   1890
         Width           =   4560
      End
   End
   Begin VB.Frame fraMainMenu 
      BackColor       =   &H00FFFFFF&
      Height          =   7005
      Left            =   105
      TabIndex        =   5
      Top             =   45
      Width           =   11550
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ระบบจำหน่ายเครื่องจักรฯและพัสดุอื่นๆ นอกเงินทุนหมุนเวียน"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   5325
         Left            =   5985
         TabIndex        =   73
         Top             =   360
         Width           =   5145
         Begin VB.CommandButton cmdOut_Bud 
            Caption         =   "การจำหน่ายเครื่องจักร"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   825
            Left            =   765
            TabIndex        =   77
            Top             =   630
            Width           =   3390
         End
         Begin VB.CommandButton cmdMaterial_Out 
            Caption         =   "การจำหน่ายพัสดุอื่นๆ "
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   825
            Left            =   765
            TabIndex        =   76
            Top             =   1710
            Width           =   3390
         End
         Begin VB.CommandButton cmdReport_Out 
            Caption         =   "รายงาน"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   825
            Left            =   765
            TabIndex        =   75
            Top             =   4005
            Width           =   3390
         End
         Begin VB.CommandButton cmdQuery_Out 
            Caption         =   "สืบค้นข้อมูล"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   825
            Left            =   765
            TabIndex        =   74
            Top             =   2835
            Width           =   3390
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ระบบจำหน่ายเครื่องจักรฯและพัสดุอื่นๆ ในเงินทุนหมุนเวียน"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   5325
         Left            =   540
         TabIndex        =   68
         Top             =   360
         Width           =   5145
         Begin VB.CommandButton cmdIn_Bud 
            Caption         =   "การจำหน่ายเครื่องจักร"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   825
            Left            =   945
            TabIndex        =   72
            Top             =   630
            Width           =   3390
         End
         Begin VB.CommandButton cmdMaterial_In 
            Caption         =   "การจำหน่ายพัสดุอื่นๆ "
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   825
            Left            =   945
            TabIndex        =   71
            Top             =   1710
            Width           =   3390
         End
         Begin VB.CommandButton cmdQuery 
            Caption         =   "สืบค้นข้อมูล"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   825
            Left            =   945
            TabIndex        =   70
            Top             =   2880
            Width           =   3390
         End
         Begin VB.CommandButton cmdReport 
            Caption         =   "รายงาน"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   825
            Left            =   945
            TabIndex        =   69
            Top             =   4050
            Width           =   3390
         End
      End
      Begin VB.CommandButton cmdMaster 
         Caption         =   "ข้อมูลหลัก"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   825
         Left            =   1485
         TabIndex        =   24
         Top             =   5850
         Width           =   3345
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออกจากระบบ"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   9495
         TabIndex        =   6
         Top             =   6345
         Width           =   1860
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
      TabIndex        =   0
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
Attribute VB_Name = "frmMainMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmMainMenu"
Private Const SCREEN_ID = "EMSM800"
Private Const TITLE_NAME = "เมนูหลัก"

Private Const FRAME_LEFT = 100
Private Const BUTT_FRA_LEFT = 1000
Private Const BUTT_FRA_LEFT_CEN = 3700
Private Const FRAME_WIDTH = 11550
Private Const IN_Bud = "ในเงินทุนหมุนเวียน"
Private Const OUT_Bud = "นอกเงินทุนหมุนเวียน"

Dim mJN As String
Dim mIn_Out As String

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

Private Sub cmdExit_Click()
   Unload frmMain
   Unload frmMainMenu
End Sub

Private Sub cmdExit3_Click()

End Sub

Private Sub cmdFra1_Hide_Click()
    fraMainMenu.Visible = True
    fraIn_Bud.Visible = False
    fraOut_Bud.Visible = False
    fraMaterial.Visible = False
    
     frmMain.lblScreenName.Caption = TITLE_NAME
End Sub

Private Sub cmdFra2_Hide_Click()
   fraMainMenu.Visible = True
    fraIn_Bud.Visible = False
    fraOut_Bud.Visible = False
    fraMaterial.Visible = False
    
    frmMain.lblScreenName.Caption = TITLE_NAME
End Sub

Private Sub cmdFra3_Hide_Click()
   fraMainMenu.Visible = True
    fraIn_Bud.Visible = False
    fraOut_Bud.Visible = False
    fraMaterial.Visible = False
    
     frmMain.lblScreenName.Caption = TITLE_NAME
End Sub

Private Sub cmdFra4_Hide_Click()
   fraMainMenu.Visible = True
    fraIn_Bud.Visible = False
    fraOut_Bud.Visible = False
    fraMaterial.Visible = False
    fraMaster.Visible = False
     frmMain.lblScreenName.Caption = TITLE_NAME
End Sub

Private Sub cmdFraQ_Hide_Click()
   fraMainMenu.Visible = True
    fraIn_Bud.Visible = False
    fraOut_Bud.Visible = False
    fraMaterial.Visible = False
    fraQuery.Visible = False
    
     frmMain.lblScreenName.Caption = TITLE_NAME
End Sub

Private Sub cmdIn_Bud_Click()
    
    fraMainMenu.Visible = False
    
    fraIn_Bud.Visible = True: fraIn_Bud.Width = FRAME_WIDTH: fraIn_Bud.Left = FRAME_LEFT
    cmdIn_Bud1.Left = BUTT_FRA_LEFT: cmdIn_Bud2.Left = BUTT_FRA_LEFT
    cmdIn_Bud3.Left = BUTT_FRA_LEFT: cmdIn_Bud4.Left = BUTT_FRA_LEFT
    cmdIn_Bud5.Left = BUTT_FRA_LEFT: cmdIn_Bud6.Left = BUTT_FRA_LEFT
    cmdIn_Bud7.Left = BUTT_FRA_LEFT + 5000: cmdIn_Bud8.Left = BUTT_FRA_LEFT + 5000
    cmdIn_Bud9.Left = BUTT_FRA_LEFT + 5000: cmdIn_Bud12.Left = BUTT_FRA_LEFT + 5000
    cmdIn_Bud10.Left = BUTT_FRA_LEFT + 5000: cmdIn_Bud11.Left = BUTT_FRA_LEFT + 5000
    fraOut_Bud.Visible = False
    fraMaterial.Visible = False
    
    'show label ในหรือนอก เงินทุน
    pIn_Out = "" & IN_Bud
    pJN = "จน. 1"
    
    
    frmMain.lblScreenName.Caption = "เมนู การจำหน่ายเครื่องจักรฯ ในเงินทุนหมุนเวียน"
End Sub

Private Sub cmdIn_Bud1_Click()
    Call Openform_Child(frmEMSS801, frmMain.hwnd, True)
    
End Sub

Private Sub cmdIn_Bud12_Click()
    Call Openform_Child(frmEMSS842, frmMain.hwnd, True)
End Sub

Private Sub cmdIn_Bud10_Click()
    Call Openform_Child(frmEMSS840, frmMain.hwnd, True)
End Sub

Private Sub cmdIn_Bud11_Click()
   Call Openform_Child(frmEMSS816, frmMain.hwnd, True)
End Sub

Private Sub cmdIn_Bud2_Click()
    Call Openform_Child(frmEMSS802, frmMain.hwnd, True)
End Sub

Private Sub cmdIn_Bud3_Click()
    Call Openform_Child(frmEMSS803, frmMain.hwnd, True)
End Sub

Private Sub cmdIn_Bud4_Click()
   Call Openform_Child(frmEMSS804, frmMain.hwnd, True)
End Sub

Private Sub cmdIn_Bud5_Click()
   Call Openform_Child(frmEMSS805, frmMain.hwnd, True)
End Sub

Private Sub cmdIn_Bud6_Click()
   Call Openform_Child(frmEMSS806, frmMain.hwnd, True)
End Sub

Private Sub cmdIn_Bud7_Click()
   Call Openform_Child(frmEMSS807, frmMain.hwnd, True)
End Sub

Private Sub cmdIn_Bud8_Click()
   Call Openform_Child(frmEMSS808, frmMain.hwnd, True)
End Sub

Private Sub cmdIn_Bud9_Click()
   Call Openform_Child(frmEMSS810, frmMain.hwnd, True)
End Sub


Private Sub cmdJN5_Click()

End Sub

Private Sub cmdJN6_Click()

End Sub

Private Sub cmdmas1_Click()
Call Openform_Child(frmEMSS822, frmMain.hwnd, True)
End Sub

Private Sub cmdMas2_Click()
   Call Openform_Child(frmEMSS823, frmMain.hwnd, True)
End Sub

Private Sub cmdMas3_Click()
   Call Openform_Child(frmEMSS844, frmMain.hwnd, True)
End Sub

Private Sub cmdMas4_Click()
      Call Openform_Child(frmEMSS845, frmMain.hwnd, True)
End Sub

Private Sub cmdMas5_Click()
      Call Openform_Child(frmEMSS848, frmMain.hwnd, True)
End Sub

Private Sub cmdMaster_Click()

    fraMainMenu.Visible = False
    
    fraMaster.Visible = True: fraMaster.Width = FRAME_WIDTH: fraMaster.Left = FRAME_LEFT
    cmdMas1.Left = BUTT_FRA_LEFT_CEN: cmdMas2.Left = BUTT_FRA_LEFT_CEN
    cmdMas3.Left = BUTT_FRA_LEFT_CEN: cmdMas4.Left = BUTT_FRA_LEFT_CEN
    cmdMas5.Left = BUTT_FRA_LEFT_CEN 'cmdIn_Bud6.Left = BUTT_FRA_LEFT
'    cmdIn_Bud7.Left = BUTT_FRA_LEFT + 5000: cmdIn_Bud8.Left = BUTT_FRA_LEFT + 5000
'    cmdIn_Bud9.Left = BUTT_FRA_LEFT + 5000: cmdIn_Bud12.Left = BUTT_FRA_LEFT + 5000
'    cmdIn_Bud10.Left = BUTT_FRA_LEFT + 5000
   cmdFra4_Hide.Left = FRAME_WIDTH - 2500

    fraIn_Bud.Visible = False
    fraOut_Bud.Visible = False
    fraMaterial.Visible = False
    
    frmMain.lblScreenName.Caption = "เมนู ข้อมูลหลัก"
End Sub

Private Sub cmdMaterial_In_Click()
    fraMainMenu.Visible = False
    fraIn_Bud.Visible = False
    fraOut_Bud.Visible = False
    fraMaterial.Visible = True: fraMaterial.Width = FRAME_WIDTH: fraMaterial.Left = 90
    
    
    cmdMaterial1_In.Left = BUTT_FRA_LEFT_CEN
    cmdMaterial2_In.Left = BUTT_FRA_LEFT_CEN
    cmdMaterial3_In.Left = BUTT_FRA_LEFT_CEN
    cmdMaterial4_In.Left = BUTT_FRA_LEFT_CEN
    cmdMaterial5_In.Left = BUTT_FRA_LEFT_CEN
    cmdMaterial6_In.Left = BUTT_FRA_LEFT_CEN
    cmdFra3_Hide.Left = FRAME_WIDTH - 2500
    
    'set Position frame Material In Out
    fraMaterial_In.Width = FRAME_WIDTH - 500
    fraMaterial_In.Left = FRAME_LEFT
    fraMaterial_In.Visible = True
    fraMaterial_Out.Visible = False
   
    'show label ในหรือนอก เงินทุน
    pIn_Out = IN_Bud
     pJN = "จน. 5"
    
    frmMain.lblScreenName.Caption = "เมนู การจำหน่ายพัสดุ อื่นๆ ในเงินทุนหมุนเวียน"
End Sub

Private Sub cmdMaterial_In1_In_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   pIn_Out = IN_Bud
   Call Openform_Child(frmEMSS817, frmMain.hwnd, True)
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial_In1_In_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMaterial_In1_Out_Click()
   pIn_Out = OUT_Bud
   Call Openform_Child(frmEMSS817, frmMain.hwnd, True)
End Sub

Private Sub cmdMaterial_In2_In_Click()
   pIn_Out = IN_Bud
   pJN = "จน. 5"
   Call Openform_Child(frmEMSS802, frmMain.hwnd, True)
End Sub

Private Sub cmdMaterial_In2_Out_Click()
   pIn_Out = OUT_Bud
  pJN = "จน. 5"
   Call Openform_Child(frmEMSS802, frmMain.hwnd, True)
End Sub

Private Sub cmdMaterial_In3_In_Click()
    pIn_Out = IN_Bud
    Call Openform_Child(frmEMSS818, frmMain.hwnd, True)
End Sub

Private Sub cmdMaterial_In3_Out_Click()
   pIn_Out = OUT_Bud
    Call Openform_Child(frmEMSS818, frmMain.hwnd, True)
End Sub

Private Sub cmdMaterial_In4_In_Click()
      pIn_Out = IN_Bud
      Call Openform_Child(frmEMSS824, frmMain.hwnd, True)
End Sub

Private Sub cmdMaterial_In4_Out_Click()
      pIn_Out = OUT_Bud
      Call Openform_Child(frmEMSS824, frmMain.hwnd, True)
End Sub

Private Sub cmdMaterial_In5_Click()
      
End Sub

Private Sub cmdMaterial_In5_Out_Click()
      pIn_Out = OUT_Bud
      Call Openform_Child(frmEMSS825, frmMain.hwnd, True)
End Sub

Private Sub cmdMaterial_In5_In_Click()
      pIn_Out = IN_Bud
      Call Openform_Child(frmEMSS825, frmMain.hwnd, True)
End Sub

Private Sub cmdMaterial_In6_In_Click()
      pIn_Out = IN_Bud
      Call Openform_Child(frmEMSS826, frmMain.hwnd, True)
End Sub

Private Sub cmdMaterial_In6_Out_Click()
pIn_Out = OUT_Bud
      Call Openform_Child(frmEMSS826, frmMain.hwnd, True)
End Sub

Private Sub cmdMaterial_Click()

End Sub

Private Sub cmdMaterial_Out_Click()
    fraMainMenu.Visible = False
    fraIn_Bud.Visible = False
    fraOut_Bud.Visible = False
    fraMaterial.Visible = True: fraMaterial.Width = FRAME_WIDTH: fraMaterial.Left = 90
    
    cmdMaterial1_Out.Left = BUTT_FRA_LEFT_CEN
    cmdMaterial2_Out.Left = BUTT_FRA_LEFT_CEN
    cmdMaterial3_Out.Left = BUTT_FRA_LEFT_CEN
    cmdMaterial4_Out.Left = BUTT_FRA_LEFT_CEN
    cmdMaterial5_Out.Left = BUTT_FRA_LEFT_CEN
    cmdMaterial6_Out.Left = BUTT_FRA_LEFT_CEN
    cmdFra3_Hide.Left = FRAME_WIDTH - 2500
    
    'set Position frame Material In Out
    fraMaterial_Out.Width = FRAME_WIDTH - 500
    fraMaterial_Out.Left = FRAME_LEFT
    fraMaterial_Out.Visible = True
    fraMaterial_In.Visible = False
    
    
    
    'show label ในหรือนอก เงินทุน
    pIn_Out = OUT_Bud
     pJN = "จน. 5"
    
    frmMain.lblScreenName.Caption = "เมนู การจำหน่ายพัสดุ อื่นๆ นอกเงินทุนหมุนเวียน"
End Sub

Private Sub cmdMaterial1_In_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS817, frmMain.hwnd, True)

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial1_In_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMaterial1_Out_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS817, frmMain.hwnd, True)

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial1_Out_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMaterial2_In_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS802, frmMain.hwnd, True)
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial2_In_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMaterial2_Out_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS802, frmMain.hwnd, True)
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial2_Out_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMaterial3_In_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS818, frmMain.hwnd, True)
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial3_In_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMaterial3_Out_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS818, frmMain.hwnd, True)
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial3_Out_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMaterial4_In_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS824, frmMain.hwnd, True)
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial4_In_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMaterial4_Out_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS824, frmMain.hwnd, True)
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial4_Out_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMaterial5_In_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS825, frmMain.hwnd, True)
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial5_In_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMaterial5_Out_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS825, frmMain.hwnd, True)
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial5_Out_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMaterial6_In_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS826, frmMain.hwnd, True)
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial6_In_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMaterial6_Out_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS826, frmMain.hwnd, True)
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMaterial6_Out_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOut_Bud_Click()
    fraMainMenu.Visible = False
    
    fraOut_Bud.Visible = True: fraOut_Bud.Width = FRAME_WIDTH: fraOut_Bud.Left = FRAME_LEFT
    cmdOut_Bud1.Left = BUTT_FRA_LEFT: cmdOut_Bud2.Left = BUTT_FRA_LEFT
    cmdOut_Bud3.Left = BUTT_FRA_LEFT: cmdOut_Bud4.Left = BUTT_FRA_LEFT
    cmdOut_Bud5.Left = BUTT_FRA_LEFT: cmdOut_Bud6.Left = BUTT_FRA_LEFT
    cmdOut_Bud7.Left = BUTT_FRA_LEFT + 5000: cmdOut_Bud8.Left = BUTT_FRA_LEFT + 5000
    cmdOut_Bud9.Left = BUTT_FRA_LEFT + 5000: cmdOut_Bud10.Left = BUTT_FRA_LEFT + 5000
    cmdOut_Bud11.Left = BUTT_FRA_LEFT + 5000: cmdOut_Bud12.Left = BUTT_FRA_LEFT + 5000
    
'show label ในหรือนอก เงินทุน
    pIn_Out = OUT_Bud
    pJN = "จน. 1"
    
    fraIn_Bud.Visible = False
    fraMaterial.Visible = False
    
    frmMain.lblScreenName.Caption = "เมนู การจำหน่ายเครื่องจักรฯ นอกเงินทุนหมุนเวียน"
End Sub

Private Sub cmdOut_Bud1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS801, frmMain.hwnd, True)

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOut_Bud1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOut_Bud10_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

       Call Openform_Child(frmEMSS840, frmMain.hwnd, True)
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOut_Bud10_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOut_Bud11_Click()
   Call Openform_Child(frmEMSS816, frmMain.hwnd, True)
End Sub

Private Sub cmdOut_Bud12_Click()
    Call Openform_Child(frmEMSS842, frmMain.hwnd, True)
End Sub

Private Sub cmdOut_Bud2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS802, frmMain.hwnd, True)

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOut_Bud2_Click")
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

   Call Openform_Child(frmEMSS803, frmMain.hwnd, True)

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOut_Bud3_Click")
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

   Call Openform_Child(frmEMSS804, frmMain.hwnd, True)

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOut_Bud4_Click")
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

   Call Openform_Child(frmEMSS805, frmMain.hwnd, True)

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOut_Bud5_Click")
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

   Call Openform_Child(frmEMSS806, frmMain.hwnd, True)

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOut_Bud6_Click")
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

   Call Openform_Child(frmEMSS807, frmMain.hwnd, True)

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOut_Bud7_Click")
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

   Call Openform_Child(frmEMSS808, frmMain.hwnd, True)

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOut_Bud8_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOut_Bud9_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   'Call Openform_Child(frmEMSS809, frmMain.hWnd, True)
   Call Openform_Child(frmEMSS810, frmMain.hwnd, True)
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOut_Bud9_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdQuery_Click()

    fraMainMenu.Visible = False
    
    fraQuery.Visible = True: fraQuery.Width = FRAME_WIDTH: fraQuery.Left = FRAME_LEFT
    cmdQuery1.Left = BUTT_FRA_LEFT_CEN: cmdQuery2.Left = BUTT_FRA_LEFT_CEN
    cmdQuery3.Left = BUTT_FRA_LEFT_CEN: cmdQuery4.Left = BUTT_FRA_LEFT_CEN
    cmdQuery5.Left = BUTT_FRA_LEFT_CEN: cmdQuery6.Left = BUTT_FRA_LEFT_CEN
    cmdQuery7.Left = BUTT_FRA_LEFT_CEN: cmdQuery8.Left = BUTT_FRA_LEFT_CEN
'    cmdIn_Bud9.Left = BUTT_FRA_LEFT + 5000: cmdIn_Bud12.Left = BUTT_FRA_LEFT + 5000
'    cmdIn_Bud10.Left = BUTT_FRA_LEFT + 5000
   cmdFraQ_Hide.Left = FRAME_WIDTH - 2500

    fraMaster.Visible = False
    fraIn_Bud.Visible = False
    fraOut_Bud.Visible = False
    fraMaterial.Visible = False
    
    frmMain.lblScreenName.Caption = "เมนู สืบค้นข้อมูล(ในเงินทุนฯ)"


End Sub

Private Sub cmdQuery_Out_Click()

    fraMainMenu.Visible = False
    
    fraQuery.Visible = True: fraQuery.Width = FRAME_WIDTH: fraQuery.Left = FRAME_LEFT
    cmdQuery1.Left = BUTT_FRA_LEFT_CEN: cmdQuery2.Left = BUTT_FRA_LEFT_CEN
    cmdQuery3.Left = BUTT_FRA_LEFT_CEN: cmdQuery4.Left = BUTT_FRA_LEFT_CEN
    cmdQuery5.Left = BUTT_FRA_LEFT_CEN: cmdQuery6.Left = BUTT_FRA_LEFT_CEN
    cmdQuery7.Left = BUTT_FRA_LEFT_CEN: cmdQuery8.Left = BUTT_FRA_LEFT_CEN
'    cmdIn_Bud9.Left = BUTT_FRA_LEFT + 5000: cmdIn_Bud12.Left = BUTT_FRA_LEFT + 5000
'    cmdIn_Bud10.Left = BUTT_FRA_LEFT + 5000
   cmdFraQ_Hide.Left = FRAME_WIDTH - 2500

    fraMaster.Visible = False
    fraIn_Bud.Visible = False
    fraOut_Bud.Visible = False
    fraMaterial.Visible = False
    
    frmMain.lblScreenName.Caption = "เมนู สืบค้นข้อมูล(นอกเงินทุนฯ)"
End Sub

Private Sub cmdQuery1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Openform_Child(frmEMSS833, frmMain.hwnd, True)
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdQuery1_Click")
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

    Call Openform_Child(frmEMSS834, frmMain.hwnd, True)
    
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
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

   Call Openform_Child(frmEMSS835, frmMain.hwnd, True)
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdQuery3_Click")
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

   Call Openform_Child(frmEMSS836, frmMain.hwnd, True)
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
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

   Call Openform_Child(frmEMSS837, frmMain.hwnd, True)
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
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

   Call Openform_Child(frmEMSS838, frmMain.hwnd, True)

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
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

   Call Openform_Child(frmEMSS839, frmMain.hwnd, True)
      
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdQuery7_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdQuery8_Click()
   Call Openform_Child(frmEMSS812, frmMain.hwnd, True)
End Sub

Private Sub cmdReport_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


      Call Openform_Child(frmEMSSR801, frmMain.hwnd, True)
      
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Command10_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub




Private Sub Command6_Click()

End Sub

Private Sub Command1_Click()

End Sub

Private Sub cmdReport_Out_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


      Call Openform_Child(frmEMSSR801, frmMain.hwnd, True)
      
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Command10_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
   If fraIn_Bud.Visible Then
      frmMain.lblScreenName.Caption = "เมนู การจำหน่ายเครื่องจักรฯ ในเงินทุนหมุนเวียน"
   ElseIf fraOut_Bud.Visible Then
      frmMain.lblScreenName.Caption = "เมนู การจำหน่ายเครื่องจักรฯ นอกเงินทุนหมุนเวียน"
   ElseIf fraMaterial.Visible Then
      frmMain.lblScreenName.Caption = "เมนู การจำหน่ายพัสดุ อื่นๆ"
   ElseIf fraMaster.Visible Then
      frmMain.lblScreenName.Caption = "เมนู ข้อมูลหลัก"
   Else
      frmMain.lblScreenName.Caption = TITLE_NAME
   End If
End Sub

Private Sub Form_Load()
   Set mLock = New clsLockUI
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set frmMainMenu = Nothing
End Sub

