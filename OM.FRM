VERSION 4.00
Begin VB.Form frmOm 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Om SiteWorks"
   ClientHeight    =   1932
   ClientLeft      =   972
   ClientTop       =   4800
   ClientWidth     =   5652
   Height          =   2352
   Left            =   924
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1932
   ScaleWidth      =   5652
   ShowInTaskbar   =   0   'False
   Top             =   4428
   Width           =   5748
   Begin VB.CommandButton Command1 
      Cancel          =   -1  'True
      Caption         =   "Stäng"
      Default         =   -1  'True
      Height          =   372
      Left            =   4440
      TabIndex        =   0
      Top             =   1320
      Width           =   972
   End
   Begin VB.Label lblOm 
      AutoSize        =   -1  'True
      BeginProperty Font 
         name            =   "MS Sans Serif"
         charset         =   1
         weight          =   400
         size            =   9.6
         underline       =   0   'False
         italic          =   0   'False
         strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   240
      TabIndex        =   1
      Top             =   240
      Width           =   5172
      WordWrap        =   -1  'True
   End
End
Attribute VB_Name = "frmOm"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
Option Explicit
DefInt A-Z

Private Sub Command1_Click()

    Unload Me

End Sub


Private Sub Form_Load()

    CenterForm Me

    lblOm = "SiteWorks version " & VerStr & " för Norrköping Energi." & vbCrLf & vbCrLf & "Programmering gjord av David Eriksson 1996." '& vbCrLf & vbCrLf & "Användning av programmet regleras av licensavtal mellan David Eriksson och Norrköping Energi AB."

End Sub


