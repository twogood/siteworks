VERSION 4.00
Begin VB.MDIForm mdiSw 
   BackColor       =   &H8000000C&
   Caption         =   "SiteWorks"
   ClientHeight    =   4212
   ClientLeft      =   3084
   ClientTop       =   2508
   ClientWidth     =   6720
   Height          =   4956
   Left            =   3036
   LinkTopic       =   "MDIForm1"
   Top             =   1812
   Width           =   6816
   WindowState     =   2  'Maximized
   Begin MSComDlg.CommonDialog CDlg 
      Left            =   240
      Top             =   840
      _version        =   65536
      _extentx        =   677
      _extenty        =   677
      _stockprops     =   0
      cancelerror     =   -1  'True
   End
   Begin VB.Menu mnyArkiv 
      Caption         =   "&Arkiv"
      Begin VB.Menu mnyArkivNytt 
         Caption         =   "&Nytt"
         Shortcut        =   ^N
      End
      Begin VB.Menu mnyArkivÖppna 
         Caption         =   "&Öppna..."
         Shortcut        =   ^O
      End
      Begin VB.Menu mnyArkivSpara 
         Caption         =   "&Spara"
         Shortcut        =   ^S
      End
      Begin VB.Menu mnyArkivSparasom 
         Caption         =   "Spara so&m..."
      End
      Begin VB.Menu mnuArkiv2 
         Caption         =   "-"
      End
      Begin VB.Menu mnyArkivKonv 
         Caption         =   "&Konvertera separat dokument..."
      End
      Begin VB.Menu mnyArkiv2 
         Caption         =   "-"
      End
      Begin VB.Menu mnyArkivAvsl 
         Caption         =   "Av&sluta"
      End
   End
   Begin VB.Menu mnyVisa 
      Caption         =   "&Visa"
      Visible         =   0   'False
      Begin VB.Menu mnyVisaProj 
         Caption         =   "&Projekt"
         Shortcut        =   ^P
      End
   End
   Begin VB.Menu mnyAlt 
      Caption         =   "Alternati&v"
      Enabled         =   0   'False
      Begin VB.Menu mnyAltInst 
         Caption         =   "&Inställningar..."
         Shortcut        =   ^I
      End
   End
   Begin VB.Menu mnyFönster 
      Caption         =   "&Fönster"
      Visible         =   0   'False
      WindowList      =   -1  'True
      Begin VB.Menu mnyFönstÖverl 
         Caption         =   "&Överlappande"
         Shortcut        =   +{F5}
      End
      Begin VB.Menu mnyFönstÖverOchUnder 
         Caption         =   "Över och &under"
      End
      Begin VB.Menu mnyFönstSidaVidSida 
         Caption         =   "&Sida vid sida"
         Shortcut        =   +{F4}
      End
      Begin VB.Menu mnyFönstOrdnaIkoner 
         Caption         =   "&Ordna ikoner"
      End
   End
   Begin VB.Menu mnyHjälp 
      Caption         =   "&Hjälp"
      Begin VB.Menu mnyHjälpOm 
         Caption         =   "&Om..."
      End
   End
   Begin VB.Menu mnyProj 
      Caption         =   "&Projekt popup"
      Visible         =   0   'False
      Begin VB.Menu mnyProjNySida 
         Caption         =   "&Ny sida"
      End
      Begin VB.Menu mnyProjTaBortSida 
         Caption         =   "&Ta bort sida"
      End
      Begin VB.Menu mnyProj2 
         Caption         =   "-"
      End
      Begin VB.Menu mnyProjSkapaHtml 
         Caption         =   "Skapa &HTML..."
      End
      Begin VB.Menu mnyProj1 
         Caption         =   "-"
      End
      Begin VB.Menu mnyProjEgenskaper 
         Caption         =   "&Egenskaper"
      End
      Begin VB.Menu mnyProjFlytta 
         Caption         =   "&Flytta"
      End
   End
End
Attribute VB_Name = "mdiSw"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
Option Explicit
DefInt A-Z

Private Sub MDIForm_Load()
    
    If App.PrevInstance Then
'        Dim sTmp As String
        MsgBox "Du har redan startat SiteWorks en gång!", vbInformation
'        sTmp = App.Title
'        App.Title = "SiteWorks2"
'        AppActivate sTmp
        End
'        Unload Me
        Exit Sub
    End If
    
    VerStr = CStr(App.Major) & "." & CStr(App.Minor) & " (revision " & CStr(App.Revision) & ")"
    
    sMallKatalog = App.Path & "\mallar\"
    
    mnyProjNySida.Caption = mnyProjNySida.Caption & vbTab & "Ins"
    mnyProjTaBortSida.Caption = mnyProjTaBortSida.Caption & vbTab & "Del"
    mnyArkivAvsl.Caption = mnyArkivAvsl.Caption & vbTab & "Alt+F4"
    
    If Command = "" Then
        Show
        mnyArkivÖppna_Click
    Else
        ÖppnaFil Command
    
        mnyVisaProj.Checked = False
        mnyVisaProj_Click
    End If

End Sub


Private Sub mnyAltInst_Click()

    frmInst.Show vbModal

End Sub

Private Sub mnyArkivAvsl_Click()

    Unload Me

End Sub

Private Sub mnyArkivKonv_Click()

    frmKonvSep.Show vbModal

End Sub

Private Sub mnyArkivNytt_Click()

    ArkivNytt

End Sub

Private Sub mnyArkivÖppna_Click()

    ArkivÖppna
    
End Sub

Private Sub mnyArkivSpara_Click()

    ArkivSpara

End Sub

Private Sub mnyArkivSparasom_Click()

    ArkivSparaSom

End Sub

Private Sub mnyFönstOrdnaIkoner_Click()

    Arrange vbArrangeIcons

End Sub

Private Sub mnyFönstÖverl_Click()

    Arrange vbCascade

End Sub

Private Sub mnyFönstÖverOchUnder_Click()

    Arrange vbTileHorizontal

End Sub


Private Sub mnyFönstSidaVidSida_Click()

    Arrange vbTileVertical

End Sub


Private Sub mnyHjälpOm_Click()

    frmOm.Show vbModal

End Sub

Private Sub mnyVisaProj_Click()

    Screen.MousePointer = vbHourglass
    If mnyVisaProj.Checked Then
        Unload frmProj
    Else
        frmProj.Show
    End If
    Screen.MousePointer = vbDefault

End Sub


