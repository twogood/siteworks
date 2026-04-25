VERSION 4.00
Begin VB.Form frmProj 
   Caption         =   "Projekt"
   ClientHeight    =   4236
   ClientLeft      =   864
   ClientTop       =   3720
   ClientWidth     =   6720
   Height          =   4656
   KeyPreview      =   -1  'True
   Left            =   816
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   4236
   ScaleWidth      =   6720
   Top             =   3348
   Width           =   6816
   Begin Threed.SSPanel sspInfo 
      Height          =   300
      Left            =   3360
      TabIndex        =   1
      Top             =   60
      Width           =   1332
      _version        =   65536
      _extentx        =   2350
      _extenty        =   529
      _stockprops     =   15
      backcolor       =   12632256
      bevelouter      =   1
      alignment       =   1
   End
   Begin Threed.SSRibbon ssrToolbar 
      Height          =   300
      Index           =   7
      Left            =   720
      TabIndex        =   9
      Top             =   60
      Width           =   300
      _version        =   65536
      _extentx        =   529
      _extenty        =   529
      _stockprops     =   65
      backcolor       =   12632256
      roundedcorners  =   0   'False
      bevelwidth      =   1
      outline         =   0   'False
      pictureup       =   "PROJ.frx":0000
   End
   Begin Threed.SSRibbon ssrToolbar 
      Height          =   300
      Index           =   6
      Left            =   1140
      TabIndex        =   8
      Top             =   60
      Width           =   300
      _version        =   65536
      _extentx        =   529
      _extenty        =   529
      _stockprops     =   65
      backcolor       =   12632256
      groupallowallup =   -1  'True
      roundedcorners  =   0   'False
      bevelwidth      =   1
      outline         =   0   'False
      pictureup       =   "PROJ.frx":0112
   End
   Begin Threed.SSRibbon ssrToolbar 
      Height          =   300
      Index           =   5
      Left            =   1440
      TabIndex        =   7
      Top             =   60
      Width           =   300
      _version        =   65536
      _extentx        =   529
      _extenty        =   529
      _stockprops     =   65
      backcolor       =   12632256
      enabled         =   0   'False
      groupallowallup =   -1  'True
      roundedcorners  =   0   'False
      bevelwidth      =   1
      outline         =   0   'False
      pictureup       =   "PROJ.frx":0224
      picturedisabled =   "PROJ.frx":0336
   End
   Begin Threed.SSRibbon ssrToolbar 
      Height          =   300
      Index           =   4
      Left            =   2580
      TabIndex        =   6
      Top             =   60
      Width           =   300
      _version        =   65536
      _extentx        =   529
      _extenty        =   529
      _stockprops     =   65
      backcolor       =   12632256
      enabled         =   0   'False
      groupallowallup =   -1  'True
      roundedcorners  =   0   'False
      bevelwidth      =   1
      outline         =   0   'False
      pictureup       =   "PROJ.frx":0448
      picturedisabled =   "PROJ.frx":055A
   End
   Begin Threed.SSRibbon ssrToolbar 
      Height          =   300
      Index           =   3
      Left            =   120
      TabIndex        =   5
      Top             =   60
      Width           =   300
      _version        =   65536
      _extentx        =   529
      _extenty        =   529
      _stockprops     =   65
      backcolor       =   12632256
      groupallowallup =   -1  'True
      roundedcorners  =   0   'False
      bevelwidth      =   1
      outline         =   0   'False
      pictureup       =   "PROJ.frx":066C
   End
   Begin Threed.SSRibbon ssrToolbar 
      Height          =   300
      Index           =   0
      Left            =   420
      TabIndex        =   4
      Top             =   60
      Width           =   300
      _version        =   65536
      _extentx        =   529
      _extenty        =   529
      _stockprops     =   65
      backcolor       =   12632256
      groupallowallup =   -1  'True
      roundedcorners  =   0   'False
      bevelwidth      =   1
      outline         =   0   'False
      pictureup       =   "PROJ.frx":077E
   End
   Begin Threed.SSRibbon ssrToolbar 
      Height          =   300
      Index           =   2
      Left            =   2280
      TabIndex        =   3
      Top             =   60
      Width           =   300
      _version        =   65536
      _extentx        =   529
      _extenty        =   529
      _stockprops     =   65
      backcolor       =   12632256
      groupallowallup =   -1  'True
      roundedcorners  =   0   'False
      bevelwidth      =   1
      outline         =   0   'False
      pictureup       =   "PROJ.frx":0CD0
   End
   Begin Threed.SSRibbon ssrToolbar 
      Height          =   300
      Index           =   1
      Left            =   1860
      TabIndex        =   2
      Top             =   60
      Width           =   300
      _version        =   65536
      _extentx        =   529
      _extenty        =   529
      _stockprops     =   65
      backcolor       =   12632256
      groupallowallup =   -1  'True
      roundedcorners  =   0   'False
      bevelwidth      =   1
      outline         =   0   'False
      pictureup       =   "PROJ.frx":0DE2
   End
   Begin MSOutl.Outline outProj 
      Height          =   3135
      Left            =   0
      TabIndex        =   0
      Top             =   420
      Width           =   3495
      _version        =   65536
      _extentx        =   6165
      _extenty        =   5530
      _stockprops     =   77
      backcolor       =   16777215
      mouseicon       =   "PROJ.frx":0EEC
      pathseparator   =   "/"
      style           =   5
      pictureplus     =   "PROJ.frx":133E
      pictureminus    =   "PROJ.frx":1438
      pictureleaf     =   "PROJ.frx":1532
      pictureopen     =   "PROJ.frx":162C
      pictureclosed   =   "PROJ.frx":1726
   End
End
Attribute VB_Name = "frmProj"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
Option Explicit
DefInt A-Z

Dim ToolbarShift
Dim ButtonInfo(7) As String

Const BTN_OPENPROJ = 0
Const BTN_NEWPROJ = 3
Const BTN_SAVEPROJ = 7

Const BTN_SAVEPAGE = 1
Const BTN_PAGEPROP = 2
Const BTN_NEWPAGE = 6
Const BTN_MOVEPAGE = 4
Const BTN_DELPAGE = 5
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    Select Case KeyCode
        Case vbKeyReturn
            outProj_DblClick
        Case vbKeyDelete
            If outProj.ListIndex > 0 Then RaderaSida
        Case vbKeyInsert
            SidGuide -1, -1
        Case Else
    End Select

End Sub

Private Sub Form_Load()

    Dim i, j

    mdiSw.mnyAlt.Enabled = True

    ButtonInfo(BTN_SAVEPROJ) = "Spara projekt"
    ButtonInfo(BTN_NEWPROJ) = "Nytt projekt"
    ButtonInfo(BTN_OPENPROJ) = "Öppna projekt"

    ButtonInfo(BTN_SAVEPAGE) = "Spara endast denna sida som HTML"
    ButtonInfo(BTN_PAGEPROP) = "Ändra egenskaper för sida"
    ButtonInfo(BTN_NEWPAGE) = "Ny sida"
    ButtonInfo(BTN_MOVEPAGE) = "Flytta sida"
    ButtonInfo(BTN_DELPAGE) = "Radera sida inklusive alla undersidor"

    mdiSw.mnyVisaProj.Checked = True

    UppdateraProj

End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)

    sspInfo.Caption = ""

End Sub


Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

    If UnloadMode <> vbFormCode And UnloadMode <> vbFormMDIForm Then
        Cancel = True
    End If

End Sub

Private Sub Form_Resize()

    If WindowState <> vbMinimized Then
        On Error Resume Next
        sspInfo.Width = ScaleWidth - sspInfo.Left - 120
        On Error GoTo 0
        outProj.Move 0, 420, ScaleWidth, ScaleHeight - 420
    End If

End Sub

Private Sub Form_Unload(Cancel As Integer)

    If Modifierad Then
        Dim i
        i = MsgBox("Spara projektet?", vbYesNoCancel Or vbQuestion)
        Select Case i
            Case vbYes
                If ArkivSpara() = vbCancel Then Cancel = True: Exit Sub
            Case vbNo
                ' fortsätt
            Case vbCancel
                Cancel = True
                Exit Sub
        End Select
    End If
    
    mdiSw.mnyVisaProj.Checked = False

End Sub


Private Sub outProj_Click()

    With outProj
        ssrToolbar(BTN_MOVEPAGE).Enabled = Not (.HasSubItems(.ListIndex) Or .ListIndex = 0)
        ssrToolbar(BTN_DELPAGE).Enabled = (.ListIndex > 0)
    End With

#If DONTSELFEXPAND Then
    With outProj
        If .ListIndex > 0 Then
            .Expand(.ListIndex) = Not .Expand(.ListIndex)
        End If
    End With
#End If

    VisaFilInfo

End Sub

Private Sub outProj_Collapse(ListIndex As Integer)

    If outProj.PictureType(ListIndex) < 2 Then
        outProj.PictureType(ListIndex) = outClosed
    End If

End Sub


Private Sub outProj_DblClick()

    If outProj.ListIndex >= 0 Then
        SidGuide outProj.ItemData(outProj.ListIndex), 1
    End If

End Sub

Private Sub outProj_Expand(ListIndex As Integer)

    If outProj.PictureType(ListIndex) < 2 Then
        outProj.PictureType(ListIndex) = outOpen
    End If

End Sub

Private Sub outProj_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)

'    If Button = vbRightButton And Shift = 0 Then
'        PopupMenu mdiSw.mnyProj
'    End If

End Sub

Private Sub outProj_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)

'    If sWWWKatalog = "" Then
'        MsgBox "Var god ange katalog för hemsida."
'        frmInst.Show vbModal
'    End If
    
    VisaFilInfo
    

End Sub

Private Sub outProj_PictureClick(ListIndex As Integer)

#If DONTSELFEXPAND Then
    With outProj
        .ListIndex = ListIndex
        If .ListIndex > 0 Then
            .Expand(.ListIndex) = Not .Expand(.ListIndex)
        End If
    End With
#Else
    outProj.ListIndex = ListIndex
#End If

End Sub


Private Sub sspInfo_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)

    sspInfo.Caption = ""

End Sub


Private Sub ssrToolbar_Click(Index As Integer, Value As Integer)

    Dim s As String

    If Value Then
        ' do event
        Select Case Index
            Case BTN_NEWPROJ
                ArkivNytt
                
            Case BTN_SAVEPROJ
                ArkivSpara
                
            Case BTN_OPENPROJ
                ArkivÖppna
        
            Case BTN_NEWPAGE
                SidGuide -1, -1
            
            Case BTN_SAVEPAGE
                SparaHtml

'            Case BTN_EDITPAGE
'                If outProj.ListIndex >= 0 Then
'                    RedigeraSida
'                End If
'
            Case BTN_PAGEPROP
                If outProj.ListIndex >= 0 Then
                    SidGuide outProj.ItemData(outProj.ListIndex), 1
                End If
                
            Case BTN_MOVEPAGE
                SidGuide outProj.ItemData(outProj.ListIndex), 4
                
            Case BTN_DELPAGE
                RaderaSida
        End Select
        ' restore
        ssrToolbar(Index).Value = False
    End If

End Sub


Private Sub ssrToolbar_MouseDown(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)

    ToolbarShift = Shift

End Sub


Private Sub ssrToolbar_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)

    If Index = BTN_SAVEPAGE Then
        If Shift = 0 Then
            sspInfo.Caption = "  " & ButtonInfo(Index)
        ElseIf Shift = vbCtrlMask Then
            sspInfo.Caption = "  " & "Spara alla sidor som HTML"
        ElseIf Shift = vbShiftMask Then
            sspInfo.Caption = "  " & "Spara sida med föräldrar som HTML"
        End If
    Else
        sspInfo.Caption = "  " & ButtonInfo(Index)
    End If
    
End Sub


Private Sub ssrToolbar_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)

    If Visible Then outProj.SetFocus

End Sub



Public Sub SparaHtml()

    Screen.MousePointer = vbHourglass
                If ToolbarShift = 0 Then
                    If outProj.ListIndex >= 0 Then
                        SkapaSida wpSida(outProj.ItemData(outProj.ListIndex))
                    End If
                ElseIf ToolbarShift = vbShiftMask Then
                    If outProj.ListIndex >= 0 Then
                        SkapaSida wpSida(outProj.ItemData(outProj.ListIndex))
                        SparaHtmlFöräldrar wpSida(outProj.ItemData(outProj.ListIndex))
                    End If
                ElseIf ToolbarShift = vbCtrlMask Then
                    Dim i
                    For i = 0 To outProj.ListCount - 1
                        SkapaSida wpSida(i)
                        sspInfo = String(i, ".")
'                        SkapaSida outProj.ItemData(i)
                    Next
                    sspInfo = "Klar!"
                End If
    Screen.MousePointer = vbDefault

End Sub


Public Sub RaderaSida()

    If outProj.ListIndex > 0 Then
        Dim i, s As String
        
        If wpSida(outProj.ListIndex).SubPages Then
            s = " inklusive alla undersidor"
        End If
        i = MsgBox("Är du säker på att du vill ta bort sidan " & Chr(34) & CStr(wpSida(outProj.ListIndex).Title) & Chr(34) & s & "?", vbQuestion Or vbYesNo)
        If i = vbYes Then
            RaderaSida2 wpSida(outProj.ListIndex)
            UppdateraProj
            Modifierad = True
        End If
    End If

End Sub

Public Sub RaderaSida2(wp As WebPage)

    Dim i

    If wp.SubPages > 0 Then
'        For i = 0 To wp.SubPages - 1
'            RaderaSida2 wp.SubPage(i)
'        Next
        While wp.SubPages > 0
            RaderaSida2 wp.SubPage(0)
        Wend
    End If
            
    wp.Parent.RemoveSubPage wp.SubID
    iSidor = iSidor - 1
    For i = wp.Tag To iSidor - 1
        Set wpSida(i) = wpSida(i + 1)
    Next

End Sub


Public Sub VisaFilInfo()

    If InStr(sspInfo.Caption, wpSida(outProj.ListIndex).Filename) = 0 Then
        sspInfo.Caption = "  " & wpSida(outProj.ListIndex).Filename
        If Dir(sWWWKatalog & wpSida(outProj.ListIndex).Filename) = "" Then
            sspInfo.Caption = sspInfo.Caption & " (ej skapad)"
        Else
            sspInfo.Caption = sspInfo.Caption & " (Senast uppdaterad " & Format(FileDateTime(sWWWKatalog & wpSida(outProj.ListIndex).Filename), "Long Date") & ")"
        End If
    End If

End Sub

Public Sub SparaHtmlFöräldrar(wp As WebPage)

    If Not wp.Parent Is Nothing Then
        SkapaSida wp.Parent
        SparaHtmlFöräldrar wp.Parent
    End If

End Sub
