Attribute VB_Name = "RtfFunctions"
Option Explicit
DefInt A-Z

    ' RtfMakeHtml: iFormat parameter info
    Const FORMAT_RTF = 1
    Const FORMAT_WORD = 1
    Const FORMAT_EXCEL = 2

Type typeChar
    Bold As Integer
    Italic As Integer
    Font As Boolean
    Size As Integer
    ClrNdx As Integer
    Align As Integer
End Type

Dim iPrgValue As Long, iPrgMax As Long ', sPrgOrg As String
'
' oPTiMiZ3D... ;-)
'
Public Function RtfGetSection(sBuffer As String) As String

    Dim l As Long, lLeft As Long, lRight As Long, iWings
    
    Do
        l = l + 1
        lLeft = InStr(l, sBuffer, "{"): If lLeft = 0 Then lLeft = Len(sBuffer) + 1
        lRight = InStr(l, sBuffer, "}"): If lRight = 0 Then lRight = Len(sBuffer) + 1
        If lLeft < lRight And lLeft <= Len(sBuffer) Then
            iWings = iWings + 1
            l = lLeft
        ElseIf lRight < lLeft And lRight <= Len(sBuffer) Then
            iWings = iWings - 1
            l = lRight
        Else
            KonvDokCancel = True
'            frmKonvDok.txtinfo = frmKonvDok.txtinfo & "Objektet är för stort!" & vbCrLf
            MsgBox "För stort objekt i dokumentet!"
            Exit Function
'            Stop
        End If
    Loop Until iWings = 0
    
    If iWings = 0 Then
        RtfGetSection = Left(sBuffer, l)
        sBuffer = Mid(sBuffer, l + 1)
    End If

End Function

Public Function RtfClean(sBuffer As String) As String

    Const HEX_CODE = "\'"
    Const BACK_SLASH = "\\"

    Dim sTmp As String
    Dim i As Long
        
    sTmp = sBuffer
        
    ' remove CR-LF
    i = InStr(sTmp, vbCrLf)
    While i
        sTmp = Left(sTmp, i - 1) & Mid(sTmp, i + 2)
        i = InStr(sTmp, vbCrLf)
    Wend

    ' convert chars named with hex codes
    i = InStr(sTmp, HEX_CODE)
    While i
        sTmp = Left(sTmp, i - 1) & RtfConvertSpecialChars(Chr(Val("&H" & Mid(sTmp, i + 2, 2)))) & Mid(sTmp, i + 4)
        i = InStr(sTmp, HEX_CODE)
    Wend

    ConvertChar sTmp, "\\", "\"

    RtfClean = sTmp

End Function

'
' oPTiMiZ3D... ;-)
'
Public Function RtfGetText(sBuffer As String) As String

    Dim i As Long, j As Long
    
    j = Len(sBuffer)
    
    i = InStr(sBuffer, "\")
    If i < j And i > 0 Then j = i
    i = InStr(sBuffer, "{")
    If i < j And i > 0 Then j = i
    i = InStr(sBuffer, "}")
    If i < j And i > 0 Then j = i
    
'    For i = 1 To Len(sBuffer)
'        Select Case Mid(sBuffer, i, 1)
'            Case "\", "{", "}"
'                Exit For
'            Case Else
'        End Select
'    Next

    RtfGetText = Left(sBuffer, j - 1)
    sBuffer = Mid(sBuffer, j)

End Function
Public Function RtfGetToken(sBuffer As String) As String

    Dim i As Long, start
    
    For i = 1 To Len(sBuffer)
        Select Case Mid(sBuffer, i, 1)
            Case "\"
                If start Then
                    Exit For
                Else
                    start = i
                End If
            Case " ", "{", "}", ";"
                If start Then Exit For
            Case Else
        End Select
    Next

    RtfGetToken = Mid(sBuffer, start, i - start)
    sBuffer = Mid(sBuffer, i)

End Function


Public Function RtfGetUntilSpace(sBuffer As String) As String

    Dim j

    j = InStr(sBuffer, " ")
    RtfGetUntilSpace = Left(sBuffer, j - 1)
    sBuffer = Mid(sBuffer, j + 1)

End Function

Public Function RtfGetNumberAtEnd(sToken As String) As Long

    Dim i, j, char, num As Long

    If sToken <> "" Then
    
        For i = Len(sToken) To 1 Step -1
            char = Asc(Mid(sToken, i, 1)) - &H30
            If char >= 0 And char <= 9 Then
                num = num + char * (10 ^ j)
                j = j + 1
            Else
                Exit For
            End If
        Next
        
        If Mid(sToken, i, 1) = "-" Then
            num = -num
            i = i - 1
        End If
        
        sToken = Left(sToken, i)
    End If
    
    If j = 0 Then
        RtfGetNumberAtEnd = &HFFFF
    Else
        RtfGetNumberAtEnd = num
    End If

End Function

'
' oPTiMiZ3D... ;-)
'
Private Function RtfMakeBin(sHexCodes As String) As String

    Dim i, sTmp As String, j
    
    Dim bTmp() As Byte
    ReDim bTmp(Len(sHexCodes) / 2) As Byte
    
    For j = 1 To Len(sHexCodes) Step 2
        bTmp(i) = Val("&H" & Mid(sHexCodes, j, 2))
        i = i + 1
    Next
    sTmp = bTmp
    
'    For i = 1 To Len(sHexCodes) Step 2
'        sTmp = sTmp & Chr(Val("&H" & Mid(sHexCodes, i, 2)))
'    Next

    RtfMakeBin = sTmp

End Function

Public Sub RtfSetOLEObject(oleObj As OLE, sBuf As String)

    Dim i

'    Dim hMem As Integer
'    Dim pMem As Long
'    Dim sCpy As String
'    hMem = GlobalAlloc(GMEM_FIXED, Len(sBuf) + &H20)
'    If hMem <> 0 Then
'        pMem = GlobalLock(hMem)
'        pCpy = lstrcpyn(ByVal pMem, ByVal sBuf, ByVal Len(sBuf))
'        GlobalUnlock hMem
'        'oleObj.Data = hMem
'        GlobalFree hMem
'    End If

    ' clean up
    oleObj.Delete

    On Error GoTo RSOO_Err

    ' make temporary file and read...
    Dim f
    f = FreeFile
    If Dir(App.Path & "\~object.ole") <> "" Then Kill App.Path & "\~object.ole"
    Open App.Path & "\~object.ole" For Binary As #f
        Put #f, , sBuf
    Close #f
    Open App.Path & "\~object.ole" For Binary As #f
        oleObj.ReadFromFile f
    Close #f

    ' kewl!

    On Error GoTo 0
    Exit Sub
    
RSOO_Err:
    i = Err
    On Error GoTo 0
    Select Case i
        Case 31037
            MsgBox "Fel i OLE. Kontrollera källfilen och försök igen.", vbCritical
    End Select

End Sub

'
' sRtf      Data in Rich Text Format
' iLevel    How deep into the rtf code?
'
Public Function RtfMakeHtml(ByRef RtfBuf As RtfBuffer, ByVal iLevel, ByVal iFormat, ByVal iFlags) As String
'Public Function RtfMakeHtml(ByRef sRtf As String, ByVal iLevel, ByVal iFormat, ByVal iFlags) As String
   
    ' RtfMakeHtml: iFlag parameter info
    Const FLAG_STAR = 1                     ' sections beginning with '\*'

    ' ready html code
    Dim sHtml As String
    ' temporarly data
    Dim sTmp As String, lNum As Long
    ' what to restore
'    Dim sPlain As String
    Dim sPard As String
    ' current token
    Dim sToken As String
    ' table stuff
    Static iTblColumns, iTblColumn, iTblInRow, iInTbl, iTblGaph
    Static chrChar As typeChar, iColWidth(), iTblInCell()
    Dim chrOldChar As typeChar
    Dim iColX()
    ' link stuff
    Dim bMakeLink As Boolean, i
    ' color table
    Static sClrTable() As String
    Dim iClrIndex, iClrFlag, lClrTmp As Long
    Const CLR_RED = 1, CLR_GREEN = 2, CLR_BLUE = 4, CLR_WORKING = &H80
    ' etc
    Dim sAlign(2) As String
    
    sAlign(vbLeftJustify) = "left"
    sAlign(vbRightJustify) = "right"
    sAlign(vbCenter) = "center"
    
    chrOldChar = chrChar
    
    '=================
    ' RtfBuffer stuff
    '=================
    Dim sRtf As String
    Dim RtfTmp As New RtfBuffer
    '=================

    frmKonvDok.lblinfo = "Konverterar...": DoEvents

    sRtf = RtfBuf.Data

    If KonvDokCancel Then Exit Function

    ' this should not occure
    If Left(sRtf, 1) <> "{" Then Stop
    
    ' remove '{'
    sRtf = Mid(sRtf, 2)
    
    If iFormat = FORMAT_EXCEL Then iInTbl = True
    
    ' do until the section ends
    Do Until sRtf = "}"
    
        ' this should not occure
        If sRtf = "" Then Stop
    
        '=================
        ' RtfBuffer stuff
        '=================
        If iLevel = 0 Then
            RtfBuf.Data = sRtf
            sRtf = RtfBuf.Data
        End If
        '=================
    
        ' show % bar
        If iLevel = 0 Then
            frmKonvDok.sspProgress.FloodPercent = RtfBuf.Percent
'            frmKonvDok.sspProgress.FloodPercent = ((iPrgMax - Len(sRtf)) / iPrgMax) * 100
        End If
        
        ' use cancelled?
        DoEvents
        If KonvDokCancel Then
            Exit Do
        End If
    
        ' this should not occure
        If sRtf = "" Then Stop
        
        '=========
        ' section
        '=========
        If Left(sRtf, 1) = "{" Then
            sTmp = RtfGetSection(sRtf)
            RtfTmp.Data = sTmp
                
'                If iInTbl Then
'                    GoSub RMH_NewCell
'                    GoSub RMH_CellSetFmt
'                End If
            
            sHtml = sHtml & RtfMakeHtml(RtfTmp, iLevel + 1, iFormat, iFlags)
'            sHtml = sHtml & RtfMakeHtml(sTmp, iLevel + 1, iFormat, iFlags)
        
        '==========
        ' hex code
        '==========
        ElseIf Left(sRtf, 2) = "\'" Then
            ' this should be done somewhere else now!
            Stop
            'sHtml = sHtml & RtfConvertSpecialChars(Chr(Val("&H" & Mid(sRtf, 3, 2))))
            'sRtf = Mid(sRtf, 5)
        
        '============
        ' rtf tokens
        '============
        ElseIf Left(sRtf, 1) = "\" Then
            sToken = RtfGetToken(sRtf)
            sToken = LCase(Mid(sToken, 2))
            lNum = RtfGetNumberAtEnd(sToken)
            
            '=====================
            ' special word tokens
            '=====================
            If iFlags And FLAG_STAR Then
                Select Case sToken
                    '=========================
                    ' \*\fldinst - word field
                    '=========================
                    Case "fldinst"
                        sRtf = "{" & LTrim(sRtf)
                        sTmp = Trim(RtfGetSection(sRtf))
                        sRtf = sRtf & "}"
                        Select Case UCase(Mid(RtfGetUntilSpace(sTmp), 2))
                            '================================================
                            ' INCLUDEPICTURE - include a picture (surprise!)
                            '================================================
                            Case "INCLUDEPICTURE"
                                sTmp = RtfGetUntilSpace(sTmp)
                                If Dir(sTmp) <> "" Then
                                    ' copy file! (ignore errors)
                                    frmKonvDok.lblinfo = "Kopierar bildfil...": DoEvents
                                    On Error Resume Next
                                    FileCopy sTmp, sWWWKatalog & Dir(sTmp)
                                    On Error GoTo 0
                                    ' make IMG tag
                                    sHtml = sHtml & "<IMG SRC=""" & LCase(Dir(sTmp)) & """>"
                                End If
                        End Select
                    
                        
                    '======================
                    ' class name of object
                    '======================
                    Case "objclass"
                        sRtf = LTrim(sRtf)
                        sTmp = RtfGetText(sRtf)
                        frmKonvDok.txtinfo = frmKonvDok.txtinfo & "OLE-objekt av typen """ & sTmp & """ påträffat."
                        Select Case sTmp
                            Case "Excel.Sheet.5"
                            Case Else
                                frmKonvDok.txtinfo = frmKonvDok.txtinfo & " (Ignoreras)" & vbCrLf
                                Exit Do
                        End Select
                        frmKonvDok.txtinfo = frmKonvDok.txtinfo & vbCrLf
                        frmKonvDok.oleKonv.Class = sTmp
                        sRtf = LTrim(sRtf)
                    
                    '=============
                    ' object data
                    '=============
                    Case "objdata"
                        If frmKonvDok.oleKonv.Class <> "" Then
                            frmKonvDok.lblinfo = "Läser object...": DoEvents
                            sTmp = LTrim(RtfGetText(sRtf))
                            frmKonvDok.lblinfo = "Återskapar objekt...": DoEvents
                            sTmp = RtfMakeBin(sTmp)
                            RtfSetOLEObject frmKonvDok.oleKonv, sTmp
                            With frmKonvDok.oleKonv
                                frmKonvDok.lblinfo = "Konverterar objekt...": DoEvents
                                .AppIsRunning = True
                                .Format = "Rich Text Format"
                                On Error Resume Next
                                sTmp = .DataText
                                If Err Then
                                    On Error GoTo 0
                                    KonvDokCancel = True
                                    Exit Function
                                End If
                                On Error GoTo 0
                                Open App.Path & "\~object.rtf" For Output As #36
                                    Print #36, sTmp;
                                Close #36
                                .AppIsRunning = False
                                .Close
                                .Delete
                            End With
                            sTmp = RtfClean(sTmp)
                            Set RtfTmp = New RtfBuffer
                            RtfTmp.Data = sTmp
                            sHtml = sHtml & "<TABLE BORDER=1 WIDTH=""100%"">" & RtfMakeHtml(RtfTmp, iLevel + 1, FORMAT_EXCEL, 0) & "</TABLE>"
'                            sHtml = sHtml & "<TABLE BORDER=1 WIDTH=""100%"">" & RtfMakeHtml(sTmp, iLevel + 1, FORMAT_EXCEL, 0) & "</TABLE>"
                        End If
                        
                    '===========================
                    ' ignore unsupported tokens
                    '===========================
                    Case Else
                End Select
            
            '=================
            ' standard tokens
            '=================
            Else
                Select Case sToken
                    '====================
                    ' word tokens follow
                    '====================
                    Case "*"
                        iFlags = iFlags Or FLAG_STAR
                        
                    '===========================================
                    ' these tokens begin sections we can ignore
                    '===========================================
                    Case "info", "creatim", "fonttbl", "stylesheet"
                        Exit Do
                    Case "pict"
                        frmKonvDok.txtinfo = frmKonvDok.txtinfo & "Bild funnen (Ignoreras)" & vbCrLf
                        Exit Do
                    
                    '================================
                    ' \colortbl - Define color table
                    '================================
                    Case "colortbl"
                        iClrFlag = CLR_WORKING
                        iClrIndex = 0
                    
                    '================================
                    ' \red \green \blue - rgb colors
                    '================================
                    Case "red"
                        If iClrFlag And CLR_RED Then GoSub RMH_NewColor
                        lClrTmp = lClrTmp Or (lNum * &H10000)
                        iClrFlag = iClrFlag Or CLR_RED
                    Case "green"
                        If iClrFlag And CLR_GREEN Then GoSub RMH_NewColor
                        lClrTmp = lClrTmp Or (lNum * &H100)
                        iClrFlag = iClrFlag Or CLR_GREEN
                    Case "blue"
                        If iClrFlag And CLR_BLUE Then GoSub RMH_NewColor
                        lClrTmp = lClrTmp Or lNum
                        iClrFlag = iClrFlag Or CLR_BLUE
                        
                    '=================
                    ' \cf - set color
                    '=================
                    Case "cf"
                        If lNum > 0 Then
                            chrChar.Font = True
                            chrChar.ClrNdx = lNum - 1
                            sHtml = sHtml & "<FONT COLOR=""#" & sClrTable(chrChar.ClrNdx) & """>"
                        ElseIf lNum = -1 Then
                            If chrChar.Font Then
                                sHtml = sHtml & "</FONT>"
                                chrChar.Font = False
                                chrChar.Size = 0
                                chrChar.ClrNdx = 0
                            End If
                        End If
                        
                    '================================
                    ' \b \i - Bold/Italics
                    '================================
                    Case "b", "i"
                        If lNum = 0 Then
                            If iInTbl And iTblColumn < iTblColumns Then
                                If iTblInCell(iTblColumn) Then
                                    sHtml = sHtml & "<" & sToken & ">"
                                End If
                            Else
'                            If (Not iInTbl) Or iTblInCell(iTblColumn) Then
                                sHtml = sHtml & "<" & sToken & ">"
                            End If
                            If sToken = "b" Then
                                chrChar.Bold = False
                            ElseIf sToken = "i" Then
                                chrChar.Italic = False
                            End If
                        Else
                            If iInTbl And iTblColumn < iTblColumns Then
                                If iTblInCell(iTblColumn) Then
                                    sHtml = sHtml & "<" & sToken & ">"
                                End If
                            Else
'                            If (Not iInTbl) Or iTblInCell(iTblColumn) Then
                                sHtml = sHtml & "<" & sToken & ">"
                            End If
                            'sPlain = sPlain & "</" & sToken & ">"
                            If sToken = "b" Then
                                chrChar.Bold = True
                            ElseIf sToken = "i" Then
                                chrChar.Italic = True
                            End If
                        End If
                        
                    '================================
                    ' \fs - Font size
                    '================================
                    Case "fs"
                        If lNum > 0 Then
                            ' every 8th half point
                            lNum = CInt((lNum - 24) / 8)
                        End If
                        If lNum = 0 Then
                            If chrChar.Font Then
                                sHtml = sHtml & "</FONT>"
                                chrChar.Font = False
                                chrChar.Size = 0
                                chrChar.ClrNdx = 0
                            End If
                        Else
                            sTmp = CStr(lNum)
                            If lNum > 0 Then sTmp = "+" & sTmp
                            sHtml = sHtml & "<FONT SIZE=" & sTmp & ">"
                            chrChar.Font = True
                            chrChar.Size = lNum
                        End If
                        'sPlain = sPlain & "</FONT>"
                    
                    '==========================
                    ' \ql \qr \qc - align text
                    '==========================
                    
                    ' no reason this would come up when it's default...
                    'Case "ql"
                    '    chrChar.Align = vbLeftJustify
                    '    If Not iInTbl Then
                    '        sHtml = sHtml & "<P ALIGN=left>"
                    '    End If
                    ' this doesn only work on pictures...
                    Case "qr"
                        chrChar.Align = vbRightJustify
                    '    If Not iInTbl Then
                    '        sHtml = sHtml & "<P ALIGN=right>"
                    '    End If
                    Case "qc"
                        chrChar.Align = vbCenter
                        If Not iInTbl Then
                            sHtml = sHtml & "<CENTER>"
                            sPard = sPard & "</CENTER>"
                        End If
                    
                    '==========================
                    ' \tab - Insert a tab here
                    '==========================
                    Case "tab"
                        sHtml = sHtml & " "
                        
                    '=======================================
                    ' \plain - Restore character properties
                    '=======================================
                    Case "plain"
                        'sHtml = sHtml & sPlain
                        'sPlain = ""
                        GoSub RMH_CellRestoreFmt
                        chrChar.Bold = False
                        chrChar.Italic = False
                        chrChar.Font = False
                        chrChar.Size = 0
                        chrChar.ClrNdx = 0
                        
                    '======================================
                    ' \pard - Restore paragraph properties
                    '======================================
                    Case "pard"
                        If chrChar.Align <> vbLeftJustify Then
'                            sHtml = sHtml & "</P>"
                            chrChar.Align = vbLeftJustify
                        End If
                        If iTblInRow Or (Not iInTbl) Then
                            sHtml = sHtml & sPard
                            sPard = ""
                        End If
                        
                    '=========================
                    ' \par - End of paragraph
                    '=========================
                    Case "par"
                        'sHtml = sHtml & "<P>"
                        ' dad prefered newline not new paragraph...
                        sHtml = sHtml & "<BR>"
                        
                    '===================================
                    ' \line - New line inside paragraph
                    '===================================
                    Case "line"
                        sHtml = sHtml & "<BR>"
                        
                    '==================================
                    ' \ul - We use this to make links!
                    '==================================
                    Case "ul"
                        ' set flag and the rest will be taken care of below
                        bMakeLink = True
                        
                    '===============================================
                    ' \trowd - reset table
                    ' \intbl - tell the world we're inside a table!
                    '===============================================
                    Case "trowd", "intbl"
                        ' if this is the first row
                        If Not iInTbl Then
                            sHtml = sHtml & "<TABLE>"
                            iInTbl = True
                        End If
                        
                        ' if the token is \trowd we should reset some stuff
                        If sToken = "trowd" Then
                            iTblGaph = 0
                            iTblColumns = 0: iTblColumn = 0
                            'GoSub RMH_CellSetFmt
                        Else
                            ' if we hasn't begun a row yet, do so
                            If Not iTblInRow Then
                                sHtml = sHtml & vbCrLf & "<TR>"
                                iTblInRow = True
                                GoSub RMH_MakeCell
                            End If
                        End If
                    
                    
                    '===============================
                    ' \trgaph - space between cells
                    '===============================
                    Case "trgaph"
                        iTblGaph = lNum
                    
                    '=============================
                    ' \trleft - table left margin
                    '=============================
                    Case "trleft"
                        ReDim Preserve iColX(iTblColumns + 1)
                        iColX(0) = lNum
                    
                    '==============================
                    ' \cellx - tell the cell width
                    '==============================
                    Case "cellx"
                        ReDim Preserve iColWidth(iTblColumns)
                        ReDim Preserve iColX(iTblColumns + 1)
                        ReDim iTblInCell(iTblColumns)
                        iColX(iTblColumns + 1) = lNum
                        iColWidth(iTblColumns) = (iColX(iTblColumns + 1) - iColX(iTblColumns) - iTblGaph) / Screen.TwipsPerPixelX
                        iTblColumns = iTblColumns + 1
                    
                    '=====================
                    ' \cell - end-of-cell
                    '=====================
                    Case "cell"
                        GoSub RMH_CellRestoreFmt
                        sHtml = sHtml & "</TD>" & vbTab
                        If iTblColumn < iTblColumns Then iTblColumn = iTblColumn + 1
                        If iTblColumn < iTblColumns Then GoSub RMH_MakeCell
                        
                    '===================
                    ' \row - end-of-row
                    '===================
                    Case "row"
                        ReDim iTblInCell(iTblColumns)
                        ' if the columns on a row are too few... hmmm...
                        If iTblColumn <> iTblColumns Then
                            i = MsgBox("Du har sammansatta kolumner i ditt dokument." & vbCrLf & "För bättre resultat, arrangera om dina tabeller.", vbOKCancel Or vbInformation Or vbDefaultButton2)
                            If i <> vbOK Then KonvDokCancel = True
                            '& vbCrLf & "(" & CStr(iTblColumn) & "/" & CStr(iTblColumns) & ")"
                        End If
                        'Stop
                        iTblColumn = 0
                        iTblInRow = False
                        
                    '===========================
                    ' ignore unsupported tokens
                    '===========================
                    Case Else
                End Select ' sToken
            End If ' iFlags And FLAG_STAR
        
        '==============
        ' normal text!
        '==============
        Else
            sTmp = RtfGetText(sRtf)
            
            If iInTbl And (Not iTblInRow) And Trim(sTmp) <> "" Then
                iInTbl = False
                sHtml = sHtml & "</TABLE>"
            End If
            
            If iFlags And FLAG_STAR Then
                ' igore
            ElseIf bMakeLink Then
                sTmp = LTrim(sTmp)
                If sTmp <> "" Then
                    i = InStr(sTmp, ";")
                    If i Then
                        sHtml = sHtml & "<A HREF=""" & Left(sTmp, i - 1) & """>"
                        sTmp = Mid(sTmp, i + 1)
                        If LCase(Right(RTrim(sTmp), 4)) = ".gif" Or LCase(Right(RTrim(sTmp), 4)) = ".jpg" Then
                            sHtml = sHtml & "<IMG SRC=""" & RTrim(sTmp) & """"
                            If chrChar.Align > 0 Then
                                sHtml = sHtml & " ALIGN=" & sAlign(chrChar.Align)
                            End If
                            sHtml = sHtml & ">"
                        Else
                            sHtml = sHtml & sTmp
                        End If
                        sHtml = sHtml & "</A>"
                    Else
                        sTmp = RTrim(sTmp)
                        If LCase(Right(sTmp, 4)) = ".gif" Or LCase(Right(sTmp, 4)) = ".jpg" Then
                            sHtml = sHtml & "<IMG SRC=""" & sTmp & """"
                            If chrChar.Align > 0 Then
                                sHtml = sHtml & " ALIGN=" & sAlign(chrChar.Align)
                            End If
                            sHtml = sHtml & ">"
                        Else
                            'MsgBox "Understrykning innehåller ogiltig länk: " & Chr(34) & sTmp & Chr(34), vbInformation
                            'sHtml = sHtml & "<A HREF=""" & Left(sTmp, i - 1) & """>" & Mid(sTmp, i + 1) & "</A>"
                            sHtml = sHtml & "<UL>" & sTmp & "</UL>"
                        End If
                    End If
                End If
                bMakeLink = False
            ElseIf iClrFlag > 0 Then
                ' do nothing
            Else
                sToken = sTmp
                GoSub RMH_MakeCell
                sHtml = sHtml & sToken
            End If
        End If ' left(sRtf,x)
        
        sTmp = Left(LTrim(sRtf), 1)
        If sTmp = "\" Or sTmp = "{" Then sRtf = LTrim(sRtf)
    Loop

    If iLevel = 0 And iInTbl Then sHtml = sHtml & "</TABLE>"

    GoSub RMH_CellRestoreFmt
    chrChar = chrOldChar
    RtfMakeHtml = sHtml & sPard '& vbCrLf

    Exit Function
    
RMH_CellSetFmt:
    If chrChar.Bold Then sHtml = sHtml & "<B>"
    If chrChar.Italic Then sHtml = sHtml & "<I>"
    If chrChar.Font Then
        sHtml = sHtml & "<FONT "
        If chrChar.Size <> 0 Then
            sTmp = CStr(chrChar.Size)
            If chrChar.Size > 0 Then sTmp = "+" & sTmp
            sHtml = sHtml & "SIZE=" & sTmp
        End If
        If chrChar.ClrNdx > 0 Then
            sHtml = sHtml & "COLOR=""#" & sClrTable(chrChar.ClrNdx) & """"
        End If
        sHtml = sHtml & ">"
    End If
'    If chrChar.Align > 0 Then sHtml = sHtml & "<P ALIGN=" & sAlign(chrChar.Align) & ">"
    Return

RMH_CellRestoreFmt:
    If chrChar.Bold Then sHtml = sHtml & "</B>"
    If chrChar.Italic Then sHtml = sHtml & "</I>"
    If chrChar.Font Then sHtml = sHtml & "</FONT>"
'    If chrChar.Align > 0 Then sHtml = sHtml & "</P>"
    Return

RMH_NewCell:
    If iTblColumn < iTblColumns Then
        sHtml = sHtml & "<TD VALIGN=top"
        If iColWidth(iTblColumn) > 0 Then
            sHtml = sHtml & " WIDTH=" & CStr(iColWidth(iTblColumn))
        End If
        If chrChar.Align = vbCenter Then
            sHtml = sHtml & " ALIGN=" & sAlign(chrChar.Align)
        End If
        sHtml = sHtml & ">"
    Else
        Debug.Print "Faaaan"
    End If
    Return

RMH_NewColor:
    ReDim Preserve sClrTable(iClrIndex) As String
    sClrTable(iClrIndex) = Hex(lClrTmp)
    i = Len(sClrTable(iClrIndex))
    If i < 6 Then
        sClrTable(iClrIndex) = String(6 - i, "0") & sClrTable(iClrIndex)
    End If
    lClrTmp = 0
    iClrFlag = CLR_WORKING
    iClrIndex = iClrIndex + 1
    Return

RMH_MakeCell:
                If iInTbl And iTblInRow And iTblColumn < iTblColumns Then
                    If Not iTblInCell(iTblColumn) Then
                        iTblInCell(iTblColumn) = True
                        GoSub RMH_NewCell
                        GoSub RMH_CellSetFmt
                    End If
                End If
    Return

End Function

Public Function RtfConvDoc(sDoc As String) As String

    Dim sTmp As String, f, i, sFmt As String
    Dim RtfBuf As New RtfBuffer
    
    KonvDokCancel = False
    
    sFmt = LCase(sDoc)
    i = InStr(sFmt, ".")
    While i
        sFmt = Mid(sFmt, i + 1)
        i = InStr(sFmt, ".")
    Wend
    
    frmKonvDok.lblinfo = "Läser in fil... "
    frmKonvDok.txtinfo = frmKonvDok.txtinfo & "Fil: " & sDoc & vbCrLf
    frmKonvDok.Show
    DoEvents
    
    f = FreeFile
    
    Select Case sFmt
        '======================
        ' word/excel documents
        '======================
        Case "doc", "xls"
        
            With frmKonvDok.oleKonv
                If FileLen(sDoc) > &H8000& Then
                    i = MsgBox("Den här filen kan vara för stor för SiteWorks. Välj OK om du vill försöka konvertera, Avbryt för att återgå utan att konvertera filen." & vbCrLf & "(Du kan läsa obegränsat stora filer om du sparar i RTF-format)", vbOKCancel Or vbInformation Or vbDefaultButton2)
                    If i <> vbOK Then GoTo RCD_Slut
                End If
            
                ' läs in fil via OLE
RCD_Retry:
                Screen.MousePointer = vbHourglass
                On Error Resume Next
                .CreateEmbed sDoc
                i = Err
                On Error GoTo 0
                Screen.MousePointer = vbDefault
                If i Then
                    Select Case i
                        ' file not found
                        Case 31039
                            i = MsgBox("Kan inte hitta fil: " & sDoc, vbRetryCancel Or vbDefaultButton2)
                            Select Case i
                                Case vbRetry
                                    GoTo RCD_Retry
                                Case vbCancel
                                    GoTo RCD_Slut
                            End Select
                        Case 31028
                            i = MsgBox("Slut på minne. Stäng onödiga aktiva program och försök igen.", vbRetryCancel Or vbDefaultButton2)
                            Select Case i
                                Case vbRetry
                                    GoTo RCD_Retry
                                Case vbCancel
                                    GoTo RCD_Slut
                            End Select
                        Case Else
                            Debug.Print i, Error(i)
                            i = MsgBox("Okänt fel!" & vbCrLf & " Fel " & CStr(i) & ": " & Error(i), vbRetryCancel Or vbDefaultButton2)
                            Select Case i
                                Case vbRetry
                                    GoTo RCD_Retry
                                Case vbCancel
                                    GoTo RCD_Slut
                            End Select
                    End Select
                End If
                DoEvents
                ' starta värdprogram
                .AppIsRunning = True
                ' hämta RTF-text
                .Format = "Rich Text Format"
                On Error Resume Next
                sTmp = .DataText
                i = Err
                On Error GoTo 0
                If i Then
                    Select Case i
                        ' out of memory
                        Case 31001
                            MsgBox "Dokumentet är för stort." & vbCrLf & "Ta bort bilder och onödiga objekt, eller spara i RTF-format.", vbExclamation
                            GoTo RCD_Slut
                        Case 31028
                            i = MsgBox("Slut på minne. Stäng onödiga aktiva program och försök igen.", vbRetryCancel Or vbDefaultButton2)
                            Select Case i
                                Case vbRetry
                                    GoTo RCD_Retry
                                Case vbCancel
                                    GoTo RCD_Slut
                            End Select
                        Case Else
                            Debug.Print i, Error(i)
                            i = MsgBox("Okänt fel!" & vbCrLf & " Fel " & CStr(i) & ": " & Error(i), vbRetryCancel Or vbDefaultButton2)
                            Select Case i
                                Case vbRetry
                                    GoTo RCD_Retry
                                Case vbCancel
                                    GoTo RCD_Slut
                            End Select
                    End Select
                End If
                ' stäng
                .AppIsRunning = False
                .Close
                .Delete
            End With
            frmKonvDok.lblinfo = "Rensar data...": DoEvents
            
            f = FreeFile
            Open App.Path & "\~conv.rtf" For Output As #f
                Print #f, sTmp;
            Close #f
            
'            sTmp = RtfClean(sTmp)
'            iPrgMax = Len(sTmp)
            
            RtfBuf.Data = RtfClean(sTmp)
            
            If sFmt = "doc" Then
                RtfConvDoc = RtfMakeHtml(RtfBuf, 0, FORMAT_WORD, 0)
'                RtfConvDoc = RtfMakeHtml(sTmp, 0, FORMAT_WORD, 0)
            ElseIf sFmt = "xls" Then
                RtfConvDoc = "<TABLE BORDER=1 WIDTH=""100%"">" & RtfMakeHtml(RtfBuf, 0, FORMAT_EXCEL, 0) & "</TABLE>"
'                RtfConvDoc = "<TABLE BORDER=1 WIDTH=""100%"">" & RtfMakeHtml(sTmp, 0, FORMAT_EXCEL, 0) & "</TABLE>"
            Else
                RtfConvDoc = RtfMakeHtml(RtfBuf, 0, -1, 0)
'                RtfConvDoc = RtfMakeHtml(sTmp, 0, -1, 0)
            End If
        
        '===============================
        ' rtf documents (saved by word)
        '===============================
        Case "rtf"
'            Open sDoc For Input As #f
'                sTmp = Input(LOF(f), #f)
'            Close #f
'            frmKonvDok.lblinfo = "Rensar data...": DoEvents
'            sTmp = RtfClean(sTmp)
'            iPrgMax = Len(sTmp)
            RtfBuf.OpenFile sDoc
            RtfConvDoc = RtfMakeHtml(RtfBuf, 0, FORMAT_RTF, 0)
'            RtfConvDoc = RtfMakeHtml(sTmp, 0, FORMAT_RTF, 0)
        
        Case Else
            Stop
    End Select
    
RCD_Slut:
    If KonvDokCancel Then RtfConvDoc = ""
    Unload frmKonvDok
    
End Function

Public Function RtfConvertSpecialChars(sBuf As String) As String

    ConvertChar sBuf, "Å", "&Aring;"
    ConvertChar sBuf, "Ä", "&Auml;"
    ConvertChar sBuf, "Ö", "&Ouml;"
    ConvertChar sBuf, "å", "&aring;"
    ConvertChar sBuf, "ä", "&auml;"
    ConvertChar sBuf, "ö", "&ouml;"

    RtfConvertSpecialChars = sBuf

End Function

Public Sub ConvertChar(sBuf As String, sOldChar As String, sNewChar As String)

    Static i

    i = InStr(sBuf, sOldChar)
    While i
        sBuf = Left(sBuf, i - 1) & sNewChar & Mid(sBuf, i + Len(sOldChar))
        i = InStr(i, sBuf, sOldChar)
    Wend

End Sub
