VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "RtfBuffer"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
Option Explicit
DefInt H-I
DefStr S
DefLng L
DefVar V

Const MAX_BUF = &HF000&

Dim sData, hFile, lLof As Long, lOffset As Long, lBufLen As Long
Public Property Get Data() As String

    ' 1) we should be reading from a file
    ' 2) the buffer should not be too large
    If hFile > 0 And Len(sData) < MAX_BUF Then
        Dim sTmp
        
        If (lLof - lOffset) < (MAX_BUF - Len(sData)) Then
            lBufLen = lLof - lOffset + 1
        Else
            lBufLen = MAX_BUF - Len(sData)
        End If
        
        ' read more data
        sTmp = Input(lBufLen, #hFile)
        ' get new offset
        lOffset = Seek(hFile)
        ' clean and add to data string
        sData = RtfClean(sData & sTmp)
        
        ' if at end of file, close file and clear handle
        If lOffset - 1 = lLof Then CloseFile
    End If

    Data = sData

End Property

Public Property Let Data(vNewValue As String)

    If lLof = 0 Then lLof = Len(vNewValue)
    If lOffset = 0 Then lOffset = Len(vNewValue)

    sData = vNewValue

End Property

Public Function OpenFile(sFileName)

    Dim i

    hFile = FreeFile
    
OF_Open:
    On Error Resume Next
    Open sFileName For Input Access Read As #hFile
    i = Err
    On Error GoTo 0
    If i Then
        i = MsgBox("Kan inte öppna fil: " & sFileName & vbCrLf & "Försök igen?", vbInformation Or vbRetryCancel)
        If i <> vbRetry Then Exit Function
        GoTo OF_Open
    End If
    
    ' get length of file
    lLof = LOF(hFile)
    
    ' check if it's too large for one string
    If lLof > MAX_BUF Then
        lBufLen = MAX_BUF
    Else
        lBufLen = lLof
    End If
    
    ' read suitable amount of data
    sData = Input(lBufLen, #hFile)
    ' where are we?
    lOffset = Seek(hFile)
    ' clean the stuff
    sData = RtfClean(sData)
    ' if at end of file, close file and clear handle
    If lOffset - 1 = lLof Then CloseFile

    ' OK!
    OpenFile = 0

End Function

Public Sub CloseFile()

    Close #hFile
    hFile = 0

End Sub

Public Property Get Percent() As Integer

    Dim iTmp

    iTmp = (lOffset - Len(sData)) / lLof * 100
    If iTmp > 100 Then iTmp = 100
    Percent = iTmp

End Property

