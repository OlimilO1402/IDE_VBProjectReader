VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VBFile"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'Diese Klasse stellt eine VB-Datei mit standard Datei in String lese und schreib routinen
Private m_PFN     As String       'Der Dateiname
'Private m_OFile() As String ' As Collection 'speichert Alle Zeilen der Originaldatei, untouched copy
Private m_OFile   As ListOfString 'speichert Alle Zeilen der Originaldatei, untouched copy
Private m_Lines   As ListOfString
'Private m_Lines() As String     ' As Collection 'speichert alle Zeilen der Datei, working copy
'Private m_Comms() As VBComment  'String 'Collection 'speichert alle Kommentare
Private m_Comms  As ListOfString
'Private m_Comms   As ListOfVBCodeElem
Public Event ParseProgress(ByVal percent As Double)

Private Sub Class_Initialize()
    'Clear
    Set m_OFile = New ListOfString
    Set m_Comms = New ListOfVBCodeElem
End Sub

Public Sub Clear()
    Class_Initialize
    'Listen
    'Set m_OFile = New Collection
    'Set m_Lines = New Collection
    'Set m_Comms = New Collection
End Sub

Public Property Get pfn() As String
    pfn = m_PFN
End Property

Public Sub ReadFile(StrPFN As String)
'Dim sLine As String
    m_PFN = StrPFN
    Clear
'Try: On Error GoTo Finally
    'OM 2016_10_31: OK für vbCrLf geht das folgende gut aber für vbCr oder vbLf geht es schief
    'deshalb nicht mit Line Input arbeiten, sondern per Get den gesamten String einlesen
    'Open mPFN For Input As #FNr
    'Do While Not EOF(FNr)
    '  Line Input #FNr, sLine
    '  mOFile.Add sLine
    '  mLines.Add sLine
    'Loop
'    Dim FNr As Integer: FNr = FreeFile
    
'    Open mPFN For Binary Access Read As FNr
'    Dim sFile As String: sFile = String$(LOF(FNr), Chr$(0))
'    Get #FNr, , sFile
    
    'm_OFile = Split(sFile, GetLineSeparator(sFile))
    m_OFile.ReadFromFile m_PFN
    m_OFile.CloneTo m_Lines
    'm_Lines = m_OFile
    'm_Comms = m_Lines
    ReDim m_Comms(0 To UBound(m_Lines))
    'Dim i As Long
    'For i = 0 To UBound(m_OFile)
    '    m_Lines.Add m_OFile(i)
    'Next

'Finally:
'    Close #FNr
End Sub
Public Sub ParseIt() 'As Boolean
    RemoveComms
    RemoveNewLine
End Sub
'Private Function GetLineSeparator(sFile As String) As String
'    Dim u1 As Long: u1 = UBound(Split(sFile, vbCrLf))
'    Dim u2 As Long: u2 = UBound(Split(sFile, vbCr))
'    Dim u3 As Long: u3 = UBound(Split(sFile, vbLf))
'    Dim u As Long: u = Max(u1, Max(u2, u3))
'    GetLineSeparator = IIf(u = u1, vbCrLf, IIf(u = u2, vbCr, vbLf))
'End Function
Public Sub SaveToFile(StrLines As String)
    Dim FNr As Integer: FNr = FreeFile
Try: On Error GoTo Finally
    Open m_PFN For Binary Access Write As #FNr
    Put #FNr, , StrLines
Finally:
    Close #FNr
End Sub

Public Property Get OrigFile() As ListOfString
    Set OrigFile = m_OFile
End Property
'Public Function OrigFile() As String
'    Dim StrL As String
'    Dim sb As New StringBuilder
'    For Each StrL In mOFile
'      'GetOrigFile = GetOrigFile & StrL & vbCrLf
'      sb.Append CStr(StrL) & vbCrLf
'    Next
'    GetOrigFile = sb.ToString
'    OrigFile = m_OFile.ToStr 'Join(m_OFile, vbCrLf)
'End Function
Public Function WorkLines() As String
'    Dim StrL 'As String
'    Dim sb As New StringBuilder
'    For Each StrL In m_Lines
'        sb.Append StrL & vbCrLf
'    Next
'    GetWorkLines = sb.ToString
    WorkLines = Join(m_Lines, vbCrLf)
End Function
Public Function Comments() As String
    'GetComments = Join(m_Comms, vbCrLf)
    Dim Comment As VBComment
    Dim sb As New StringBuilder
    Dim i As Long
    For i = 0 To UBound(m_Comms)
        Set Comment = m_Comms(i)
        If Comment Is Nothing Then
            sb.AppendLine ""
        Else
            sb.AppendLine Comment.Comment
        End If
    Next
    Comments = sb.ToString
End Function

Friend Property Get pOrigFile() As Long
    pOrigFile = ArrPtr(m_OFile)
End Property

Friend Property Get pLines() As Long
    pLines = StrArrPtr(m_Lines)
End Property
'Public Property Get Lines() As Collection
'    Set Lines = m_Lines
'End Property

Friend Property Get pComms() As Long
    pComments = ArrPtr(m_Comms)
End Property
'Public Property Get Comments() As Collection
'    Set Comments = m_Comms
'End Property
'
'Alle Kommentare aus dem Quellcode komplett entfernen, da störend für den Algo
Public Sub RemoveComms()
    Dim i As Long, u As Long, m As Long, sLine As String
    Dim ComPos As Long, strCom As String * 1
    Dim StrPos As Long, strStr As String * 1
    Dim AComment As VBComment
    strCom = "'": strStr = """" 'Chr$(34)
    'von hinten durchwandern, da Zeilen entfernt werden
    'nein Zeilen nicht komplett entfernen, lieber Leerzeilen einfügen
    u = UBound(m_Lines) '.Count
    For i = u To 0 Step -1
        sLine = Trim(m_Lines(i))
        'StrLine = Trim(StrLine)
        ComPos = InStr(1, sLine, "'", vbTextCompare)
        If ComPos > 0 Then 'ja, Kommentarzeichen in der zeile
            If ComPos = 1 Then 'die ganze Zeile entfernen
                'jetzt kein Trim!!
                sLine = m_Lines(i)
                ComPos = InStr(1, StrLine, "'", vbTextCompare)
                Set AComment = New VBComment
                AComment.LineNr = i
                AComment.LinePos = 0
                AComment.Comment = mLines(i) 'der Kommentar ist die ganze Zeile
                Set m_Comms(i) = AComment
'                If m_Comms.Count = 0 Then
'                    m_Comms.Add AComment
'                Else
'                    m_Comms.Add AComment, , 1
'                End If
                'm_Lines.Add "", , i
                'm_Lines.Remove (i + 1)
                m_Lines(i) = ""
            Else
                'das ' zeichen könnte auch in einem String vorkommen, deshalb
                'wenn Kommentar, dann nach allen """ suchen, wenn ungerade Anzahl von """"
                'dann an dieser Pos ist kein Kommentarzeichen, weiter hinten  schauen
                sLine = m_Lines(i)
                ComPos = InStr(1, sLine, "'", vbTextCompare)
                'kommt vor dem ' ein " ?
                StrPos = InStr(1, Left$(sLine, ComPos), strStr, vbTextCompare)
                If StrPos = 0 Then 'kein String vor dem Kommentar
                    Set AComment = New VBComment
                    AComment.LineNr = i
                    AComment.LinePos = ComPos
                    AComment.LineHasCode = True
                    AComment.Comment = Right$(sLine, Len(sLine) - ComPos + 1)
                    Set m_Comms(i) = AComment
'                    If m_Comms.Count = 0 Then
'                        m_Comms.Add AComment
'                    Else
'                        m_Comms.Add AComment, , 1
'                    End If
                    'den Kommentar aus der Zeile entfernen
                    'd.h. die Zeile kürzen, an der Stelle aus der Liste enfernen
                    'und die gekürzte Zeile wieder einfügen
                    'm_Lines.Add StrLine, , i
                    'm_Lines.Remove (i + 1)
                    m_Lines(i) = Left$(sLine, ComPos - 1)
                Else ' ja Stringzeichen vor dem Kommentar
                    'die Zeile könnte theoretisch so aussehen:
                    'strStr = "'" & "SomeStrings" & "'" ' hier ein Kommentar
                    'zähle wieviele?
                    If IsOdd(GetHowMuchStrBeforeCom(Left$(sLine, ComPos))) Then
                        'ein ungerade Anzahl von strStr, d.h.: es handelt sich gar nicht
                        'um einen Kommentar, das Kommentarzeichen ist Teil eines Strings.
                        'aber weiter hinten könnte noch ein Kommentar kommen
                        'also die Zeile weiterdurchsuchen
                        'die zeile solange durchwandern, bis IsOdd = false oder Compos = 0
                        'hier auch für gesamte f möglich
                        ComPos = InStr(ComPos + 1, sLine, strCom, vbTextCompare)
                        Do While ComPos > 0
                            ComPos = InStr(ComPos + 1, sLine, strCom, vbTextCompare)
                            'befindet sich überhaupt ein Kommentar in dem String?
                            If ComPos > 0 Then 'ja da ist einer
                                'VBCode = Left$(StrLine, ComPos - 1)
                                'm = GetHowMuchStrBeforeCom(VBCode)
                                m = GetHowMuchStrBeforeCom(Left$(sLine, ComPos - 1))
                                If Not IsOdd(m) Then
                                    Set AComment = New VBComment
                                    AComment.LineNr = i
                                    AComment.LinePos = ComPos
                                    AComment.LineHasCode = True
                                    AComment.Comment = Right$(sLine, Len(sLine) - ComPos + 1)
                                    Set m_Comms(i) = AComment
'                                    If m_Comms.Count = 0 Then
'                                        m_Comms.Add AComment
'                                    Else
'                                        m_Comms.Add AComment, , 1
'                                    End If
                                    'm_Lines.Add StrLine, , i
                                    'm_Lines.Remove (i + 1)
                                    m_Lines(i) = Left$(sLine, ComPos - 1)
                                    Exit Do
                                End If
                            End If
                            ComPos = InStr(ComPos + 1, sLine, strCom, vbTextCompare)
                        Loop
                    Else
                        'es gibt zwar einen String vor dem kommentar aber hier ist ein echter Kommentar
                        Set AComment = New VBComment
                        AComment.LineNr = i
                        AComment.LinePos = ComPos
                        AComment.LineHasCode = True
                        AComment.Comment = Right$(StrLine, Len(StrLine) - ComPos + 1)
                        Set m_Comms(i) = AComment
'                        If mComms.Count = 0 Then
'                            m_Comms.Add AComment
'                        Else
'                            m_Comms.Add AComment, , 1
'                        End If
                        'den Kommentar aus der Zeile entfernen
                        'd.h. die Zeile kürzen, an der Stelle aus der Liste enfernen
                        'und die gekürzte Zeile wieder einfügen
                        m_Lines(i) = Left$(sLine, ComPos - 1)
'                        m_Lines.Add StrLine, , i
'                        m_Lines.Remove (i + 1)
                    End If
                End If
            End If
        End If
    Next
End Sub
Private Function GetHowMuchStrBeforeCom(StrLine As String) As Long
    'gibt die Anzahl der " in StrLine zurück
    Dim i As Long
    Dim strStr As String * 1: strStr = Chr$(34) '  """"
    Dim StrPos As Long: StrPos = InStr(StrPos + 1, StrLine, strStr, vbTextCompare)
    Do While StrPos > 0
        GetHowMuchStrBeforeCom = GetHowMuchStrBeforeCom + 1
        StrPos = InStr(StrPos + 1, StrLine, strStr, vbTextCompare)
    Loop
End Function

Public Sub RemoveNewLine()
    Dim i As Long, NwLPos As Long
    Dim StrLine As String, strNwL As String * 2
    Dim oldLine As String
    strNwL = " _"
    'nach allen " _" suchen und entfernen,
    'in jeder Zeile nur ein " _" möglich
    'von hinten, da Zeilen gelöscht werden
    For i = mLines.Count To 1 Step -1
        StrLine = mLines(i)
        NwLPos = InStr(1, StrLine, strNwL, vbTextCompare)
        If NwLPos > 0 Then 'Ja " _"-Zeichen ist drin
            'das Zeichen muß am Ende der Zeile stehen
            If NwLPos = Len(StrLine) - 1 Then
                StrLine = RTrim(StrLine)
                StrLine = Left$(StrLine, Len(StrLine) - 1) + LTrim(oldLine)
                'jetzt den string vor position i einfügen,
                'und i+1 und i+2 (bzw. (i+1)) löschen
                Call mLines.Add(StrLine, , i)
                mLines.Remove (i + 1)
                mLines.Remove (i + 1)
            End If
        End If
        oldLine = StrLine
    Next
End Sub

