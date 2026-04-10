Attribute VB_Name = "modDHTML"
'PutProperty: Informationen in einem Cookie durch Aufrufen
'             dieser Funktion speichern. Der Name der benötigten
'             Eingaben ist eine Kombination von Property und dem Wert
'             der Eigenschaft, die Sie speichern möchten.
'
'    Wahlweise Eingaben sind:
'    expires: Bestimmt ein Datum, das die gültige Lebensdauer der
'             Eigenschaft definiert. Sobald das Ablaufsdatum erreicht wird,
'             wird die Eigenschaft nicht mehr gespeichert oder ausgegeben.

Public Sub PutProperty(objDocument As HTMLDocument, strName As String, vntValue As Variant, Optional Expires As Date)

     objDocument.cookie = strName & "=" & CStr(vntValue) & _
        IIf(CLng(Expires) = 0, "", "; expires=" & Format(CStr(Expires), "ddd, dd-mmm-yy hh:mm:ss") & " GMT") ' & _

End Sub

'GetProperty: Sie können den Wert einer Eigenschaft durch Aufrufen dieser
'             Funktion abrufen. Die benötigte Eingabe ist die benannte Property,
'             und der Rückgabewert der Funktion ist der aktuelle Wert der
'             Eigenschaft. Wenn die Eigenschaft nicht gefunden wird oder
'             abgelaufen ist, ist der Rückgabewert eine leere Zeichenfolge.
'
Public Function GetProperty(objDocument As HTMLDocument, strName As String) As Variant
    Dim aryCookies() As String
    Dim strCookie As Variant
    On Local Error GoTo NextCookie

    'Cookie-Objekt des Dokuments in ein Array von Cookies aufteilen.
    aryCookies = Split(objDocument.cookie, ";")
    For Each strCookie In aryCookies
        If Trim(VBA.Left(strCookie, InStr(strCookie, "=") - 1)) = Trim(strName) Then
            GetProperty = Trim(Mid(strCookie, InStr(strCookie, "=") + 1))
            Exit Function
        End If
NextCookie:
        Err = 0
    Next strCookie
End Function


