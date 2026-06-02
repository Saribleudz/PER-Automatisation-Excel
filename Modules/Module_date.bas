Attribute VB_Name = "Module_date"

' Convertit une valeur brute issue du talend en date VBA exploitable.
' Le talend peut exporter les dates sous plusieurs formes selon la colonne et le navigateur
' utilisé par l'étudiant : cette fonction centralise tous les cas en un seul endroit.
'
' Retourne une vraie Date VBA, ou "" si la valeur est vide ou non convertible.
Function DateTalendToDate(v As Variant) As Variant

    DateTalendToDate = ""

    ' --- (1) Valeur vide ou nulle ---
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If Trim(CStr(v)) = "" Then Exit Function

    ' --- (2) Déjà une date VBA (cas rare mais possible si Excel a auto-converti) ---
    If VarType(v) = vbDate Then
        DateTalendToDate = CDate(v)
        Exit Function
    End If

    ' --- (3) Numéro de série Excel (ex : 46055 = une date stockée comme nombre) ---
    ' Talend exporte parfois les dates en numéro de série au lieu d'une chaîne.
    ' On vérifie que le nombre est dans une plage de dates réaliste avant de convertir.
    If IsNumeric(v) Then
        Dim n As Double
        n = CDbl(v)
        If n >= 1 And n < 2958466 Then        ' entre 01/01/1900 et 31/12/9999
            DateTalendToDate = CDate(n)
            Exit Function
        End If
    End If

    ' --- (4) Chaîne de caractères : formats "YYYY/MM/DD" ou "DD/MM/YYYY" ---
    ' On normalise d'abord les tirets en slashes pour traiter les deux séparateurs.
    ' On distingue les deux formats en regardant si la première partie > 31 (= année en tête).
    Dim s As String, parts() As String
    s = Replace(Trim(CStr(v)), "-", "/")
    parts = Split(s, "/")

    If UBound(parts) = 2 Then
        Dim a As Long, b As Long, c As Long
        a = val(parts(0)): b = val(parts(1)): c = val(parts(2))
        On Error Resume Next
        If a > 31 Then
            DateTalendToDate = DateSerial(a, b, c)   ' format YYYY/MM/DD ? année, mois, jour
        Else
            DateTalendToDate = DateSerial(c, b, a)   ' format DD/MM/YYYY ? on inverse
        End If
        On Error GoTo 0
        Exit Function
    End If

    ' --- Fallback : on laisse VBA essayer de parser la chaîne directement ---
    ' Couvre les formats régionaux non anticipés (ex : "23 mars 2026").
    On Error Resume Next
    If IsDate(s) Then DateTalendToDate = CDate(s)
    On Error GoTo 0

End Function

