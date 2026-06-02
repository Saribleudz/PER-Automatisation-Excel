Attribute VB_Name = "Module_mapping"

' Recherche le numéro de colonne dont l'en-tête (ligne 1) contient motCle.
' La comparaison est insensible à la casse et partielle (InStr) : inutile de taper
' l'intitulé exact, un fragment suffisant à identifier la colonne de façon unique suffit.
' Retourne 0 si aucune colonne ne correspond — l'appelant doit tester ce cas avant d'écrire.
Function TrouverColonne(ws As Worksheet, motCle As String) As Long
    Dim c As Long
    Dim lastCol As Long

    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    For c = 1 To lastCol
        If InStr(1, LCase(ws.Cells(1, c).Value), LCase(motCle)) > 0 Then
            TrouverColonne = c
            Exit Function
        End If
    Next c

    TrouverColonne = 0
End Function


' Traduit le libellé brut du champ "engagement" du talend en code interne normalisé.
' Les codes sont utilisés partout dans la macro pour piloter l'écriture et la répartition
' des heures sans dépendre de la formulation exacte du formulaire.
'
' Codes retournés :
'   NIV1    ? engagement niveau 1 seul (0–50h)
'   NIV1BIS ? second engagement de niveau 1 (même étudiant, asso ou période différente)
'   NIV1P2  ? engagement combiné niveau 1+2 déclaré en une seule ligne
'   NIV2    ? engagement niveau 2 seul (51–100h, optionnel)
'   INCONNU ? libellé non reconnu (à investiguer dans les données source)
'
' ATTENTION : le test "1+2" doit impérativement précéder le test "niveau 1",
' car le libellé "niveau 1+2" contient la sous-chaîne "niveau 1".
Public Function GetNiveauDepuisLibelle(libelle As String) As String
    Dim txt As String
    txt = LCase(libelle)

    If InStr(txt, "1+2") > 0 Or InStr(txt, "1 + 2") > 0 Then
        GetNiveauDepuisLibelle = "NIV1P2"

    ElseIf InStr(txt, "niveau 1") > 0 Then
        If InStr(txt, "bis") > 0 Then
            GetNiveauDepuisLibelle = "NIV1BIS"
        Else
            GetNiveauDepuisLibelle = "NIV1"
        End If

    ElseIf InStr(txt, "niveau 2") > 0 Then
        GetNiveauDepuisLibelle = "NIV2"

    Else
        GetNiveauDepuisLibelle = "INCONNU"
    End If
End Function


' Construit un dictionnaire numéro étudiant ? numéro de ligne dans la feuille ws.
' Utilisé pour localiser instantanément la ligne d'un étudiant sans parcourir toute la feuille.
'
' Seule la première occurrence de chaque numéro est indexée : en cas de doublon résiduel
' dans la feuille, c'est toujours la ligne la plus haute (= la plus ancienne) qui fait foi.
'
' IMPORTANT : les clés sont normalisées avec CStr() pour éviter un type mismatch entre
' le texte issu du talend (String) et les nombres qu'Excel peut stocker dans la feuille Suivi
' après auto-conversion. Sans cette normalisation, dict.Exists() rate systématiquement
' les étudiants déjà importés depuis CF, ce qui génère des doublons lors du passage CD.
Public Function ConstruireIndexEtudiants(ws As Worksheet, colEtudiant As Long) As Object
    Dim dict As Object
    Dim lastRow As Long
    Dim r As Long
    Dim val As Variant

    Set dict = CreateObject("Scripting.Dictionary")

    lastRow = ws.Cells(ws.Rows.Count, colEtudiant).End(xlUp).Row

    For r = 2 To lastRow
        val = ws.Cells(r, colEtudiant).Value
        If Not IsEmpty(val) Then
            val = CStr(val)                 ' normalisation String (voir note ci-dessus)
            If Not dict.Exists(val) Then
                dict.Add val, r             ' première occurrence = ligne de référence
            End If
        End If
    Next r

    Set ConstruireIndexEtudiants = dict
End Function

