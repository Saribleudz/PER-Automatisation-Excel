Attribute VB_Name = "Module_Qualite"
Sub VerifierQualite(wbTalend As Workbook, wsSuivi As Worksheet, dateImport As Date)

    Application.DisplayAlerts = False

    Dim wsLog As Worksheet
    On Error Resume Next
    Set wsLog = ThisWorkbook.Worksheets("LOG_QUALITE")
    On Error GoTo 0
    If wsLog Is Nothing Then Exit Sub

    Dim lastLeft As Long, lastRight As Long
    lastLeft = wsLog.Cells(wsLog.Rows.Count, 1).End(xlUp).Row
    lastRight = wsLog.Cells(wsLog.Rows.Count, 10).End(xlUp).Row
    Dim currentRow As Long
    currentRow = IIf(lastLeft > lastRight, lastLeft, lastRight) + 2

    With wsLog.Range(wsLog.Cells(currentRow, 1), wsLog.Cells(currentRow, 15))
        .Merge
        .Value = "VÉRIFICATION QUALITÉ  —  " & Format(dateImport, "dd/mm/yyyy hh:mm")
        .Font.Bold = True: .Font.Size = 12: .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 73, 125): .RowHeight = 20
    End With
    currentRow = currentRow + 2

    Dim wsCF As Worksheet, wsCD As Worksheet
    Set wsCF = wbTalend.Worksheets("CF")
    Set wsCD = wbTalend.Worksheets("CD")
    Dim dataCF As Variant, dataCD As Variant
    dataCF = wsCF.UsedRange.Value
    dataCD = wsCD.UsedRange.Value

    Dim cCFNum As Long, cCFNiv As Long, cCFAsso As Long
    Dim cCFDeb As Long, cCFFin As Long, cCFSign As Long
    Dim cCFHeu As Long, cCFStat As Long
    cCFNum = TrouverColonne(wsCF, "n° étudiant")
    cCFNiv = TrouverColonne(wsCF, "engagement")
    cCFAsso = TrouverColonne(wsCF, "nom de la structure")
    cCFDeb = TrouverColonne(wsCF, "date de début")
    cCFFin = TrouverColonne(wsCF, "date de fin")
    cCFSign = TrouverColonne(wsCF, "Signature structure date")
    cCFHeu = TrouverColonne(wsCF, "identifié la structure")
    cCFStat = TrouverColonne(wsCF, "Statut contrat")

    Dim cCDNum As Long, cCDNiv As Long, cCDAsso As Long
    Dim cCDDeb As Long, cCDFin As Long, cCDSign As Long, cCDStat As Long
    cCDNum = TrouverColonne(wsCD, "n° étudiant")
    cCDNiv = TrouverColonne(wsCD, "engagement")
    cCDAsso = TrouverColonne(wsCD, "nom de la structure")
    cCDDeb = TrouverColonne(wsCD, "date de début")
    cCDFin = TrouverColonne(wsCD, "date de fin")
    cCDSign = TrouverColonne(wsCD, "Signature structure date")
    cCDStat = TrouverColonne(wsCD, "Statut contrat")

    Dim sNum As Long
    Dim sN1Asso As Long, sN1Deb As Long, sN1Fin As Long, sN1SigD As Long, sN1SigF As Long, sN1Heu As Long
    Dim sN1bAsso As Long, sN1bDeb As Long, sN1bFin As Long, sN1bSigD As Long, sN1bSigF As Long, sN1bHeu As Long
    Dim sN2Asso As Long, sN2Deb As Long, sN2Fin As Long, sN2SigD As Long, sN2SigF As Long, sN2Heu As Long
    sNum = TrouverColonne(wsSuivi, "N° étudiant")
    sN1Asso = TrouverColonne(wsSuivi, "Niv 1 - Associations")
    sN1Deb = TrouverColonne(wsSuivi, "Niv 1 - Date début ER")
    sN1Fin = TrouverColonne(wsSuivi, "Niv 1 - Date fin ER")
    sN1SigD = TrouverColonne(wsSuivi, "Niv 1 - Date signature contrat début")
    sN1SigF = TrouverColonne(wsSuivi, "Niv 1 - Date signature contrat fin")
    sN1Heu = TrouverColonne(wsSuivi, "Niv 1 - Nb heures")
    sN1bAsso = TrouverColonne(wsSuivi, "Niv 1bis - Associations")
    sN1bDeb = TrouverColonne(wsSuivi, "Niv 1bis - Date début ER")
    sN1bFin = TrouverColonne(wsSuivi, "Niv 1bis - Date fin ER")
    sN1bSigD = TrouverColonne(wsSuivi, "Niv 1bis - Date signature contrat début")
    sN1bSigF = TrouverColonne(wsSuivi, "Niv 1bis - Date signature contrat fin")
    sN1bHeu = TrouverColonne(wsSuivi, "Niv 1bis - Nb heures")
    sN2Asso = TrouverColonne(wsSuivi, "Niv 2 - Associations")
    sN2Deb = TrouverColonne(wsSuivi, "Niv 2 - Date début ER")
    sN2Fin = TrouverColonne(wsSuivi, "Niv 2 - Date fin ER")
    sN2SigD = TrouverColonne(wsSuivi, "Niv 2 - Date signature contrat début")
    sN2SigF = TrouverColonne(wsSuivi, "Niv 2 - Date signature contrat fin")
    sN2Heu = TrouverColonne(wsSuivi, "Niv 2 - Nb heures")

    Dim dictSuivi As Object
    Set dictSuivi = ConstruireIndexEtudiants(wsSuivi, sNum)

    Dim dictStudentsCF As Object
    Set dictStudentsCF = CreateObject("Scripting.Dictionary")
    Dim r As Long
    For r = 2 To UBound(dataCF, 1)
        Dim numCF As String: numCF = CStr(dataCF(r, cCFNum))
        If numCF <> "" Then
            If Not dictStudentsCF.Exists(numCF) Then dictStudentsCF.Add numCF, True
        End If
    Next r
    
        ' Dicts combines CF+CD pour le check inverse (en trop dans Suivi)
    Dim dictAllNiv2 As Object, dictAllNiv1BisDoublons As Object
    Set dictAllNiv2 = CreateObject("Scripting.Dictionary")
    Set dictAllNiv1BisDoublons = CreateObject("Scripting.Dictionary")
    Dim dictPrem As Object: Set dictPrem = CreateObject("Scripting.Dictionary")
    Dim rAll As Long, numAll As String, nivAll As String

    ' NIV2 combines
    For rAll = 2 To UBound(dataCF, 1)
        numAll = CStr(dataCF(rAll, cCFNum))
        If numAll = "" Then GoTo NextAllCF
        If InStr(LCase(CStr(dataCF(rAll, cCFStat) & "")), "archiver") > 0 Then GoTo NextAllCF
        nivAll = GetNiveauDepuisLibelle(CStr(dataCF(rAll, cCFNiv)))
        If (nivAll = "NIV2" Or nivAll = "NIV1P2") And Not dictAllNiv2.Exists(numAll) Then dictAllNiv2.Add numAll, True
NextAllCF:
    Next rAll
    For rAll = 2 To UBound(dataCD, 1)
        numAll = CStr(dataCD(rAll, cCDNum))
        If numAll = "" Then GoTo NextAllCD
        If InStr(LCase(CStr(dataCD(rAll, cCDStat) & "")), "archiver") > 0 Then GoTo NextAllCD
        nivAll = GetNiveauDepuisLibelle(CStr(dataCD(rAll, cCDNiv)))
        If (nivAll = "NIV2" Or nivAll = "NIV1P2") And Not dictAllNiv2.Exists(numAll) Then dictAllNiv2.Add numAll, True
NextAllCD:
    Next rAll

    ' NIV1BIS doublons combines (CF + CD)
    Dim arrData(1) As Variant: arrData(0) = dataCF: arrData(1) = dataCD
    Dim iArr As Integer
    For iArr = 0 To 1
        Dim cNumArr As Long: cNumArr = IIf(iArr = 0, cCFNum, cCDNum)
        Dim cNivArr As Long: cNivArr = IIf(iArr = 0, cCFNiv, cCDNiv)
        Dim cAssoArr As Long: cAssoArr = IIf(iArr = 0, cCFAsso, cCDAsso)
        Dim cDebArr As Long: cDebArr = IIf(iArr = 0, cCFDeb, cCDDeb)
        Dim cFinArr As Long: cFinArr = IIf(iArr = 0, cCFFin, cCDFin)
        Dim cStatArr As Long: cStatArr = IIf(iArr = 0, cCFStat, cCDStat)
        Dim dataArr As Variant: dataArr = arrData(iArr)
        For rAll = 2 To UBound(dataArr, 1)
            numAll = CStr(dataArr(rAll, cNumArr))
            If numAll = "" Then GoTo NextAllNivBis
            If InStr(LCase(CStr(dataArr(rAll, cStatArr) & "")), "archiver") > 0 Then GoTo NextAllNivBis
            nivAll = GetNiveauDepuisLibelle(CStr(dataArr(rAll, cNivArr)))
            If nivAll = "NIV1" Or nivAll = "NIV1P2" Then
                Dim sigAll As String
                sigAll = CStr(dataArr(rAll, cAssoArr) & "") & "|" & CStr(dataArr(rAll, cDebArr) & "") & "|" & CStr(dataArr(rAll, cFinArr) & "")
                If Not dictPrem.Exists(numAll) Then
                    dictPrem.Add numAll, sigAll
                ElseIf sigAll <> CStr(dictPrem(numAll)) Then
                    If Not dictAllNiv1BisDoublons.Exists(numAll) Then dictAllNiv1BisDoublons.Add numAll, True
                End If
            End If
NextAllNivBis:
        Next rAll
    Next iArr
    

    currentRow = EcrireBilanGeneral(wsLog, currentRow, _
        dataCF, dataCD, dictSuivi, dictStudentsCF, _
        cCFNum, cCFNiv, cCFStat, cCDNum, cCDNiv, cCDStat)
    currentRow = currentRow + 2

    ' ===== CF =====
    EcrireTitreSectionQualite wsLog, currentRow, "VÉRIFICATION CF", RGB(0, 112, 192)
    currentRow = currentRow + 1

    ' CF NIV1 : signature talend ? compare contre Suivi SignFin (CF écrit SignFin, pas SignDebut)
    ' CF ? NIV1
    currentRow = CheckNiveau(wsLog, currentRow, "CF - NIV1  (CF NIV1 + NIV1P2 -> Suivi NIV1)", _
        dataCF, dictSuivi, wsSuivi, _
        cCFNum, cCFNiv, cCFAsso, cCFDeb, cCFFin, cCFSign, cCFHeu, cCFStat, True, _
        "NIV1", sNum, sN1Asso, sN1Deb, sN1Fin, sN1SigF, 0, sN1Heu, _
        CreateObject("Scripting.Dictionary"), CreateObject("Scripting.Dictionary"))


    currentRow = currentRow + 1

    ' CF ? NIV2
    currentRow = CheckNiveau(wsLog, currentRow, "CF - NIV2  (CF NIV2 + NIV1P2 -> Suivi NIV2)", _
        dataCF, dictSuivi, wsSuivi, _
        cCFNum, cCFNiv, cCFAsso, cCFDeb, cCFFin, cCFSign, cCFHeu, cCFStat, True, _
        "NIV2", sNum, sN2Asso, sN2Deb, sN2Fin, sN2SigF, 0, sN2Heu, _
        CreateObject("Scripting.Dictionary"), dictAllNiv2)
    currentRow = currentRow + 1

    ' CF ? NIV1BIS
    currentRow = CheckNiveau(wsLog, currentRow, "CF - NIV1BIS  (doublons NIV1 CF -> Suivi NIV1BIS)", _
        dataCF, dictSuivi, wsSuivi, _
        cCFNum, cCFNiv, cCFAsso, cCFDeb, cCFFin, cCFSign, cCFHeu, cCFStat, True, _
        "NIV1BIS", sNum, sN1bAsso, sN1bDeb, sN1bFin, sN1bSigF, 0, sN1bHeu, _
        CreateObject("Scripting.Dictionary"), dictAllNiv1BisDoublons)
    currentRow = currentRow + 2
    
    ' ===== CD =====
    EcrireTitreSectionQualite wsLog, currentRow, "VÉRIFICATION CD  (étudiants sans CF uniquement)", RGB(0, 176, 80)
    currentRow = currentRow + 1
    
    ' CD ? NIV1
    currentRow = CheckNiveau(wsLog, currentRow, "CD - NIV1  (CD NIV1 + NIV1P2 -> Suivi NIV1)", _
        dataCD, dictSuivi, wsSuivi, _
        cCDNum, cCDNiv, cCDAsso, cCDDeb, cCDFin, cCDSign, 0, cCDStat, False, _
        "NIV1", sNum, sN1Asso, sN1Deb, sN1Fin, sN1SigD, 0, sN1Heu, _
        dictStudentsCF, CreateObject("Scripting.Dictionary"))
    currentRow = currentRow + 1

    ' CD ? NIV2
    currentRow = CheckNiveau(wsLog, currentRow, "CD - NIV2  (CD NIV2 + NIV1P2 -> Suivi NIV2)", _
        dataCD, dictSuivi, wsSuivi, _
        cCDNum, cCDNiv, cCDAsso, cCDDeb, cCDFin, cCDSign, 0, cCDStat, False, _
        "NIV2", sNum, sN2Asso, sN2Deb, sN2Fin, sN2SigD, 0, sN2Heu, _
        dictStudentsCF, dictAllNiv2)
    currentRow = currentRow + 1

    ' CD ? NIV1BIS
    currentRow = CheckNiveau(wsLog, currentRow, "CD - NIV1BIS  (doublons NIV1 CD -> Suivi NIV1BIS)", _
        dataCD, dictSuivi, wsSuivi, _
        cCDNum, cCDNiv, cCDAsso, cCDDeb, cCDFin, cCDSign, 0, cCDStat, False, _
        "NIV1BIS", sNum, sN1bAsso, sN1bDeb, sN1bFin, sN1bSigD, 0, sN1bHeu, _
        dictStudentsCF, dictAllNiv1BisDoublons)
        
    wsLog.Columns.AutoFit
    Application.DisplayAlerts = True

End Sub



' =============================================
' BILAN GÉNÉRAL
' =============================================
Private Function EcrireBilanGeneral(wsLog As Worksheet, startRow As Long, _
    dataCF As Variant, dataCD As Variant, dictSuivi As Object, dictStudentsCF As Object, _
    cCFNum As Long, cCFNiv As Long, cCFStat As Long, _
    cCDNum As Long, cCDNiv As Long, cCDStat As Long) As Long

    Dim r As Long, currentRow As Long
    currentRow = startRow

    ' Titre section
    EcrireTitreSectionQualite wsLog, currentRow, "BILAN GÉNÉRAL", RGB(31, 73, 125)
    currentRow = currentRow + 1

    ' En-têtes du bilan
    Dim headers As Variant
    headers = Array("Indicateur", "CF", "CD")
    Dim c As Long
    For c = 0 To 2
        With wsLog.Cells(currentRow, c + 1)
            .Value = headers(c): .Font.Bold = True
            .Interior.Color = RGB(189, 215, 238)
        End With
    Next c
    currentRow = currentRow + 1

    ' Comptages CF
    Dim nbLignesCF As Long, nbEtudCF As Long
    Dim dictEtudCF As Object
    Set dictEtudCF = CreateObject("Scripting.Dictionary")
    For r = 2 To UBound(dataCF, 1)
        Dim numCF As String: numCF = CStr(dataCF(r, cCFNum))
        If numCF = "" Then GoTo NextCF
        If InStr(LCase(Trim(CStr(dataCF(r, cCFStat)))), "archiver") > 0 Then GoTo NextCF
        nbLignesCF = nbLignesCF + 1
        If Not dictEtudCF.Exists(numCF) Then dictEtudCF.Add numCF, True
NextCF:
    Next r
    nbEtudCF = dictEtudCF.Count

    ' Comptages CD
    Dim nbLignesCD As Long, nbEtudCD As Long
    Dim dictEtudCD As Object
    Set dictEtudCD = CreateObject("Scripting.Dictionary")
    For r = 2 To UBound(dataCD, 1)
        Dim numCD As String: numCD = CStr(dataCD(r, cCDNum))
        If numCD = "" Then GoTo NextCD
        If InStr(LCase(Trim(CStr(dataCD(r, cCDStat)))), "archiver") > 0 Then GoTo NextCD
        If dictStudentsCF.Exists(numCD) Then GoTo NextCD  ' déjà compté via CF
        nbLignesCD = nbLignesCD + 1
        If Not dictEtudCD.Exists(numCD) Then dictEtudCD.Add numCD, True
NextCD:
    Next r
    nbEtudCD = dictEtudCD.Count

    ' Présents dans Suivi
    Dim nbPresCF As Long, nbPresCD As Long
    Dim k As Variant
    For Each k In dictEtudCF.Keys
        If dictSuivi.Exists(k) Then nbPresCF = nbPresCF + 1
    Next k
    For Each k In dictEtudCD.Keys
        If dictSuivi.Exists(k) Then nbPresCD = nbPresCD + 1
    Next k

    ' Écriture des lignes du bilan
    Dim ligneS As Variant
    ligneS = Array( _
        Array("Lignes talend (hors 'à archiver')", nbLignesCF, nbLignesCD), _
        Array("Étudiants uniques", nbEtudCF, nbEtudCD), _
        Array("Présents dans Suivi", nbPresCF, nbPresCD), _
        Array("Absents de Suivi", nbEtudCF - nbPresCF, nbEtudCD - nbPresCD))

    Dim i As Long
    For i = 0 To UBound(ligneS)
        wsLog.Cells(currentRow, 1).Value = ligneS(i)(0)
        wsLog.Cells(currentRow, 2).Value = ligneS(i)(1)
        wsLog.Cells(currentRow, 3).Value = ligneS(i)(2)
        ' Mettre en rouge si absents > 0
        If i = 3 Then
            If ligneS(i)(1) > 0 Then wsLog.Cells(currentRow, 2).Font.Color = RGB(192, 0, 0): wsLog.Cells(currentRow, 2).Font.Bold = True
            If ligneS(i)(2) > 0 Then wsLog.Cells(currentRow, 3).Font.Color = RGB(192, 0, 0): wsLog.Cells(currentRow, 3).Font.Bold = True
        End If
        currentRow = currentRow + 1
    Next i

    ' Statut global
    Dim statCF As String, statCD As String
    statCF = IIf(nbEtudCF = nbPresCF, "? OK", "? " & (nbEtudCF - nbPresCF) & " absent(s)")
    statCD = IIf(nbEtudCD = nbPresCD, "? OK", "? " & (nbEtudCD - nbPresCD) & " absent(s)")
    wsLog.Cells(currentRow, 1).Value = "Statut global présence"
    wsLog.Cells(currentRow, 1).Font.Bold = True
    With wsLog.Cells(currentRow, 2)
        .Value = statCF: .Font.Bold = True
        .Font.Color = IIf(nbEtudCF = nbPresCF, RGB(0, 128, 0), RGB(192, 0, 0))
    End With
    With wsLog.Cells(currentRow, 3)
        .Value = statCD: .Font.Bold = True
        .Font.Color = IIf(nbEtudCD = nbPresCD, RGB(0, 128, 0), RGB(192, 0, 0))
    End With
    currentRow = currentRow + 1

    EcrireBilanGeneral = currentRow
End Function


Private Function CheckNiveau(wsLog As Worksheet, startRow As Long, titre As String, _
    dataTalend As Variant, dictSuivi As Object, wsSuivi As Worksheet, _
    cNum As Long, cNiv As Long, cAsso As Long, cDeb As Long, cFin As Long, _
    cSign As Long, cHeu As Long, cStat As Long, estCF As Boolean, _
    niveauCible As String, _
    sNum As Long, sAsso As Long, sDeb As Long, sFin As Long, _
    sSigD As Long, sSigF As Long, sHeu As Long, _
    dictExclure As Object, dictAllTalend As Object) As Long


    Dim currentRow As Long: currentRow = startRow
    On Error GoTo ErrCheck
    Dim r As Long

    ' Titre
    With wsLog.Range(wsLog.Cells(currentRow, 1), wsLog.Cells(currentRow, 12))
        .Merge: .Value = titre: .Font.Bold = True: .Font.Italic = True
        .Interior.Color = RGB(242, 242, 242)
    End With
    currentRow = currentRow + 1

    ' Headers (12 colonnes)
    Dim hdrs As Variant
    hdrs = Array("N Etudiant", "Asso Talend", "Asso Suivi", _
                 "Dt Debut T", "Dt Debut S", "Dt Fin T", "Dt Fin S", _
                 IIf(estCF, "Sign Fin T", "Sign Debut T"), _
                 IIf(estCF, "Sign Fin S", "Sign Debut S"), _
                 "Heures T", "Heures S", "Statut")
    Dim c As Long
    For c = 0 To UBound(hdrs)
        With wsLog.Cells(currentRow, c + 1)
            .Value = hdrs(c): .Font.Bold = True
            .Interior.Color = RGB(220, 230, 241)
        End With
    Next c
    currentRow = currentRow + 1

    ' dictDejaVu : tracking premier NIV1 par etudiant
    Dim dictDejaVu As Object
    Set dictDejaVu = CreateObject("Scripting.Dictionary")

    ' Pre-scan NIV1BIS : stocker signature (asso|deb|fin) de la 1ere entree NIV1
    ' Inclut les etudiants CF (pas de dictExclure ici)
    If niveauCible = "NIV1BIS" Then
        Dim preScan As Long
        For preScan = 2 To UBound(dataTalend, 1)
            Dim preNum As String: preNum = CStr(dataTalend(preScan, cNum))
            If preNum = "" Then GoTo PreNext
            If cStat > 0 And InStr(LCase(Trim(CStr(dataTalend(preScan, cStat)))), "archiver") > 0 Then GoTo PreNext
            Dim preNiv As String: preNiv = GetNiveauDepuisLibelle(CStr(dataTalend(preScan, cNiv)))
            If preNiv = "NIV1" Or preNiv = "NIV1P2" Then
                If Not dictDejaVu.Exists(preNum) Then
                    Dim sig As String
                    sig = CStr(dataTalend(preScan, cAsso) & "") & "|" & _
                          CStr(dataTalend(preScan, cDeb) & "") & "|" & _
                          CStr(dataTalend(preScan, cFin) & "")
                    dictDejaVu.Add preNum, sig
                End If
            End If
PreNext:
        Next preScan
    End If

    Dim nbOK As Long, nbEcart As Long, nbAbsent As Long
    ' Suivi d'etudiants trouves dans le talend (pour le check inverse)
    Dim dictTalendMatched As Object
    Set dictTalendMatched = CreateObject("Scripting.Dictionary")

    ' ===== BOUCLE PRINCIPALE : TALEND -> SUIVI =====
    For r = 2 To UBound(dataTalend, 1)
        If cNum = 0 Then Exit For

        Dim num As String: num = CStr(dataTalend(r, cNum))
        If num = "" Then GoTo LigneSuivante

        If cStat > 0 Then
            If InStr(LCase(Trim(CStr(dataTalend(r, cStat)))), "archiver") > 0 Then GoTo LigneSuivante
        End If
        If dictExclure.Exists(num) Then GoTo LigneSuivante

        Dim niv As String: niv = GetNiveauDepuisLibelle(CStr(dataTalend(r, cNiv)))
        Dim applicable As Boolean: applicable = False

        Select Case niveauCible
            Case "NIV1"
                If niv = "NIV1" Or niv = "NIV1P2" Then
                    If Not dictDejaVu.Exists(num) Then
                        applicable = True
                        dictDejaVu.Add num, True
                    End If
                End If
            Case "NIV2"
                If niv = "NIV2" Or niv = "NIV1P2" Then
                    applicable = True
                End If
            Case "NIV1BIS"
                If niv = "NIV1BIS" Then
                    applicable = True
                ElseIf (niv = "NIV1" Or niv = "NIV1P2") And dictDejaVu.Exists(num) Then
                    Dim sigThis As String
                    sigThis = CStr(dataTalend(r, cAsso) & "") & "|" & _
                              CStr(dataTalend(r, cDeb) & "") & "|" & _
                              CStr(dataTalend(r, cFin) & "")
                    If sigThis <> CStr(dictDejaVu(num)) Then
                        applicable = True  ' entrees distinctes = vrai NIV1BIS
                    End If
                    ' Si identique = doublon de saisie -> ignore
                End If
        End Select

        If Not applicable Then GoTo LigneSuivante

        ' Marquer comme trouve dans le talend
        If Not dictTalendMatched.Exists(num) Then dictTalendMatched.Add num, True

        ' Ligne Suivi
        Dim ligneS As Long: ligneS = 0
        If dictSuivi.Exists(num) Then ligneS = dictSuivi(num)

        ' Valeurs talend
        Dim tAsso As String: tAsso = Trim(CStr(dataTalend(r, cAsso)))
        Dim tDeb As String: tDeb = FormatDateQualite(dataTalend(r, cDeb))
        Dim tFin As String: tFin = FormatDateQualite(dataTalend(r, cFin))
        Dim tSigD As String: tSigD = FormatDateQualite(dataTalend(r, cSign))
        Dim tSigF As String: tSigF = ""
        Dim tHeu As String
        If estCF And cHeu > 0 Then
            Dim hRaw As Variant: hRaw = dataTalend(r, cHeu)
            If Not IsEmpty(hRaw) And CStr(hRaw) <> "" Then
                tHeu = CStr(CLng(val(Replace(CStr(hRaw), ",", "."))))
            Else
                tHeu = "0"
            End If
        Else
            tHeu = "~" & IIf(InStr(LCase(CStr(dataTalend(r, cNiv))), "1+2") > 0, "100", "50")
        End If

        ' Valeurs Suivi
        Dim sAssoV As String, sDebV As String, sFinV As String
        Dim sSigDV As String, sSigFV As String, sHeuV As String
        If ligneS > 0 Then
            If sAsso > 0 Then sAssoV = Trim(CStr(wsSuivi.Cells(ligneS, sAsso).Value)) Else sAssoV = ""
            If sDeb > 0 Then sDebV = FormatDateQualite(wsSuivi.Cells(ligneS, sDeb).Value) Else sDebV = ""
            If sFin > 0 Then sFinV = FormatDateQualite(wsSuivi.Cells(ligneS, sFin).Value) Else sFinV = ""
            If sSigD > 0 Then sSigDV = FormatDateQualite(wsSuivi.Cells(ligneS, sSigD).Value) Else sSigDV = ""
            If sSigF > 0 Then sSigFV = FormatDateQualite(wsSuivi.Cells(ligneS, sSigF).Value) Else sSigFV = ""
            If sHeu > 0 Then sHeuV = CStr(wsSuivi.Cells(ligneS, sHeu).Value) Else sHeuV = ""
        Else
            sAssoV = "ABSENT": sDebV = "ABSENT": sFinV = "ABSENT"
            sSigDV = "ABSENT": sHeuV = "ABSENT"
            If sSigF > 0 Then sSigFV = "ABSENT" Else sSigFV = ""
        End If

        ' Calcul ecarts
        Dim ecarts As String: ecarts = ""
        If ligneS = 0 Then
            ecarts = "? Absent de Suivi"
            nbAbsent = nbAbsent + 1
        Else
            ' NIV1BIS attendu mais vide dans Suivi
            If niveauCible = "NIV1BIS" And sAssoV = "" Then
                ecarts = "? NIV1BIS manquant : 2 NIV1 distincts talend, NIV1BIS vide Suivi"
                nbEcart = nbEcart + 1
                        Else
                If LCase(tAsso) <> LCase(sAssoV) And sAssoV <> "" Then
                    If wsSuivi.Cells(ligneS, sAsso).Interior.Color <> COULEUR_PROTEGE Then ecarts = ecarts & "Asso "
                End If
                If tDeb <> sDebV And sDebV <> "" And sDeb > 0 Then
                    If wsSuivi.Cells(ligneS, sDeb).Interior.Color <> COULEUR_PROTEGE Then ecarts = ecarts & "Dt Debut "
                End If
                If tFin <> sFinV And sFinV <> "" And sFin > 0 Then
                    If wsSuivi.Cells(ligneS, sFin).Interior.Color <> COULEUR_PROTEGE Then ecarts = ecarts & "Dt Fin "
                End If
                If tSigD <> sSigDV And sSigDV <> "" And sSigD > 0 Then
                    If wsSuivi.Cells(ligneS, sSigD).Interior.Color <> COULEUR_PROTEGE Then ecarts = ecarts & "Sign Debut "
                End If
                If sSigF > 0 And tSigF <> sSigFV And sSigFV <> "" Then
                    If wsSuivi.Cells(ligneS, sSigF).Interior.Color <> COULEUR_PROTEGE Then ecarts = ecarts & "Sign Fin "
                End If
                Dim tHeuComp As String
                If niveauCible = "NIV1" And niv = "NIV1P2" Then
                    tHeuComp = CStr(CLng(val(tHeu)) \ 2)
                ElseIf niveauCible = "NIV2" And niv = "NIV1P2" Then
                    tHeuComp = CStr(CLng(val(tHeu)) - CLng(val(tHeu)) \ 2)
                Else
                    tHeuComp = CStr(CLng(val(tHeu)))
                End If
                If estCF And tHeuComp <> CStr(CLng(val(sHeuV))) And sHeuV <> "" And sHeuV <> "ABSENT" And sHeu > 0 Then
                    If wsSuivi.Cells(ligneS, sHeu).Interior.Color <> COULEUR_PROTEGE Then ecarts = ecarts & "Heures "
                End If
                If ecarts = "" Then
                    nbOK = nbOK + 1
                Else
                    ecarts = "? Ecart : " & Trim(ecarts)
                    nbEcart = nbEcart + 1
                End If
            End If
        End If
                If ecarts <> "" Then
            Dim vals As Variant
            vals = Array(num, tAsso, sAssoV, tDeb, sDebV, tFin, sFinV, tSigD, sSigDV, tHeu, sHeuV, ecarts)
            For c = 0 To UBound(vals)
                wsLog.Cells(currentRow, c + 1).Value = vals(c)
            Next c
            If LCase(tAsso) <> LCase(sAssoV) And sAssoV <> "" And sAssoV <> "ABSENT" Then ColorierEcart wsLog, currentRow, 2, 3
            If tDeb <> sDebV And sDebV <> "" And sDebV <> "ABSENT" Then ColorierEcart wsLog, currentRow, 4, 5
            If tFin <> sFinV And sFinV <> "" And sFinV <> "ABSENT" Then ColorierEcart wsLog, currentRow, 6, 7
            If tSigD <> sSigDV And sSigDV <> "" And sSigDV <> "ABSENT" Then ColorierEcart wsLog, currentRow, 8, 9
            If ligneS = 0 Then
                wsLog.Cells(currentRow, 12).Interior.Color = RGB(255, 82, 82)
                wsLog.Cells(currentRow, 12).Font.Color = RGB(255, 255, 255)
            Else
                wsLog.Cells(currentRow, 12).Interior.Color = RGB(255, 199, 91)
            End If
            wsLog.Cells(currentRow, 12).Font.Bold = True
            currentRow = currentRow + 1
        End If

LigneSuivante:
    Next r


    ' ===== CHECK INVERSE : SUIVI -> TALEND (en trop) =====
    ' Pour NIV1BIS et NIV2 : chercher des donnees Suivi sans correspondance talend
        If (niveauCible = "NIV1BIS" Or niveauCible = "NIV2") And sNum > 0 And sAsso > 0 And Not estCF Then
        Dim lastRowSuiviQ As Long
        lastRowSuiviQ = wsSuivi.Cells(wsSuivi.Rows.Count, sNum).End(xlUp).Row
        Dim rSQ As Long
        For rSQ = 2 To lastRowSuiviQ
            Dim numSQ As String: numSQ = CStr(wsSuivi.Cells(rSQ, sNum).Value)
            If numSQ = "" Then GoTo NextSQ
            ' Verifier si des donnees existent pour ce niveau
            Dim sAssoQC As String: sAssoQC = Trim(CStr(wsSuivi.Cells(rSQ, sAsso).Value))
            Dim sHeuQC As String: sHeuQC = ""
            If sHeu > 0 Then sHeuQC = CStr(wsSuivi.Cells(rSQ, sHeu).Value)
            If sAssoQC = "" And sHeuQC = "" Then GoTo NextSQ
            ' Donnees presentes mais pas dans le talend actuel
                If Not dictAllTalend.Exists(numSQ) And wsSuivi.Cells(rSQ, sAsso).Interior.Color <> COULEUR_PROTEGE Then
                Dim sDebQC As String: sDebQC = ""
                Dim sSigDQC As String: sSigDQC = ""
                If sDeb > 0 Then sDebQC = FormatDateQualite(wsSuivi.Cells(rSQ, sDeb).Value)
                If sSigD > 0 Then sSigDQC = FormatDateQualite(wsSuivi.Cells(rSQ, sSigD).Value)
                Dim vET As Variant
                vET = Array(numSQ, "", sAssoQC, "", sDebQC, "", "", "", sSigDQC, "", sHeuQC, _
                            "? En trop Suivi : pas de correspondance talend actuel")
                For c = 0 To UBound(vET)
                    wsLog.Cells(currentRow, c + 1).Value = vET(c)
                Next c
                wsLog.Cells(currentRow, 12).Interior.Color = RGB(255, 82, 82)
                wsLog.Cells(currentRow, 12).Font.Color = RGB(255, 255, 255)
                wsLog.Cells(currentRow, 12).Font.Bold = True
                currentRow = currentRow + 1
                nbEcart = nbEcart + 1
            End If
NextSQ:
        Next rSQ
    End If

    ' Résumé
    With wsLog.Cells(currentRow, 1)
        .Value = "  -> " & nbOK & " OK  |  " & nbEcart & " ecart(s)  |  " & nbAbsent & " absent(s) de Suivi"
        .Font.Italic = True
        .Font.Color = IIf(nbEcart + nbAbsent = 0, RGB(0, 128, 0), RGB(192, 0, 0))
    End With
    currentRow = currentRow + 1

    CheckNiveau = currentRow
    Exit Function
ErrCheck:
    MsgBox "Erreur CheckNiveau [" & niveauCible & "] r=" & r & " cHeu=" & cHeu & " sAsso=" & sAsso & vbLf & Err.Description, vbCritical
    CheckNiveau = currentRow
End Function




' =============================================
' HELPERS
' =============================================
Private Sub EcrireTitreSectionQualite(wsLog As Worksheet, r As Long, titre As String, couleur As Long)
    With wsLog.Range(wsLog.Cells(r, 1), wsLog.Cells(r, 15))
        .Merge: .Value = titre
        .Font.Bold = True: .Font.Size = 11: .Font.Color = RGB(255, 255, 255)
        .Interior.Color = couleur: .RowHeight = 20
    End With
End Sub

Private Sub ColorierEcart(wsLog As Worksheet, r As Long, colTalend As Long, colSuivi As Long)
    wsLog.Cells(r, colTalend).Interior.Color = RGB(255, 235, 156)
    wsLog.Cells(r, colSuivi).Interior.Color = RGB(255, 199, 91)
End Sub

Private Function FormatDateQualite(v As Variant) As String
    If IsEmpty(v) Or IsNull(v) Or v = "" Then
        FormatDateQualite = ""
        Exit Function
    End If
    Dim d As Variant
    d = DateTalendToDate(v)
    If d = "" Then
        FormatDateQualite = Trim(CStr(v))
    Else
        FormatDateQualite = Format(CDate(d), "dd/mm/yyyy")
    End If
End Function


