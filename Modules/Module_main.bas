Attribute VB_Name = "Module_main"
' Couleur de protection manuelle prioritaire (orange vif)
' Le client colorie la cellule avec cette couleur pour la protéger
Public Const COULEUR_PROTEGE As Long = 10066431


Sub Import_Talend()

    Dim wbTalend As Workbook
    Dim wsSuivi As Worksheet
    Dim dateImport As Date
    Dim ongletEnCours As String
    Dim xlApp As Object
    Dim fso As Object
    Dim cheminTalend As String
    Dim cheminTemp As String
    Dim wasAutoSave As Boolean

    On Error GoTo GestionErreur

    wasAutoSave = ThisWorkbook.AutoSaveOn
    ThisWorkbook.AutoSaveOn = False

    Call InitLog(ThisWorkbook)
    dateImport = Now()

    ongletEnCours = "Ouverture fichier talend"
    cheminTalend = "******************.xslx" # vrai chemin confidentiel
    cheminTemp = Environ("TEMP") & "\talend_import_temp.xlsx"

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(cheminTalend) Then
        Set fso = Nothing
        ThisWorkbook.AutoSaveOn = wasAutoSave
        MsgBox "Fichier talend introuvable :" & vbLf & cheminTalend, vbCritical
        Exit Sub
    End If
    fso.CopyFile cheminTalend, cheminTemp, True
    Set fso = Nothing

    Set xlApp = CreateObject("Excel.Application")
    xlApp.Visible = False
    xlApp.DisplayAlerts = False
    Set wbTalend = xlApp.Workbooks.Open(cheminTemp, UpdateLinks:=False, ReadOnly:=True)

    Set wsSuivi = ThisWorkbook.Worksheets("suivi étudiant.es")

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False

    Dim nbCrees As Long, nbMisAJour As Long, nbInconnus As Long
    Dim nbLignes As Long, nbIgnorees As Long, nbErreurs As Long
    

    ongletEnCours = "CD"
    nbCrees = 0: nbMisAJour = 0: nbInconnus = 0: nbLignes = 0: nbIgnorees = 0: nbErreurs = 0
    Call Traiter_Onglet_Talend(wbTalend, "CD", dateImport, nbLignes, nbCrees, nbMisAJour, nbInconnus, nbIgnorees, nbErreurs)
    Call EcrireLog(ThisWorkbook, dateImport, "CD", nbLignes, nbCrees, nbMisAJour, nbInconnus, nbIgnorees, nbErreurs)

    ongletEnCours = "CF"
    nbCrees = 0: nbMisAJour = 0: nbInconnus = 0: nbLignes = 0: nbIgnorees = 0: nbErreurs = 0
    Call Traiter_Onglet_Talend(wbTalend, "CF", dateImport, nbLignes, nbCrees, nbMisAJour, nbInconnus, nbIgnorees, nbErreurs)
    Call EcrireLog(ThisWorkbook, dateImport, "CF", nbLignes, nbCrees, nbMisAJour, nbInconnus, nbIgnorees, nbErreurs)
    
    ongletEnCours = "Vérification qualité"
    Call VerifierQualite(wbTalend, wsSuivi, dateImport)
    xlApp.Quit
    Set wbTalend = Nothing
    Set xlApp = Nothing

    DoEvents

    Dim colTtH As Long, colN1H As Long, colN1bH As Long
    Dim colEtud As Long, derLigne As Long, derCol As Long

    colEtud = TrouverColonne(wsSuivi, "N° étudiant")
    colTtH = TrouverColonne(wsSuivi, "Tt heure niv1+niv1bis")
    colN1H = TrouverColonne(wsSuivi, "Niv 1 - Nb heures")
    colN1bH = TrouverColonne(wsSuivi, "Niv 1bis - Nb heures")

    derLigne = wsSuivi.Cells(wsSuivi.Rows.Count, colEtud).End(xlUp).Row

    If colTtH > 0 And colN1H > 0 And colN1bH > 0 And derLigne >= 2 Then
        Dim rr As Long
        Dim valN1 As Variant, valN1b As Variant
        For rr = 2 To derLigne
            valN1 = wsSuivi.Cells(rr, colN1H).Value
            valN1b = wsSuivi.Cells(rr, colN1bH).Value
            If IsEmpty(valN1) And IsEmpty(valN1b) Then
                wsSuivi.Cells(rr, colTtH).Value = ""
            Else
                wsSuivi.Cells(rr, colTtH).Value = _
                    IIf(IsNumeric(valN1), CDbl(valN1), 0) + _
                    IIf(IsNumeric(valN1b), CDbl(valN1b), 0)
            End If
        Next rr
    End If

    derCol = wsSuivi.Cells(1, wsSuivi.Columns.Count).End(xlToLeft).Column
    If derLigne >= 2 And derCol > 0 Then
        With wsSuivi.Range(wsSuivi.Cells(2, 1), wsSuivi.Cells(derLigne, derCol))
            .WrapText = True
            .VerticalAlignment = xlTop
            .EntireRow.AutoFit
        End With
    End If

    On Error Resume Next
    Kill cheminTemp
    On Error GoTo 0

    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    ThisWorkbook.AutoSaveOn = wasAutoSave

    MsgBox "Import Talend terminé.", vbInformation
    Exit Sub

GestionErreur:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number
    errDesc = Err.Description

    On Error Resume Next
    If Not fso Is Nothing Then Set fso = Nothing
    If Not xlApp Is Nothing Then xlApp.Quit
    Set wbTalend = Nothing
    Set xlApp = Nothing
    Kill Environ("TEMP") & "\talend_import_temp.xlsx"
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    ThisWorkbook.AutoSaveOn = wasAutoSave
    Call EcrireLogCrash(ThisWorkbook, dateImport, ongletEnCours, _
                        errDesc & " (code VBA : " & errNum & ")")
    On Error GoTo 0

    MsgBox "Erreur lors de l'étape [" & ongletEnCours & "] :" & vbLf & errDesc, vbCritical

End Sub

Sub Traiter_Onglet_Talend(wbTalend As Workbook, nomOnglet As String, dateImport As Date, _
                           ByRef nbLignes As Long, ByRef nbCrees As Long, _
                           ByRef nbMisAJour As Long, ByRef nbInconnus As Long, _
                           ByRef nbIgnorees As Long, ByRef nbErreurs As Long)

    Dim wsTalend As Worksheet, wsSuivi As Worksheet
    Dim lastRowTalend As Long, lastRowSuivi As Long
    Dim i As Long, estCF As Boolean

    estCF = (nomOnglet = "CF")

    Dim colEtudiant As Long, colNiveau As Long
    Dim colAssociation As Long, colVille As Long
    Dim colDateDebut As Long, colDateFin As Long
    Dim colMissionTerrain As Long, colMissionSupport As Long
    Dim colImpact As Long
    Dim colDateSignature As Long
    Dim colHeuresCF As Long
    Dim colStatutContrat As Long

    Dim colEtudiantSuivi As Long
    Dim colNiv1Asso As Long, colNiv1Ville As Long, colNiv1Debut As Long, colNiv1Fin As Long, colNiv1Heures As Long
    Dim colNiv1bisAsso As Long, colNiv1bisVille As Long, colNiv1bisDebut As Long, colNiv1bisFin As Long, colNiv1bisHeures As Long
    Dim colNiv2Asso As Long, colNiv2Ville As Long, colNiv2Debut As Long, colNiv2Fin As Long, colNiv2Heures As Long
    Dim colNiv1Mission As Long, colNiv1Impact As Long
    Dim colNiv1bisMission As Long, colNiv1bisImpact As Long
    Dim colNiv2Mission As Long, colNiv2Impact As Long
    Dim colNiv1SignDebut As Long, colNiv1SignFin As Long
    Dim colNiv1bisSignDebut As Long, colNiv1bisSignFin As Long
    Dim colNiv2SignDebut As Long, colNiv2SignFin As Long
    Dim colNiv1StatutContrat As Long, colNiv1bisStatutContrat As Long, colNiv2StatutContrat As Long

    Dim numEtudiant As Variant, niveauDetecte As String
    Dim dictCFNiv1Vu As Object
    Set dictCFNiv1Vu = CreateObject("Scripting.Dictionary")

    Dim ligneEtudiant As Long
    Dim assoTalend As String
    Dim texteMissions As String
    Dim heuresTalend As Long
    Dim libelleNiveau As String
    Dim niv1AssoExistant As String
    Dim dateSignConvertie As Variant
    Dim rawSignVal As Variant
    Dim sourceSign As String
    Dim ddebut As Variant, dfin As Variant
    Dim dataTalend As Variant

    Dim dictEtudiants As Object

    Set wsTalend = wbTalend.Worksheets(nomOnglet)
    Set wsSuivi = ThisWorkbook.Worksheets("suivi étudiant.es")

    lastRowTalend = wsTalend.Cells(wsTalend.Rows.Count, 1).End(xlUp).Row
    nbLignes = lastRowTalend - 1

    colEtudiant = TrouverColonne(wsTalend, "n° étudiant")
    colNiveau = TrouverColonne(wsTalend, "engagement")
    colAssociation = TrouverColonne(wsTalend, "nom de la structure")
    colVille = TrouverColonne(wsTalend, "ville")
    colDateDebut = TrouverColonne(wsTalend, "date de début")
    colDateFin = TrouverColonne(wsTalend, "date de fin")
    colMissionTerrain = TrouverColonne(wsTalend, "missions de terrain")
    colMissionSupport = TrouverColonne(wsTalend, "missions de support")
    colImpact = TrouverColonne(wsTalend, "impact")
    colDateSignature = TrouverColonne(wsTalend, "Signature structure date")
    colStatutContrat = TrouverColonne(wsTalend, "Statut contrat")
    If estCF Then colHeuresCF = TrouverColonne(wsTalend, "identifié la structure ?")

    dataTalend = wsTalend.UsedRange.Value

    colEtudiantSuivi = TrouverColonne(wsSuivi, "N° étudiant")
    colNiv1Asso = TrouverColonne(wsSuivi, "Niv 1 - Associations")
    colNiv1Ville = TrouverColonne(wsSuivi, "Niv 1 - Ville")
    colNiv1Debut = TrouverColonne(wsSuivi, "Niv 1 - Date début ER")
    colNiv1Fin = TrouverColonne(wsSuivi, "Niv 1 - Date fin ER")
    colNiv1Heures = TrouverColonne(wsSuivi, "Niv 1 - Nb heures")
    colNiv1Mission = TrouverColonne(wsSuivi, "Niv 1 - Titre/Missions")
    colNiv1Impact = TrouverColonne(wsSuivi, "Niv 1 - Impact")
    colNiv1bisAsso = TrouverColonne(wsSuivi, "Niv 1bis - Associations")
    colNiv1bisVille = TrouverColonne(wsSuivi, "Niv 1bis - Ville")
    colNiv1bisDebut = TrouverColonne(wsSuivi, "Niv 1bis - Date début ER")
    colNiv1bisFin = TrouverColonne(wsSuivi, "Niv 1bis - Date fin ER")
    colNiv1bisHeures = TrouverColonne(wsSuivi, "Niv 1bis - Nb heures")
    colNiv1bisMission = TrouverColonne(wsSuivi, "Niv 1bis - Titre/Missions")
    colNiv1bisImpact = TrouverColonne(wsSuivi, "Niv 1bis - Impact")
    colNiv2Asso = TrouverColonne(wsSuivi, "Niv 2 - Associations")
    colNiv2Ville = TrouverColonne(wsSuivi, "Niv 2 - Ville")
    colNiv2Debut = TrouverColonne(wsSuivi, "Niv 2 - Date début ER")
    colNiv2Fin = TrouverColonne(wsSuivi, "Niv 2 - Date fin ER")
    colNiv2Heures = TrouverColonne(wsSuivi, "Niv 2 - Nb heures")
    colNiv2Mission = TrouverColonne(wsSuivi, "Niv 2 - Titre/Missions")
    colNiv2Impact = TrouverColonne(wsSuivi, "Niv 2 - Impact")
    colNiv1SignDebut = TrouverColonne(wsSuivi, "Niv 1 - Date signature contrat début")
    colNiv1SignFin = TrouverColonne(wsSuivi, "Niv 1 - Date signature contrat fin")
    colNiv1bisSignDebut = TrouverColonne(wsSuivi, "Niv 1bis - Date signature contrat début")
    colNiv1bisSignFin = TrouverColonne(wsSuivi, "Niv 1bis - Date signature contrat fin")
    colNiv2SignDebut = TrouverColonne(wsSuivi, "Niv 2 - Date signature contrat début")
    colNiv2SignFin = TrouverColonne(wsSuivi, "Niv 2 - Date signature contrat fin")
    colNiv1StatutContrat = TrouverColonne(wsSuivi, "Niv 1 - Statut contrat")
    colNiv1bisStatutContrat = TrouverColonne(wsSuivi, "Niv 1bis - Statut contrat")
    colNiv2StatutContrat = TrouverColonne(wsSuivi, "Niv 2 - Statut contrat")

    Set dictEtudiants = ConstruireIndexEtudiants(wsSuivi, colEtudiantSuivi)
    lastRowSuivi = dictEtudiants.Count + 1

    Dim passe As Integer
    For passe = 1 To 2
    For i = 2 To lastRowTalend

        If colEtudiant = 0 Then Exit For

        numEtudiant = CStr(dataTalend(i, colEtudiant))

        If IsEmpty(numEtudiant) Or numEtudiant = "" Then
            If passe = 1 Then
                nbIgnorees = nbIgnorees + 1
                Call EcrireErreur(ThisWorkbook, dateImport, nomOnglet, "N° étudiant vide", "", i, "")
            End If
            GoTo LigneSuivante
        End If

        If colStatutContrat > 0 Then
            If InStr(LCase(Trim(CStr(dataTalend(i, colStatutContrat)))), "archiver") > 0 Then
                GoTo LigneSuivante
            End If
        End If

        libelleNiveau = LCase(CStr(dataTalend(i, colNiveau)))
        niveauDetecte = GetNiveauDepuisLibelle(CStr(dataTalend(i, colNiveau)))
        assoTalend = CStr(dataTalend(i, colAssociation))

        If niveauDetecte = "INCONNU" Then
            nbInconnus = nbInconnus + 1
            Call EcrireErreur(ThisWorkbook, dateImport, nomOnglet, _
                              "Niveau INCONNU", numEtudiant, i, CStr(dataTalend(i, colNiveau)))
        End If

        If passe = 1 And niveauDetecte = "NIV2" Then GoTo LigneSuivante
        If passe = 2 And niveauDetecte <> "NIV2" Then GoTo LigneSuivante

        If assoTalend = "" And niveauDetecte <> "INCONNU" Then
            nbErreurs = nbErreurs + 1
            Call EcrireErreur(ThisWorkbook, dateImport, nomOnglet, _
                              "Association vide", numEtudiant, i, niveauDetecte)
        End If

        heuresTalend = 0
        If estCF Then
            If colHeuresCF > 0 Then
                Dim rawHeu As Variant: rawHeu = dataTalend(i, colHeuresCF)
                If Not IsEmpty(rawHeu) And CStr(rawHeu) <> "" Then
                    Dim heuStr As String
                    heuStr = Replace(CStr(rawHeu), ",", ".")
                    heuresTalend = CLng(val(heuStr))
                End If
            End If
        Else
            If InStr(libelleNiveau, "1+2") > 0 Or InStr(libelleNiveau, "1 + 2") > 0 Then
                heuresTalend = 100
            ElseIf InStr(libelleNiveau, "niveau") > 0 Then
                heuresTalend = 50
            End If
        End If

        texteMissions = ""
        If colMissionTerrain > 0 Then texteMissions = CStr(dataTalend(i, colMissionTerrain))
        If colMissionSupport > 0 And CStr(dataTalend(i, colMissionSupport)) <> "" Then
            texteMissions = texteMissions & vbLf & vbLf & _
                            "Missions de support :" & vbLf & _
                            CStr(dataTalend(i, colMissionSupport))
        End If

        ddebut = ""
        dfin = ""
        If colDateDebut > 0 Then ddebut = DateTalendToDate(dataTalend(i, colDateDebut))
        If colDateFin > 0 Then dfin = DateTalendToDate(dataTalend(i, colDateFin))

        dateSignConvertie = ""
        sourceSign = ""
        If colDateSignature > 0 Then
            rawSignVal = dataTalend(i, colDateSignature)
            If VarType(rawSignVal) = vbDate Then
                sourceSign = Format(rawSignVal, "dd/mm/yyyy")
            Else
                sourceSign = Trim(CStr(rawSignVal))
            End If
            dateSignConvertie = DateTalendToDate(rawSignVal)
            If dateSignConvertie = "" And sourceSign <> "" Then
                nbErreurs = nbErreurs + 1
                Call EcrireErreur(ThisWorkbook, dateImport, nomOnglet, _
                                  "Date signature invalide", numEtudiant, i, sourceSign)
            End If
        End If

        If dictEtudiants.Exists(numEtudiant) Then
            ligneEtudiant = dictEtudiants(numEtudiant)
            nbMisAJour = nbMisAJour + 1
        Else
            ligneEtudiant = wsSuivi.Cells(wsSuivi.Rows.Count, colEtudiantSuivi).End(xlUp).Row + 1
            Application.EnableEvents = True
            wsSuivi.Cells(ligneEtudiant, colEtudiantSuivi).Value = numEtudiant
            Application.EnableEvents = False
            lastRowSuivi = ligneEtudiant
            dictEtudiants.Add numEtudiant, ligneEtudiant
            nbCrees = nbCrees + 1
        End If



        If niveauDetecte = "NIV1" Then
            If wsSuivi.Cells(ligneEtudiant, colNiv1Asso).Value <> "" _
               And wsSuivi.Cells(ligneEtudiant, colNiv1Asso).Value <> assoTalend _
               And val(wsSuivi.Cells(ligneEtudiant, colNiv1Heures).Value) < 50 Then
                niveauDetecte = "NIV1BIS"
            End If
        End If

        If estCF And niveauDetecte = "NIV1" Then
            If dictCFNiv1Vu.Exists(numEtudiant) Then
                If val(wsSuivi.Cells(ligneEtudiant, colNiv1Heures).Value) < 50 Then
                    niveauDetecte = "NIV1BIS"
                End If
            Else
                dictCFNiv1Vu.Add numEtudiant, True
            End If
        End If

        If Not estCF And niveauDetecte = "NIV1" And colNiv1SignDebut > 0 Then
            If wsSuivi.Cells(ligneEtudiant, colNiv1SignDebut).Value <> "" _
               And val(wsSuivi.Cells(ligneEtudiant, colNiv1Heures).Value) < 50 Then
                niveauDetecte = "NIV1BIS"
            End If
        End If

        Select Case niveauDetecte

            Case "NIV1"
                If Not estCF And colNiv1SignDebut > 0 Then
                    EcrireSuivi wsSuivi, ligneEtudiant, colNiv1SignDebut, dateSignConvertie, "dd/mm/yyyy"
                End If
                EcrireSuivi wsSuivi, ligneEtudiant, colNiv1Asso, assoTalend
                EcrireSuivi wsSuivi, ligneEtudiant, colNiv1Ville, dataTalend(i, colVille)
                If ddebut <> "" Then EcrireSuivi wsSuivi, ligneEtudiant, colNiv1Debut, CDate(ddebut)
                If dfin <> "" Then EcrireSuivi wsSuivi, ligneEtudiant, colNiv1Fin, CDate(dfin)
                If texteMissions <> "" Then EcrireSuivi wsSuivi, ligneEtudiant, colNiv1Mission, texteMissions
                If colImpact > 0 Then EcrireSuivi wsSuivi, ligneEtudiant, colNiv1Impact, dataTalend(i, colImpact)
                If estCF And colNiv1SignFin > 0 Then
                    EcrireSuivi wsSuivi, ligneEtudiant, colNiv1SignFin, dateSignConvertie
                End If
                EcrireSuivi wsSuivi, ligneEtudiant, colNiv1StatutContrat, CStr(dataTalend(i, colStatutContrat))

            Case "NIV1P2"
                If Not estCF And colNiv1SignDebut > 0 Then
                    EcrireSuivi wsSuivi, ligneEtudiant, colNiv1SignDebut, dateSignConvertie, "dd/mm/yyyy"
                End If
                EcrireSuivi wsSuivi, ligneEtudiant, colNiv1Asso, assoTalend
                EcrireSuivi wsSuivi, ligneEtudiant, colNiv1Ville, dataTalend(i, colVille)
                If ddebut <> "" Then EcrireSuivi wsSuivi, ligneEtudiant, colNiv1Debut, CDate(ddebut)
                If dfin <> "" Then EcrireSuivi wsSuivi, ligneEtudiant, colNiv1Fin, CDate(dfin)
                If texteMissions <> "" Then EcrireSuivi wsSuivi, ligneEtudiant, colNiv1Mission, texteMissions
                If colImpact > 0 Then EcrireSuivi wsSuivi, ligneEtudiant, colNiv1Impact, dataTalend(i, colImpact)
                If estCF And colNiv1SignFin > 0 Then
                    EcrireSuivi wsSuivi, ligneEtudiant, colNiv1SignFin, dateSignConvertie
                End If
                EcrireSuivi wsSuivi, ligneEtudiant, colNiv1StatutContrat, CStr(dataTalend(i, colStatutContrat))
                If Not estCF And colNiv2SignDebut > 0 Then
                    EcrireSuivi wsSuivi, ligneEtudiant, colNiv2SignDebut, dateSignConvertie
                End If
                EcrireSuivi wsSuivi, ligneEtudiant, colNiv2Asso, assoTalend
                EcrireSuivi wsSuivi, ligneEtudiant, colNiv2Ville, dataTalend(i, colVille)
                If ddebut <> "" Then EcrireSuivi wsSuivi, ligneEtudiant, colNiv2Debut, CDate(ddebut)
                If dfin <> "" Then EcrireSuivi wsSuivi, ligneEtudiant, colNiv2Fin, CDate(dfin)
                If texteMissions <> "" Then EcrireSuivi wsSuivi, ligneEtudiant, colNiv2Mission, texteMissions
                If colImpact > 0 Then EcrireSuivi wsSuivi, ligneEtudiant, colNiv2Impact, dataTalend(i, colImpact)
                If estCF And colNiv2SignFin > 0 Then
                    EcrireSuivi wsSuivi, ligneEtudiant, colNiv2SignFin, dateSignConvertie
                End If
                EcrireSuivi wsSuivi, ligneEtudiant, colNiv2StatutContrat, CStr(dataTalend(i, colStatutContrat))

            Case "NIV1BIS"
                If Not estCF And colNiv1bisSignDebut > 0 Then
                    EcrireSuivi wsSuivi, ligneEtudiant, colNiv1bisSignDebut, dateSignConvertie, "dd/mm/yyyy"
                End If
                EcrireSuivi wsSuivi, ligneEtudiant, colNiv1bisAsso, assoTalend
                EcrireSuivi wsSuivi, ligneEtudiant, colNiv1bisVille, dataTalend(i, colVille)
                If ddebut <> "" Then EcrireSuivi wsSuivi, ligneEtudiant, colNiv1bisDebut, CDate(ddebut), "dd/mm/yyyy"
                If dfin <> "" Then EcrireSuivi wsSuivi, ligneEtudiant, colNiv1bisFin, CDate(dfin), "dd/mm/yyyy"
                If texteMissions <> "" Then EcrireSuivi wsSuivi, ligneEtudiant, colNiv1bisMission, texteMissions
                If colImpact > 0 Then EcrireSuivi wsSuivi, ligneEtudiant, colNiv1bisImpact, dataTalend(i, colImpact)
                If estCF And colNiv1bisSignFin > 0 Then
                    EcrireSuivi wsSuivi, ligneEtudiant, colNiv1bisSignFin, dateSignConvertie, "dd/mm/yyyy"
                End If
                EcrireSuivi wsSuivi, ligneEtudiant, colNiv1bisStatutContrat, CStr(dataTalend(i, colStatutContrat))

            Case "NIV2"
                If assoTalend <> niv1AssoExistant Then
                    If Not estCF And colNiv2SignDebut > 0 Then
                        EcrireSuivi wsSuivi, ligneEtudiant, colNiv2SignDebut, dateSignConvertie
                    End If
                    EcrireSuivi wsSuivi, ligneEtudiant, colNiv2Asso, assoTalend
                    EcrireSuivi wsSuivi, ligneEtudiant, colNiv2Ville, dataTalend(i, colVille)
                    If ddebut <> "" Then EcrireSuivi wsSuivi, ligneEtudiant, colNiv2Debut, CDate(ddebut)
                    If dfin <> "" Then EcrireSuivi wsSuivi, ligneEtudiant, colNiv2Fin, CDate(dfin)
                    If texteMissions <> "" Then EcrireSuivi wsSuivi, ligneEtudiant, colNiv2Mission, texteMissions
                    If colImpact > 0 Then EcrireSuivi wsSuivi, ligneEtudiant, colNiv2Impact, dataTalend(i, colImpact)
                    If estCF And colNiv2SignFin > 0 Then
                        EcrireSuivi wsSuivi, ligneEtudiant, colNiv2SignFin, dateSignConvertie
                    End If
                    EcrireSuivi wsSuivi, ligneEtudiant, colNiv2StatutContrat, CStr(dataTalend(i, colStatutContrat))
                End If

        End Select

        If heuresTalend > 0 Then
            Call RepartirHeures(wsSuivi, ligneEtudiant, niveauDetecte, _
                                heuresTalend, assoTalend, estCF, _
                                colNiv1Asso, colNiv1Heures, _
                                colNiv1bisAsso, colNiv1bisHeures, _
                                colNiv2Asso, colNiv2Heures)
        End If

LigneSuivante:
    Next i
    Next passe

End Sub

Sub RepartirHeures(wsSuivi As Worksheet, ligneEtudiant As Long, _
                   niveauDetecte As String, heuresTalend As Long, _
                   assoTalend As String, estCF As Boolean, _
                   colNiv1Asso As Long, colNiv1Heures As Long, _
                   colNiv1bisAsso As Long, colNiv1bisHeures As Long, _
                   colNiv2Asso As Long, colNiv2Heures As Long)

    Dim niv1Asso As String, niv1bisAsso As String, niv2Asso As String
    Dim niv1H As Variant, niv1bisH As Variant, niv2H As Variant

    niv1Asso = CStr(wsSuivi.Cells(ligneEtudiant, colNiv1Asso).Value)
    niv1bisAsso = CStr(wsSuivi.Cells(ligneEtudiant, colNiv1bisAsso).Value)
    niv2Asso = CStr(wsSuivi.Cells(ligneEtudiant, colNiv2Asso).Value)
    niv1H = wsSuivi.Cells(ligneEtudiant, colNiv1Heures).Value
    niv1bisH = wsSuivi.Cells(ligneEtudiant, colNiv1bisHeures).Value
    niv2H = wsSuivi.Cells(ligneEtudiant, colNiv2Heures).Value

    If estCF Then
        Select Case niveauDetecte
            Case "NIV1"
                If niv1Asso <> "" Then
                    If wsSuivi.Cells(ligneEtudiant, colNiv1Heures).Interior.Color <> COULEUR_PROTEGE Then _
                        wsSuivi.Cells(ligneEtudiant, colNiv1Heures).Value = Application.Min(100, heuresTalend)
                End If
            Case "NIV1P2"
                Dim cfH1 As Long, cfH2 As Long
                cfH1 = heuresTalend \ 2: cfH2 = heuresTalend - cfH1
                If niv1Asso <> "" Then
                    If wsSuivi.Cells(ligneEtudiant, colNiv1Heures).Interior.Color <> COULEUR_PROTEGE Then _
                        wsSuivi.Cells(ligneEtudiant, colNiv1Heures).Value = cfH1
                End If
                If niv2Asso <> "" Then
                    If wsSuivi.Cells(ligneEtudiant, colNiv2Heures).Interior.Color <> COULEUR_PROTEGE Then _
                        wsSuivi.Cells(ligneEtudiant, colNiv2Heures).Value = cfH2
                End If
            Case "NIV1BIS"
                If niv1bisAsso <> "" Then
                    If wsSuivi.Cells(ligneEtudiant, colNiv1bisHeures).Interior.Color <> COULEUR_PROTEGE Then _
                        wsSuivi.Cells(ligneEtudiant, colNiv1bisHeures).Value = heuresTalend
                End If
            Case "NIV2"
                If niv2Asso <> "" Then
                    If wsSuivi.Cells(ligneEtudiant, colNiv2Heures).Interior.Color <> COULEUR_PROTEGE Then _
                        wsSuivi.Cells(ligneEtudiant, colNiv2Heures).Value = heuresTalend
                End If
        End Select
        Exit Sub
    End If

    Select Case niveauDetecte
        Case "NIV1"
            If niv1Asso <> "" Then
                If wsSuivi.Cells(ligneEtudiant, colNiv1Heures).Interior.Color <> COULEUR_PROTEGE Then _
                    wsSuivi.Cells(ligneEtudiant, colNiv1Heures).Value = heuresTalend
            End If
        Case "NIV1P2"
            Dim cdH1 As Long, cdH2 As Long
            cdH1 = heuresTalend \ 2: cdH2 = heuresTalend - cdH1
            If niv1Asso <> "" Then
                If wsSuivi.Cells(ligneEtudiant, colNiv1Heures).Interior.Color <> COULEUR_PROTEGE Then _
                    wsSuivi.Cells(ligneEtudiant, colNiv1Heures).Value = cdH1
            End If
            If niv2Asso <> "" Then
                If wsSuivi.Cells(ligneEtudiant, colNiv2Heures).Interior.Color <> COULEUR_PROTEGE Then _
                    wsSuivi.Cells(ligneEtudiant, colNiv2Heures).Value = cdH2
            End If
        Case "NIV1BIS"
            If niv1bisAsso <> "" Then
                If wsSuivi.Cells(ligneEtudiant, colNiv1bisHeures).Interior.Color <> COULEUR_PROTEGE Then _
                    wsSuivi.Cells(ligneEtudiant, colNiv1bisHeures).Value = heuresTalend
            End If
        Case "NIV2"
            If niv2Asso <> "" Then
                If wsSuivi.Cells(ligneEtudiant, colNiv2Heures).Interior.Color <> COULEUR_PROTEGE Then _
                    wsSuivi.Cells(ligneEtudiant, colNiv2Heures).Value = heuresTalend
            End If
    End Select

End Sub


Private Sub EcrireSuivi(ws As Worksheet, r As Long, c As Long, v As Variant, Optional fmt As String = "")
    If c <= 0 Then Exit Sub
    If ws.Cells(r, c).Interior.Color = COULEUR_PROTEGE Then Exit Sub  ' cellule protégée
    ws.Cells(r, c).Value = v
    If fmt <> "" Then ws.Cells(r, c).NumberFormat = fmt
End Sub

