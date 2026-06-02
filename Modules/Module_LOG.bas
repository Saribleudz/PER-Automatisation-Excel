Attribute VB_Name = "Module_LOG"

Private Const NOM_LOG        As String = "LOG_QUALITE"
Private Const COL_EXEC_START As Long = 1    ' Résumé exécution : A-H
Private Const COL_ERR_START  As Long = 10   ' Erreurs parsing : J-O

Sub InitLog(wb As Workbook)
    Dim wsLog As Worksheet
    On Error Resume Next
    Set wsLog = wb.Worksheets(NOM_LOG)
    On Error GoTo 0

    If wsLog Is Nothing Then
        Set wsLog = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        wsLog.Name = NOM_LOG
    Else
        wsLog.Cells.Clear
    End If

    With wsLog.Cells(1, COL_EXEC_START)
        .Value = "RÉSUMÉ D'EXÉCUTION"
        .Font.Bold = True
        .Interior.Color = RGB(68, 114, 196)
        .Font.Color = RGB(255, 255, 255)
    End With

    Dim hdrs As Variant
    hdrs = Array("Date / heure", "Onglet", "Lignes lues", "Étudiants créés", "Mis à jour", "INCONNU", "Ignorées", "Erreurs")
    Dim c As Long
    For c = 0 To UBound(hdrs)
        With wsLog.Cells(2, COL_EXEC_START + c)
            .Value = hdrs(c): .Font.Bold = True
            .Interior.Color = RGB(189, 215, 238)
        End With
    Next c

    With wsLog.Cells(1, COL_ERR_START)
        .Value = "ERREURS DE PARSING"
        .Font.Bold = True
        .Interior.Color = RGB(192, 0, 0)
        .Font.Color = RGB(255, 255, 255)
    End With

    Dim hErr As Variant
    hErr = Array("Date / heure", "Onglet", "Type", "N° étudiant", "Ligne talend", "Valeur brute")
    For c = 0 To UBound(hErr)
        With wsLog.Cells(2, COL_ERR_START + c)
            .Value = hErr(c): .Font.Bold = True
            .Interior.Color = RGB(255, 199, 91)
        End With
    Next c

    wsLog.Columns.AutoFit
    wsLog.Columns(COL_ERR_START - 1).ColumnWidth = 3
End Sub

Sub EcrireLog(wb As Workbook, dateImport As Date, onglet As String, _
              nbLignes As Long, nbCrees As Long, nbMisAJour As Long, _
              nbInconnus As Long, nbIgnorees As Long, nbErreurs As Long)
    Dim wsLog As Worksheet
    On Error Resume Next
    Set wsLog = wb.Worksheets(NOM_LOG)
    On Error GoTo 0
    If wsLog Is Nothing Then Exit Sub

    Dim r As Long
    r = wsLog.Cells(wsLog.Rows.Count, COL_EXEC_START).End(xlUp).Row + 1

    wsLog.Cells(r, COL_EXEC_START).Value = dateImport
    wsLog.Cells(r, COL_EXEC_START).NumberFormat = "dd/mm/yyyy hh:mm:ss"
    wsLog.Cells(r, COL_EXEC_START + 1).Value = onglet
    wsLog.Cells(r, COL_EXEC_START + 2).Value = nbLignes
    wsLog.Cells(r, COL_EXEC_START + 3).Value = nbCrees
    wsLog.Cells(r, COL_EXEC_START + 4).Value = nbMisAJour
    wsLog.Cells(r, COL_EXEC_START + 5).Value = nbInconnus
    wsLog.Cells(r, COL_EXEC_START + 6).Value = nbIgnorees
    wsLog.Cells(r, COL_EXEC_START + 7).Value = nbErreurs

    If nbInconnus > 0 Then wsLog.Cells(r, COL_EXEC_START + 5).Interior.Color = RGB(255, 199, 91)
    If nbIgnorees > 0 Then wsLog.Cells(r, COL_EXEC_START + 6).Interior.Color = RGB(255, 199, 91)
    If nbErreurs > 0 Then wsLog.Cells(r, COL_EXEC_START + 7).Interior.Color = RGB(255, 199, 91)
    wsLog.Columns("A:H").AutoFit
End Sub

Sub EcrireErreur(wb As Workbook, dateImport As Date, ByVal nomOnglet As String, _
                 ByVal typeErreur As String, ByVal numEtudiant As String, _
                 ligneTalend As Long, ByVal valeurBrute As String)
    Dim wsLog As Worksheet
    On Error Resume Next
    Set wsLog = wb.Worksheets(NOM_LOG)
    On Error GoTo 0
    If wsLog Is Nothing Then Exit Sub

    Dim r As Long
    r = wsLog.Cells(wsLog.Rows.Count, COL_ERR_START).End(xlUp).Row + 1

    wsLog.Cells(r, COL_ERR_START).Value = dateImport
    wsLog.Cells(r, COL_ERR_START).NumberFormat = "dd/mm/yyyy hh:mm:ss"
    wsLog.Cells(r, COL_ERR_START + 1).Value = nomOnglet
    wsLog.Cells(r, COL_ERR_START + 2).Value = typeErreur
    wsLog.Cells(r, COL_ERR_START + 3).Value = numEtudiant
    wsLog.Cells(r, COL_ERR_START + 4).Value = ligneTalend
    wsLog.Cells(r, COL_ERR_START + 5).Value = valeurBrute

    Select Case typeErreur
        Case "Date signature invalide": wsLog.Cells(r, COL_ERR_START + 2).Interior.Color = RGB(255, 199, 91)
        Case "Association vide": wsLog.Cells(r, COL_ERR_START + 2).Interior.Color = RGB(255, 235, 156)
        Case "N° étudiant vide": wsLog.Cells(r, COL_ERR_START + 2).Interior.Color = RGB(198, 224, 180)
        Case "Niveau INCONNU": wsLog.Cells(r, COL_ERR_START + 2).Interior.Color = RGB(189, 189, 189)
    End Select
    wsLog.Columns("J:O").AutoFit
End Sub

Sub EcrireLogCrash(wb As Workbook, dateImport As Date, nomOnglet As String, messageErreur As String)
    Dim wsLog As Worksheet
    On Error Resume Next
    Set wsLog = wb.Worksheets(NOM_LOG)
    On Error GoTo 0
    If wsLog Is Nothing Then Exit Sub

    Dim r As Long
    r = wsLog.Cells(wsLog.Rows.Count, COL_EXEC_START).End(xlUp).Row + 1

    wsLog.Cells(r, COL_EXEC_START).Value = dateImport
    wsLog.Cells(r, COL_EXEC_START).NumberFormat = "dd/mm/yyyy hh:mm:ss"
    wsLog.Cells(r, COL_EXEC_START + 1).Value = nomOnglet
    wsLog.Cells(r, COL_EXEC_START + 7).Value = "CRASH : " & messageErreur

    With wsLog.Range(wsLog.Cells(r, COL_EXEC_START), wsLog.Cells(r, COL_EXEC_START + 7))
        .Interior.Color = RGB(255, 82, 82)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
    End With
    wsLog.Columns("A:H").AutoFit
End Sub
