Attribute VB_Name = "f_Exportation"
Option Explicit

Function Exportation_resultat() As Boolean
    
    Dim wb As Workbook              'Ce workbook
    Dim univers As String           'L'univers
    Dim modele As Integer           'Le modèle
    Dim wbNew As Workbook           'Le workbook résultat à créer
    Dim nomFichier As String        'Le nom de wbNew
    Dim chNew As Chart              'Variable servant à associer les graphiques de wbNew pour les modifier
    Dim serie As Series             'Les series de chNew
    Dim formule_chart As String     'Pour modifier les formules des series de chNew
    
    'On initialise
    Exportation_resultat = True
    Set wb = ThisWorkbook
    univers = wb.Worksheets("optimisation").Range("univers").Value
    modele = wb.Worksheets("optimisation").Range("modele").Value
    
    'On nomme le fichier qui va être enregistré en fonction de l'univers et du modèle
    If UCase(univers) = "S&P500" Then
        If modele = 1 Then
            nomFichier = "Resultats_previsions_USA_modele_1.xlsx"
        ElseIf modele = 2 Then
            nomFichier = "Resultats_previsions_USA_modele_2.xlsx"
        Else
            MsgBox "Veuillez corriger le numéro de modèle : 1 ou 2."
            Exportation_resultat = False
            Exit Function
        End If
    ElseIf UCase(univers) = "STOXX600" Then
        If modele = 1 Then
            nomFichier = "Resultats_previsions_Europe_modele_1.xlsx"
        ElseIf modele = 2 Then
            nomFichier = "Resultats_previsions_Europe_modele_2.xlsx"
        Else
            MsgBox "Veuillez corriger le numéro de modèle : 1 ou 2."
            Exportation_resultat = False
            Exit Function
        End If
    Else
        MsgBox "Veuillez corriger l'univers : 'S&P500' ou 'STOXX600'."
        Exportation_resultat = False
        Exit Function
    End If
    
    
    'On ferme le fichier s'il est déjà ouvert
    On Error Resume Next
    Workbooks(nomFichier).Close SaveChanges:=False
    On Error GoTo 0
    
    'On crée un workbook
    Application.SheetsInNewWorkbook = 1
    Set wbNew = Workbooks.Add
    
    'On copie les feuilles "rendements", "performances", "parts" et "stats de régression" dedans
    wb.Worksheets("rendements").Copy After:=wbNew.Sheets(wbNew.Sheets.Count)
    wb.Worksheets("var_fonda").Copy After:=wbNew.Sheets(wbNew.Sheets.Count)
    wb.Worksheets("var_macro").Copy After:=wbNew.Sheets(wbNew.Sheets.Count)
    wb.Worksheets("performances réelles").Copy After:=wbNew.Sheets(wbNew.Sheets.Count)
    wb.Worksheets("performances théoriques").Copy After:=wbNew.Sheets(wbNew.Sheets.Count)
    wb.Worksheets("parts").Copy After:=wbNew.Sheets(wbNew.Sheets.Count)
    wb.Worksheets("stats de régression").Copy After:=wbNew.Sheets(wbNew.Sheets.Count)
    
    'On copie les feuilles graphiques "Graphique VAD = Faux" et "Graphique VAD = Vrai" dedans
    wb.Charts("Graphique réel VAD = Faux").Copy After:=wbNew.Sheets(wbNew.Sheets.Count)
    wb.Charts("Graphique théorique VAD = Faux").Copy After:=wbNew.Sheets(wbNew.Sheets.Count)
    wb.Charts("Graphique réel VAD = Vrai").Copy After:=wbNew.Sheets(wbNew.Sheets.Count)
    wb.Charts("Graphique théorique VAD = Vrai").Copy After:=wbNew.Sheets(wbNew.Sheets.Count)
    
    'On supprime la feuille vide initiale du nouveau classeur
    Application.DisplayAlerts = False
    wbNew.Sheets(1).Delete
    Application.DisplayAlerts = True
    
    'On associe chNew aux feuilles graphiques pour pouvoir supprime les liens vers ThisWorkbook dans les formules des séries des graphiques
    For Each chNew In wbNew.Charts
        For Each serie In chNew.SeriesCollection
            formule_chart = serie.Formula
            formule_chart = Replace(formule_chart, "[" & ThisWorkbook.Name & "]", "")
            serie.Formula = formule_chart
        Next serie
    Next chNew
    
    'On sauvegarde au même endroit que ce fichier
    'Sans alerte, pour remplacer un éventuel ancien fichier de résultats
    Application.DisplayAlerts = False
    wbNew.SaveAs ThisWorkbook.Path & "\" & nomFichier, FileFormat:=xlOpenXMLWorkbook
    Application.DisplayAlerts = True
End Function
