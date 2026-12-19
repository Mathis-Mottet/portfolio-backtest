Attribute VB_Name = "d_proc_optimisation"
Option Explicit

Sub proc_Opti()
    
    Dim ws As Variant               'Pour boucler à la fin sur les worksheets à mettre en forme
    
    Dim wb As Workbook              'ThisWorkBook
    Dim wsR As Worksheet            'Feuille des rendements mensuels
    Dim wsFonda As Worksheet        'Feuille de variable fondamentale
    Dim wsMacro As Worksheet        'Feuille de variable macroéconomique
    Dim wsOpt As Worksheet          'Feuille d'optimisation (solver, paramètres)
    Dim wsPerf As Worksheet         'Feuille des performances et résultats réels
    Dim wsTheo As Worksheet         'Feuille des performances et résultats théoriques
    Dim wsParts As Worksheet        'Feuille des parts dans le portefeuille optimisé
    Dim wsReg As Worksheet          'Feuille des statistiques de régression
    
    Dim wsTmp As Worksheet          'Feuille qui stocke les valeurs de la régression linéaire (LINEST n'accepte pas les tableaux ici)
    
    Dim modele As Integer               'Le modèle (1 ou 2)
    Dim modele_descriptif As String     'Le modèle avec ses valeurs
    
    Dim horizon As Integer          'Durée de détention du portefeuille (en mois)
    Dim estimation As Integer       'Fenêtre d'estimation glissante (en mois)
    Dim nbre As Integer             'Nombre de titres dans l'univers
    Dim observ As Integer           'Nombre total de périodes disponibles dans wsR
    Dim observPerf As Integer       'Nombre d'observation dans wsPerfs une fois la procédure terminée
    Dim observParts As Integer      'Nombre d'observation dans wsParts une fois la procédure terminée
    Dim observReg As Integer        'Nombre d'observation dans wsReg une fois la procédure terminée
    
    Dim aversion_utilisateur As Double      'Aversion au risque saisie par l'utilisateur dans wsOpt
    Dim av As Double                        'Aversion courante dans la boucle MaxEC (av= 1 ; 3 ; 5)
    Dim VAD As Variant                      'Boucle sur la vente à découvert (VAD)
    
    Dim part_reportee As Boolean        'Bool pour savoir si on a reporté les parts du portefeuille
    
    Dim a As Integer            'Compteur
    Dim i As Integer            'Ligne courante dans wsR (début de la fenêtre d'estimation)
    Dim j As Integer            'Mois courant dans l'horizon d'investissement (boucle qui permet d'évaluer le portefeuille)
    Dim k As Integer            'Ligne courante d'écriture dans wsPerf
    Dim k_memoire As Integer    'Garde en mémoire k
    Dim p As Integer            'Ligne courante dans wsParts
    Dim q As Integer            'Colonne courante dans wsParts
    Dim c As Integer            'Décalage de colonne pour les portefeuilles MaxEC
    Dim s As Integer            'Compteur titre (boucle Er et cov)
    Dim m As Integer            'Compteur titre (boucle cov)
    Dim z As Integer            'Ligne courante dans wsReg
    Dim z_memoire As Integer    'Garde en mémoire z
    Dim colonne As Integer      'Colonne de départ d'écriture dans wsPerf (décalée au changement de VAD)
    
    Dim cel As Range        'Pour boucle For Each
    
    Dim rgPerf As Range                 'Range pour travailler sur wsPerf
    Dim rgTheo As Range                 'Range pour travailler sur wsTheo
    Dim rgParts As Range                'Range pour travailler sur wsPart (calcul HHI)
    Dim rgReg As Range                  'Range pour travailler sur wsReg
    Dim rgEstimation As Range           'Fenêtre d'estimation glissante dans wsR
    Dim rgFonda As Range                'Fenêtre d'estimation glissante dans wsFonda
    Dim rgMacro As Range                'Fenêtre d'estimation glissante dans wsMacro
    Dim rgHorizon As Range              'Mois d'investissement effectif dans wsR (après rgEstimation)
    
    Dim alpha As Double             'Coefficient alpha issu de la régression (constante)
    Dim t_alpha As Double           't de Student de alpha
    Dim beta As Double              'Coefficient beta issu de la régression (pour var_fonda)
    Dim t_beta As Double            't de Student de beta
    Dim gamma As Double             'Coefficient gamma issu de la régression (pour var_macro)
    Dim t_gamma As Double           't de Student de gamma
    Dim R2 As Double                'R2 du modèle
    
    Dim rendement_portefeuille As Double            'Rendement du portefeuille en t
    Dim rPerf() As Double                           'Vecteurs de rendements de wsPerf
    Dim rTheo() As Double                           'Vecteurs de rendements de wsPerf
    Dim nbre_rendement_Perf As Integer              'Nombre de rendements de r() valides pour wsPerf
    Dim nbre_rendement_Theo As Integer              'Nombre de rendements de r() valides pour wsTheo
    Dim indicateurs() As Variant                    'Tableaux des indicateurs de performance
    Dim portefeuilles() As Variant                  'Tableaux des noms des portefeuilles
    
    Dim ch As Chart                 'Graphique
    Dim nom_series() As String      'Nom des series du graphique
    Dim rgX As Range                'Plage des abscisses du graphique (les dates)
    
    
    '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
    '%%%%%%%%%%%%%% Mise en place %%%%%%%%%%%%%%%%%
    '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
    
    'On désactive l'affichage et le recalcul pour accélérer l'exécution
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    
    'On initialise la feuille "optimisation"
    Call Init_Opti
    
    'On affecte les feuilles
    Set wb = ThisWorkbook
    Set wsR = wb.Worksheets("rendements")
    Set wsFonda = wb.Worksheets("var_fonda")
    Set wsMacro = wb.Worksheets("var_macro")
    Set wsOpt = wb.Worksheets("optimisation")
    Set wsPerf = wb.Worksheets("performances réelles")
    Set wsTheo = wb.Worksheets("performances théoriques")
    Set wsParts = wb.Worksheets("parts")
    Set wsReg = wb.Worksheets("stats de régression")
    
    'On récupère la durée de la fenêtre d'estimation et la durée de la fenêtre d'investissement
    horizon = wsOpt.Range("horizon").Value
    estimation = wsOpt.Range("estimation").Value
    
    'On calcule le nombre de titres et de périodes
    nbre = wsR.Cells(1, wsR.Columns.Count).End(xlToLeft).Column - 2
    observ = wsR.Cells(wsR.Rows.Count, 1).End(xlUp).Row - 2
    
    'On vérifie que les paramètres utilisateurs sont bons
    If horizon + estimation > observ Then
        MsgBox ("La période d'estimation pour définir le portefeuille additionné à l'horizon du portefeuille " & _
        "ne peuvent pas dépasser le nombre d'observation : " & observ)
        Exit Sub
    End If
    
    'On vérifie que la fenêtre d'estimation est plus longue que l'horizon (nécessaire pour calcul régression)
    If estimation - horizon <= 0 Then
        MsgBox ("La fenêtre d'estimation doit être plus longue que l'horizon.")
        Exit Sub
    End If
    
    'On crée la feuille "tmp_regression" pour stocker les valeurs de la régression linéaire, car LINEST n'accepte pas les tableaux ici
    On Error Resume Next
    Set wsTmp = wb.Worksheets("tmp_regression")
    On Error GoTo 0
    
    If wsTmp Is Nothing Then
        Set wsTmp = ThisWorkbook.Worksheets.Add
        wsTmp.Name = "tmp_regression"
    End If
    
    'On récupère l'aversion de l'utilisateur de base et le modele
    aversion_utilisateur = wsOpt.Range("aversion").Value
    modele = wsOpt.Range("modele").Value
    modele_descriptif = "Modèle " & modele
    For a = 2 To wsOpt.Range("modele_" & modele).Columns.Count
        modele_descriptif = modele_descriptif & " | " & wsOpt.Range("modele_" & modele).Cells(1, a).Value
    Next a
    
    'On efface les feuilles wsPerf/wsTheo/wsParts/wsReg
    wsPerf.Cells.Clear
    wsTheo.Cells.Clear
    wsParts.Cells.Clear
    wsReg.Cells.Clear
    
    'On supprime les graphiques
    Application.DisplayAlerts = False
    For Each ch In ThisWorkbook.Charts
        ch.Delete
    Next ch
    Application.DisplayAlerts = True
    
    'Le tableau de nos portefeuilles et de nos indicateurs
    portefeuilles = Array("Portefeuille MinVar", _
    "Portefeuille MaxEC av=1", _
    "Portefeuille MaxEC av=3", _
    "Portefeuille MaxEC av=5", _
    "Portefeuille équipondéré", _
    wsR.Cells(1, 2).Value) 'L'indice de marché
    
    indicateurs = Array("Rendement annualisé", _
    "Volatilité annualisée", _
    "Ratio de Sharpe TSR=" & wsOpt.Range("tx_sans_risque").Value, _
    "Equivalent certain av=" & aversion_utilisateur, _
    "Maximum drawdown", _
    "Ratio de Calmar", _
    "Kurtosis", _
    "Value at Risk 5% Normale", _
    "Value at Risk 5% Historique", _
    "HHI moyen")
    
    '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
    '%%%%%%% Mise en forme de wsReg %%%%%%%%%%%%%%
    '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
    
    z = 9           'ligne initiale sur wsReg
    z_memoire = z   'garde en mémoire z pour la mise en forme de wsReg tout à la fin
    
    'On met en forme la feuille wsReg qui accueillera les statistiques de régression (ne dépend pas de la VAD)
    For s = 1 To nbre
    
        'Le nom du secteur
        With wsReg.Cells(z - 2, 1 + (s - 1) * 9)
            .Value = wsR.Cells(1, 2 + s).Value
            .Font.Color = vbRed
            .Font.Bold = True
        End With
        
        'Les en-têtes
        With wsReg.Cells(z - 1, 1 + (s - 1) * 9).Resize(1, 8)
            .Value = Array("Date", "alpha", "t_alpha", "beta", "t_beta", "gamma", "t_gamma", "R2")
            .Font.Bold = True
        End With
    Next s
    
    '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
    '%%%%%%% Mise en place de la VAD %%%%%%%%%%%%%%
    '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
    
    'On définit la colonne d'écriture qui vont changer avec la boucle VAD !
    colonne = 1     'colonne initiale sur wsPerfs et wsTheo
    q = 1           'colonne initiale sur wsParts
    
    'On fait deux passages dans la boucle pour calculer les portefeuilles avec et sans VAD
    For Each VAD In Array(False, True)
        
        'On change de système de vente à découverte
        wsOpt.Range("VAD").Value = VAD
        
        '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
        '%%%%%%% Mise en forme de wsPerf, wsTheo, wsParts et wsReg %%%%%%%%%%%%
        '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
        
        'On rentre les paramètres estimation ; horizon et modèle dans les feuilles wsPerf et wsTheo pour avoir une trace
        With wsPerf.Cells(1, colonne)
            .Value = "Estimation = " & estimation
            .Font.Bold = True
            .Font.Color = vbRed
        End With
        
        With wsTheo.Cells(1, colonne)
            .Value = "Estimation = " & estimation
            .Font.Bold = True
            .Font.Color = vbRed
        End With
        
        With wsPerf.Cells(2, colonne)
            .Value = "Horizon = " & horizon
            .Font.Bold = True
            .Font.Color = vbRed
        End With
        
        With wsTheo.Cells(2, colonne)
            .Value = "Horizon = " & horizon
            .Font.Bold = True
            .Font.Color = vbRed
        End With
        
        With wsPerf.Cells(3, colonne).Resize(1, 3)
            .Value = wsOpt.Range("modele_" & modele).Value
            .Font.Bold = True
            .Font.Color = vbGreen
        End With
        
        With wsTheo.Cells(3, colonne).Resize(1, 3)
            .Value = wsOpt.Range("modele_" & modele).Value
            .Font.Bold = True
            .Font.Color = vbGreen
        End With
        
        'On définit la position initiale sur les feuilles
        i = 3           'ligne initiale sur wsR
        k = 17          'ligne initiale sur wsPerf
        k_memoire = k   'garde en mémoire k pour le calcul des indicateurs plus tard
        p = 1           'ligne initiale sur wsParts
        
        
        'On met en place les champs dans wsPerfs et wsTheo
        With wsPerf.Cells(k, colonne)
            .Value = "Date"
            .Offset(0, 1).Resize(1, 6).Value = portefeuilles
            .EntireColumn.NumberFormat = "dd/mm/yyyy"
        End With
        
        With wsTheo.Cells(k, colonne)
            .Value = "Date"
            .Offset(0, 1).Resize(1, 6).Value = portefeuilles
            .EntireColumn.NumberFormat = "dd/mm/yyyy"
        End With
        k = k + 1
        
        'On met en place les champs dans wsParts
        With wsParts.Cells(p, q)
            .Value = "Vente à découverte = " & wsOpt.Range("VAD").Value
            .Font.Bold = True
            With .Offset(1, 0)
                .Value = "Portefeuille MinVar"
                .Offset(1, 0).Value = "date"
                .Offset(1, 1).Resize(1, nbre) = WorksheetFunction.Transpose(wsOpt.Range("parts").Offset(0, -1))
                .EntireColumn.NumberFormat = "dd/mm/yyyy"
            End With
        End With
        
        With wsParts.Cells(p, q + (nbre + 2))
            .Value = "Vente à découverte = " & wsOpt.Range("VAD").Value
            .Font.Bold = True
            With .Offset(1, 0)
                .Value = "Portefeuille MaxEC av=1"
                .Offset(1, 0).Value = "date"
                .Offset(1, 1).Resize(1, nbre) = WorksheetFunction.Transpose(wsOpt.Range("parts").Offset(0, -1))
                .EntireColumn.NumberFormat = "dd/mm/yyyy"
            End With
        End With
        
        With wsParts.Cells(p, q + 2 * (nbre + 2))
            .Value = "Vente à découverte = " & wsOpt.Range("VAD").Value
            .Font.Bold = True
            With .Offset(1, 0)
                .Value = "Portefeuille MaxEC av=3"
                .Offset(1, 0).Value = "date"
                .Offset(1, 1).Resize(1, nbre) = WorksheetFunction.Transpose(wsOpt.Range("parts").Offset(0, -1))
                .EntireColumn.NumberFormat = "dd/mm/yyyy"
            End With
        End With
        
        With wsParts.Cells(p, q + 3 * (nbre + 2))
            .Value = "Vente à découverte = " & wsOpt.Range("VAD").Value
            .Font.Bold = True
            With .Offset(1, 0)
                .Value = "Portefeuille MaxEC av=5"
                .Offset(1, 0).Value = "date"
                .Offset(1, 1).Resize(1, nbre) = WorksheetFunction.Transpose(wsOpt.Range("parts").Offset(0, -1))
                .EntireColumn.NumberFormat = "dd/mm/yyyy"
            End With
        End With
        
        'On se décale de deux lignes sur wsParts pour se positionner ligne 3 soit là où il y a les en-têtes des champs
        p = p + 2
        
        'On commence avec un portefeuille de valeur 100 au dernier mois d'estimation
        With wsPerf.Cells(k, colonne)
            .Value = wsR.Cells(i + estimation - 1, 1).Value
            .Offset(0, 1).Resize(1, 6).Value = 100
        End With
        
        With wsTheo.Cells(k, colonne)
            .Value = wsR.Cells(i + estimation - 1, 1).Value
            .Offset(0, 1).Resize(1, 6).Value = 100
        End With
        
        'On boucle sur les lignes de la feuille wsR jusqu'à rencontrer un vide pour la fenêtre d'estimation
        Do
            
            '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
            '%%%%%%% Mise en place des fenêtres d'estimation et d'horizon %%%%%%%%%%%%
            '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
            
            'On affecte à rgEstimation la plage des rendements commençant en i et comptant "estimation" lignes dans la feuille "rendements"
            Set rgEstimation = wsR.Cells(i, 3).Resize(estimation, nbre)
            
            'On fait de même pour les variables explicatives
            Set rgFonda = wsFonda.Cells(i, 3).Resize(estimation, nbre)
            Set rgMacro = wsMacro.Cells(i, 2).Resize(estimation, 1)
            
            'On calcule les rendements moyens et covariances sur rgEstimation
            For s = 1 To nbre
                
                'On lance la régression pour déterminer le rendement moyen estimé économétriquement et le met dans wsOpt pour le titre "s"
                wsOpt.Range("Er").Cells(s, 1).Value = regression_Er(rgEstimation.Columns(s), rgFonda.Columns(s), rgMacro.Columns(1), _
                estimation, horizon, _
                alpha, t_alpha, _
                beta, t_beta, _
                gamma, t_gamma, _
                R2)
                
                'Les statistiques à proprement parlé dans wsReg ligne "z". La feuille a été mise en forme avant la boucle. _
                De plus, cela ne dépend pas de la boucle VAD, donc on ne l'exécute qu'une fois grâce au If Else
                If VAD = False Then
                    wsReg.Cells(z, 1 + (s - 1) * 9).Value = wsR.Cells(i + estimation - 1, 1).Value  'La date déterminée un mois plus tôt que "wsParts"
                    wsReg.Cells(z, 2 + (s - 1) * 9).Resize(1, 7) = Array(alpha, t_alpha, beta, t_beta, gamma, t_gamma, R2)
                End If
                
                'La matrice de variance-covariance
                For m = 1 To s
                    'On met la covariance entre chaque titre dans wsOpt
                    wsOpt.Range("cov").Cells(s, m).Value = WorksheetFunction.Covar(rgEstimation.Columns(s), rgEstimation.Columns(m))
                    wsOpt.Range("cov").Cells(m, s).Value = wsOpt.Range("cov").Cells(s, m).Value
                Next m
            Next s
            
            'On définit rgHorizon, le range comportant les rendements de l'horizon dans wsR (donc une ligne après rgEstimation)
            Set rgHorizon = rgEstimation.Offset(estimation, 0).Resize(horizon, nbre)
        
            '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
            '%%%%%%%%% Optimisation et calcul des rendements de portefeuilles %%%%%%%%%%
            '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
        
            'On active la feuille "optimisation" pour le Solver
            wsOpt.Activate
            
            'On met en place le Solver MinVar
            Call procMinVar
            
            'On lance le Solver
            SolverSolve Userfinish:=True
            
            'On calcule le rendement du portefeuille. Pour se faire, on récupère le rendement de chaque titre et le multiplie par sa part dans le portefeuille optimisé _
            Puis avec ce rendement on évalue la valeur du portefeuille et on la met dans wsPerf
            part_reportee = False
            For j = 1 To horizon
                'On évalue si dans la fenêtre d'horizon on est arrivé sur une cellule vide : on stop car plus possible d'évaluer le portefeuille
                If rgEstimation.Cells(estimation + j, -1).Value = "" Then Exit For
                
                'On reporte la date de l'horizon j dans wsPerf et wsTheo
                wsPerf.Cells(k + j, colonne).Value = rgEstimation.Cells(estimation + j, -1).Value
                wsTheo.Cells(k + j, colonne).Value = rgEstimation.Cells(estimation + j, -1).Value
                
                'On calcule le rendement du portefeuille qui détermine l'évolution de la valeur du portefeuille de wsPerf
                rendement_portefeuille = WorksheetFunction.MMult(rgHorizon.Rows(j), wsOpt.Range("parts"))(1)
                wsPerf.Cells(k + j, colonne + 1).Value = wsPerf.Cells(k + j - 1, colonne + 1).Value * (1 + rendement_portefeuille)
                
                'On calcule le rendement attendu théoriquement, donc pas celui qui est réalisé mais celui du Solver dans wsTheo
                rendement_portefeuille = WorksheetFunction.MMult(WorksheetFunction.Transpose(wsOpt.Range("Er")), wsOpt.Range("parts"))(1)
                wsTheo.Cells(k + j, colonne + 1).Value = wsTheo.Cells(k + j - 1, colonne + 1).Value * (1 + rendement_portefeuille)
                
                'On reporte dans wsParts la date d'investissement et "parts" si ce n'est pas déjà fait pour ce portefeuille (une fois par investissement)
                If part_reportee = False Then
                    wsParts.Cells(p + 1, q).Value = rgEstimation.Cells(estimation + j, -1).Value
                    wsParts.Cells(p + 1, q + 1).Resize(1, nbre).Value = WorksheetFunction.Transpose(wsOpt.Range("parts"))
                    part_reportee = True
                End If
            Next j
            
            'On met en place le Solver MaxEC
            Call procMaxEC
            
            'On initialise les colonnes relatives aux différentes valeurs d'aversion dans wsPerf
            c = 1
            For av = 1 To 5 Step 2 'Boucle sur les niveaux d'aversion (1;3;5)
                
                'On redéfinit l'aversion sur la feuille
                wsOpt.Range("aversion").Value = av
                
                'On active la feuille "optimisation" pour le Solver
                wsOpt.Activate
                
                'On lance le Solver
                SolverSolve Userfinish:=True
            
                'On calcule le rendement du portefeuille. Pour se faire, on récupère le rendement de chaque titre et le multiplie par sa part dans le portefeuille optimisé _
                Puis avec ce rendement on évalue la valeur du portefeuille et on la met dans wsPerf
                part_reportee = False
                For j = 1 To horizon
                    'On évalue si dans la fenêtre d'horizon on est arrivé sur une cellule vide : on stop car plus possible d'évaluer le portefeuille
                    If rgEstimation.Cells(estimation + j, -1).Value = "" Then Exit For
                    
                    'On calcule le rendement du portefeuille qui détermine l'évolution de la valeur du portefeuille de wsPerf
                    rendement_portefeuille = WorksheetFunction.MMult(rgHorizon.Rows(j), wsOpt.Range("parts"))(1)
                    wsPerf.Cells(k + j, colonne + 1 + c).Value = wsPerf.Cells(k + j - 1, colonne + 1 + c).Value * (1 + rendement_portefeuille)
                    
                    'On calcule le rendement attendu théoriquement, donc pas celui qui est réalisé mais celui du Solver dans wsTheo
                    rendement_portefeuille = WorksheetFunction.MMult(WorksheetFunction.Transpose(wsOpt.Range("Er")), wsOpt.Range("parts"))(1)
                    wsTheo.Cells(k + j, colonne + 1 + c).Value = wsTheo.Cells(k + j - 1, colonne + 1 + c).Value * (1 + rendement_portefeuille)
                    
                    'On reporte dans wsParts la date d'investissement et "parts" si ce n'est pas déjà fait pour ce portefeuille (une fois par investissement)
                    If part_reportee = False Then
                        wsParts.Cells(p + 1, q + c * (nbre + 2)).Value = rgEstimation.Cells(estimation + j, -1).Value
                        wsParts.Cells(p + 1, q + c * (nbre + 2) + 1).Resize(1, nbre).Value = WorksheetFunction.Transpose(wsOpt.Range("parts"))
                        part_reportee = True
                    End If
                Next j
                
                'On se décale d'une colonne à droite
                c = c + 1
        
            Next av
        
            'On remet l'aversion de base données par l'utilisateur sur la feuille
            wsOpt.Range("aversion").Value = aversion_utilisateur
            
            'On calcule les parts du portefeuille equipondéré
            wsOpt.Range("parts").Value = 1 / nbre
                
            'On calcule le rendement du portefeuille. Pour se faire, on récupère le rendement de chaque titre et le multiplie par sa part dans le portefeuille optimisé _
            Puis avec ce rendement on évalue la valeur du portefeuille et on la met dans wsPerf
            For j = 1 To horizon
                'On évalue si dans la fenêtre d'horizon on est arrivé sur une cellule vide : on stop car plus possible d'évaluer le portefeuille
                If rgEstimation.Cells(estimation + j, -1).Value = "" Then Exit For
                
                'On calcule le rendement du portefeuille qui détermine l'évolution de la valeur du portefeuille _
                On le fait pour wsPerf et wsTheo
                rendement_portefeuille = WorksheetFunction.MMult(rgHorizon.Rows(j), wsOpt.Range("parts"))(1)
                wsPerf.Cells(k + j, colonne + 5).Value = wsPerf.Cells(k + j - 1, colonne + 5).Value * (1 + rendement_portefeuille)
                wsTheo.Cells(k + j, colonne + 5).Value = wsTheo.Cells(k + j - 1, colonne + 5).Value * (1 + rendement_portefeuille)
                
                'On calcule la valeur de l'indice de marché _
                On le fait pour wsPerf et wsTheo
                wsPerf.Cells(k + j, colonne + 6).Value = wsPerf.Cells(k + j - 1, colonne + 6).Value * (1 + rgHorizon.Cells(j, 0).Value)
                wsTheo.Cells(k + j, colonne + 6).Value = wsTheo.Cells(k + j - 1, colonne + 6).Value * (1 + rgHorizon.Cells(j, 0).Value)
            Next j
        
            
            'On incrémente la position dans wsR, wsPerf/wsTheo et wsParts pour passer à un nouvel investissement
            i = i + horizon
            k = k + horizon
            p = p + 1
            z = z + 1
            
        Loop Until wsR.Cells(i + estimation, 1).Value = ""
        
        '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
        '%%%%%%%%% Mise en forme de wsParts %%%%%%%%%%
        '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
        
        'On détermine combien de ligne avec parts de portefeuille qui évolue sur wsParts on a et on associe rgParts
        observParts = wsParts.Cells(wsParts.Rows.Count, 1).End(xlUp).Row - 3
        For j = 0 To 3
            Set rgParts = wsParts.Cells(4, q + j * (nbre + 2) + 1).Resize(observParts, nbre)
            rgParts.NumberFormat = "0%"
            rgParts.Rows(0).Font.Bold = True
        Next j
        
        
        '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
        '%%%%%%%%% Mise en forme des equity curves %%%%%%%%%%
        '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
        
        'On redéfinit k à la ligne du début des valorisations de portefeuilles à 100
        k = k_memoire + 1
        
        'On met en place un tableau pour nos portefeuilles et indicateurs de performances
        With wsPerf.Cells(5, colonne)
            .Value = "Vente à découverte = " & wsOpt.Range("VAD").Value
            .Font.Bold = True
        End With
        wsPerf.Cells(5, colonne + 1).Resize(1, 6).Value = portefeuilles
        wsPerf.Cells(6, colonne).Resize(10, 1).Value = WorksheetFunction.Transpose(indicateurs)
        
        With wsTheo.Cells(5, colonne)
            .Value = "Vente à découverte = " & wsOpt.Range("VAD").Value
            .Font.Bold = True
        End With
        wsTheo.Cells(5, colonne + 1).Resize(1, 6).Value = portefeuilles
        wsTheo.Cells(6, colonne).Resize(10, 1).Value = WorksheetFunction.Transpose(indicateurs)
    
        'On détermine le nombre de mois de cotation du portefeuille on a (observPerf) et associe la plage de nos equity curves _
        aussi bien pour wsPerf que wsTheo car c'est le même nombre d'observation
        observPerf = wsPerf.Cells(wsPerf.Rows.Count, colonne).End(xlUp).Row - k_memoire
        Set rgPerf = wsPerf.Cells(k, colonne + 1).Resize(observPerf, 6)
        Set rgTheo = wsTheo.Cells(k, colonne + 1).Resize(observPerf, 6)
        
        'On met en forme les range
        With rgPerf
            .NumberFormat = "0.00"
            .Offset(0, -1).HorizontalAlignment = xlCenter
        End With
        
        With rgTheo
            .NumberFormat = "0.00"
            .Offset(0, -1).HorizontalAlignment = xlCenter
        End With
        
        '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
        '%%%%%%%%% Calcul et mise en forme du tableau des indicateurs %%%%%%%%%%
        '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
        
        'On boucle sur nos 6 portefeuilles pour calculer les indicateurs à partir des equity curves
        For i = 1 To 6
            
            'On calcule les rendements sur les mois valides uniquement pour wsPerf et wsTheo
            nbre_rendement_Perf = 0
            nbre_rendement_Theo = 0
            ReDim rPerf(1 To observPerf - 1)
            ReDim rTheo(1 To observPerf - 1)
            For j = 1 To observPerf - 1
                If rgPerf.Cells(j, i).Value > 0 Then 'Si <0, alors mois inutilisable car on était inférieur à 0 (possible si VAD)
                    nbre_rendement_Perf = nbre_rendement_Perf + 1
                    rPerf(nbre_rendement_Perf) = rgPerf.Cells(j + 1, i).Value / rgPerf.Cells(j, i).Value - 1
                End If
                If rgTheo.Cells(j, i).Value > 0 Then 'Si <0, alors mois inutilisable car on était inférieur à 0 (possible si VAD)
                    nbre_rendement_Theo = nbre_rendement_Theo + 1
                    rTheo(nbre_rendement_Theo) = rgTheo.Cells(j + 1, i).Value / rgTheo.Cells(j, i).Value - 1
                End If
            Next j
            
            'On redimensionne le vecteur rendement pour éviter donc que certain soit vide dans le cas de la VAD ce qui biaiserait les volatilités
            ReDim Preserve rPerf(1 To nbre_rendement_Perf)
            ReDim Preserve rTheo(1 To nbre_rendement_Theo)
            
            'Le rendement annualisé
            If rgPerf.Cells(rgPerf.Rows.Count, i).Value / rgPerf.Cells(1, i).Value > 0 Then
                wsPerf.Cells(6, colonne + i).Value = (rgPerf.Cells(rgPerf.Rows.Count, i).Value / rgPerf.Cells(1, i).Value) ^ (12 / (observPerf - 1)) - 1
            Else
                wsPerf.Cells(6, colonne + i).Value = -1  'On a -100% car portefeuille ruiné négatif (on doit de l'argent)
            End If
            If rgTheo.Cells(rgTheo.Rows.Count, i).Value / rgTheo.Cells(1, i).Value > 0 Then
                wsTheo.Cells(6, colonne + i).Value = (rgTheo.Cells(rgTheo.Rows.Count, i).Value / rgTheo.Cells(1, i).Value) ^ (12 / (observPerf - 1)) - 1
            Else
                wsTheo.Cells(6, colonne + i).Value = -1  'On a -100% car portefeuille ruiné négatif (on doit de l'argent)
            End If
            
            'La volatilité annualisée
            wsPerf.Cells(7, colonne + i).Value = WorksheetFunction.StDev(rPerf) * Sqr(12)
            wsTheo.Cells(7, colonne + i).Value = WorksheetFunction.StDev(rTheo) * Sqr(12)
            
            'Le ratio de Sharpe (avec taux sans risque déjà annualisé)
            wsPerf.Cells(8, colonne + i).Value = (wsPerf.Cells(6, colonne + i).Value - wsOpt.Range("tx_sans_risque").Value) / wsPerf.Cells(7, colonne + i).Value
            wsTheo.Cells(8, colonne + i).Value = (wsTheo.Cells(6, colonne + i).Value - wsOpt.Range("tx_sans_risque").Value) / wsTheo.Cells(7, colonne + i).Value
            
            'L'équivalent certain avec le niveau d'aversion mis par l'utilisateur dans la feuille optimisation
            wsPerf.Cells(9, colonne + i).Value = wsPerf.Cells(6, colonne + i).Value - ((aversion_utilisateur / 2) * (wsPerf.Cells(7, colonne + i).Value ^ 2))
            wsTheo.Cells(9, colonne + i).Value = wsTheo.Cells(6, colonne + i).Value - ((aversion_utilisateur / 2) * (wsTheo.Cells(7, colonne + i).Value ^ 2))
            
            'Le maximum drawdown
            wsPerf.Cells(10, colonne + i).Value = MaxDrawdown(rgPerf.Columns(i))
            wsTheo.Cells(10, colonne + i).Value = MaxDrawdown(rgTheo.Columns(i))
            
            'Le ratio de Calmar (Rendement annualisé/MDD)
            If wsPerf.Cells(10, colonne + i).Value <> 0 Then
                wsPerf.Cells(11, colonne + i).Value = wsPerf.Cells(6, colonne + i).Value / wsPerf.Cells(10, colonne + i).Value
            Else
                wsPerf.Cells(11, colonne + i).Value = "N/A"
            End If
            If wsTheo.Cells(10, colonne + i).Value <> 0 Then
                wsTheo.Cells(11, colonne + i).Value = wsTheo.Cells(6, colonne + i).Value / wsTheo.Cells(10, colonne + i).Value
            Else
                wsTheo.Cells(11, colonne + i).Value = "N/A"
            End If
            
            'Le Kurtosis
            wsPerf.Cells(12, colonne + i).Value = WorksheetFunction.Kurt(rPerf)
            wsTheo.Cells(12, colonne + i).Value = WorksheetFunction.Kurt(rTheo)
            
            'La Value at Risk 5% mensuelle Normale
            wsPerf.Cells(13, colonne + i).Value = WorksheetFunction.NormInv(0.05, WorksheetFunction.Average(rPerf), WorksheetFunction.StDev(rPerf))
            wsTheo.Cells(13, colonne + i).Value = WorksheetFunction.NormInv(0.05, WorksheetFunction.Average(rTheo), WorksheetFunction.StDev(rTheo))
            
            'La Value at Risk 5% mensuelle Historique
            wsPerf.Cells(14, colonne + i).Value = WorksheetFunction.Percentile(rPerf, 0.05)
            wsTheo.Cells(14, colonne + i).Value = WorksheetFunction.Percentile(rTheo, 0.05)
            
            'Le HHI moyen
            If i < 5 Then
                Set rgParts = wsParts.Cells(4, q + (i - 1) * (nbre + 2) + 1).Resize(observParts, nbre)
                wsPerf.Cells(15, colonne + i).Value = HHI_moyen(rgParts, VAD)
                wsTheo.Cells(15, colonne + i).Value = HHI_moyen(rgParts, VAD)
            ElseIf i = 5 Then
                wsPerf.Cells(15, colonne + i).Value = 1 / nbre 'Équipondéré : le HHI vaut 1/nbre
                wsTheo.Cells(15, colonne + i).Value = 1 / nbre
            Else
                wsPerf.Cells(15, colonne + i).Value = 1 'On a une concentration maximale sur l'indice de marché car unique
                wsTheo.Cells(15, colonne + i).Value = 1
            End If
                
        Next i
        
        'On met en forme le tableau des equity curve
        Set rgPerf = wsPerf.Cells(6, colonne + 1).Resize(10, 6)
        With rgPerf
            .NumberFormat = "0.0%"
            .Rows(3).NumberFormat = "0.00" 'Pour le ratio de Sharpe
            .Rows(6).NumberFormat = "0.00" 'Pour le ratio de Calmar
            .Rows(7).NumberFormat = "0.00" 'Pour le Kurtosis
            .Rows(10).NumberFormat = "0.00" 'Pour le HHI moyen
        End With
        
        Set rgTheo = wsTheo.Cells(6, colonne + 1).Resize(10, 6)
        With rgTheo
            .NumberFormat = "0.0%"
            .Rows(3).NumberFormat = "0.00" 'Pour le ratio de Sharpe
            .Rows(6).NumberFormat = "0.00" 'Pour le ratio de Calmar
            .Rows(7).NumberFormat = "0.00" 'Pour le Kurtosis
            .Rows(10).NumberFormat = "0.00" 'Pour le HHI moyen
        End With
        
        
        '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
        '%%%%%%%%% Graphique des equity curves %%%%%%%%%%
        '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
        
        'On affecte rgPerf aux valeurs du portefeuille et rgX la plage des dates
        Set rgX = wsPerf.Cells(k, colonne).Resize(observPerf, 1)
        Set rgPerf = wsPerf.Cells(k, colonne + 1).Resize(observPerf, 6)

        'On ajoute un graphique
        Set ch = Charts.Add
        
        'On spécifie les propriétés du graphique
        With ch
            .ChartType = xlXYScatterSmoothNoMarkers
            .SetSourceData Source:=Union(rgX, rgPerf), PlotBy:=xlColumns
            
            ReDim nom_series(1 To 6)
            nom_series(1) = "Min Var"
            nom_series(2) = "Max EC av=1"
            nom_series(3) = "Max EC av=3"
            nom_series(4) = "Max EC av=5"
            nom_series(5) = "Equipondéré"
            nom_series(6) = wsR.Cells(1, 2).Value
            For s = 1 To 6
                .SeriesCollection(s).XValues = rgX  'On garde l'abscisse pour être sûr
                .SeriesCollection(s).Values = rgPerf.Columns(s)
                .SeriesCollection(s).Name = nom_series(s)
            Next s
            
            With .Axes(xlCategory)
                .MinimumScale = rgX.Cells(1, 1).Value
                .MaximumScale = rgX.Cells(observPerf, 1).Value
                .TickLabels.NumberFormat = "dd/mm/yyyy"
            End With
            
            .HasLegend = True
            .Legend.Position = xlLegendPositionBottom
            .HasTitle = True
            .ChartTitle.Text = ("Equity curves réelles avec : estimation = " & estimation & " | horizon = " & horizon & " | VAD = " & wsOpt.Range("VAD").Value & vbCr & _
            "Date de départ (base 100) : " & rgX.Cells(1, 1).Value & " | Date d'arrivée : " & rgX.Cells(rgX.Rows.Count, 1).Value & vbCr & _
            modele_descriptif)
            .Location Where:=xlLocationAsNewSheet, Name:="Graphique réel VAD = " & wsOpt.Range("VAD").Value
            .Move After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count)
        End With
        
        'On affecte rgTheo aux valeurs du portefeuille et rgX la plage des dates
        Set rgX = wsTheo.Cells(k, colonne).Resize(observPerf, 1)
        Set rgTheo = wsTheo.Cells(k, colonne + 1).Resize(observPerf, 6)
        
        'On ajoute un graphique
        Set ch = Charts.Add
        
        'On spécifie les propriétés du graphique
        With ch
            .ChartType = xlXYScatterSmoothNoMarkers
            .SetSourceData Source:=Union(rgX, rgTheo), PlotBy:=xlColumns
            
            ReDim nom_series(1 To 6)
            nom_series(1) = "Min Var"
            nom_series(2) = "Max EC av=1"
            nom_series(3) = "Max EC av=3"
            nom_series(4) = "Max EC av=5"
            nom_series(5) = "Equipondéré"
            nom_series(6) = wsR.Cells(1, 2).Value
            For s = 1 To 6
                .SeriesCollection(s).XValues = rgX  'On garde l'abscisse pour être sûr
                .SeriesCollection(s).Values = rgTheo.Columns(s)
                .SeriesCollection(s).Name = nom_series(s)
            Next s
            
            With .Axes(xlCategory)
                .MinimumScale = rgX.Cells(1, 1).Value
                .MaximumScale = rgX.Cells(observPerf, 1).Value
                .TickLabels.NumberFormat = "dd/mm/yyyy"
            End With
            
            .HasLegend = True
            .Legend.Position = xlLegendPositionBottom
            .HasTitle = True
            .ChartTitle.Text = ("Equity curves théoriques avec : estimation = " & estimation & " | horizon = " & horizon & " | VAD = " & wsOpt.Range("VAD").Value & vbCr & _
            "Date de départ (base 100) : " & rgX.Cells(1, 1).Value & " | Date d'arrivée : " & rgX.Cells(rgX.Rows.Count, 1).Value & vbCr & _
            modele_descriptif)
            .Location Where:=xlLocationAsNewSheet, Name:="Graphique théorique VAD = " & wsOpt.Range("VAD").Value
            .Move After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count)
        End With
        
        
        '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
        '%%%%%%%%% Décalage pour la prochaine itération avec VAD opposée %%%%%%%%%%
        '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
        
        'On se décale de 9 colonne à droite dans wsPerf
        colonne = colonne + 8
        
        'On se décale d'un certain nombre de colonne vers la droite pour wsParts
        q = wsParts.Cells(3, wsParts.Columns.Count).End(xlToLeft).Column + 3
    
    Next VAD
    
    'On supprime la feuille temporaire pour la régression linéaire
    Application.DisplayAlerts = False
    wsTmp.Delete
    Application.DisplayAlerts = True
    
    '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
    '%%%%%%%%% Mise en forme de wsReg %%%%%%%%%%
    '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
    
    'On met en forme en dehors de la boucle VAD car la régression ne dépend pas de la VAD _
    On détermine le nombre de valeur dans la feuille wsReg (c'est la même que observParts mais pour bien scinder les deux on définit une autre variables)
    observReg = wsReg.Cells(wsReg.Rows.Count, 1).End(xlUp).Row - z_memoire + 1
    
    'On fait une mise en forme pour chaque titre, et calcule la moyenne de chaque colonne de chaque titre
    For s = 1 To nbre
        Set rgReg = wsReg.Cells(z_memoire, 2 + (s - 1) * 9).Resize(observReg, 7)
        rgReg.NumberFormat = "0.00"
        
        'On détermine la moyenne de chaque statistique qu'on place 2 lignes en dessous
        With rgReg.Cells(rgReg.Rows.Count + 2, 1).Offset(0, -1)
            .Value = rgReg.Cells(-1, 0).Value
            .Font.Bold = True
            .Font.Color = vbRed
        End With
        
        'On détermine la moyenne de chaque statistique qu'on place 2 lignes en dessous
        With rgReg.Cells(rgReg.Rows.Count + 3, 1).Offset(0, -1)
            .Value = "Moyenne"
            .Font.Bold = True
        End With
        
        For j = 1 To rgReg.Columns.Count
            With rgReg.Cells(rgReg.Rows.Count + 3, j)
                .Value = WorksheetFunction.Average(rgReg.Columns(j))
                .NumberFormat = "0.00"
                .Font.Bold = True
            End With
        Next j
        
        'On détermine l'écart-type de chaque statistique qu'on place 3 lignes en dessous
        With rgReg.Cells(rgReg.Rows.Count + 4, 1).Offset(0, -1)
            .Value = "Ecart-type"
            .Font.Bold = True
        End With
        
        For j = 1 To rgReg.Columns.Count
            With rgReg.Cells(rgReg.Rows.Count + 4, j)
                .Value = WorksheetFunction.StDev_S(rgReg.Columns(j))
                .NumberFormat = "0.00"
                .Font.Bold = True
            End With
        Next j
        
        'On détermine la différence entre Abs(Moyenne)/2 et ecart-type pour la stabilité du coefficient (positif/négatif)
        With rgReg.Cells(rgReg.Rows.Count + 5, 1).Offset(0, -1)
            .Value = "Abs(M)/2-StDev"
            .Font.Bold = True
        End With
        
        For j = 1 To rgReg.Columns.Count
            With rgReg.Cells(rgReg.Rows.Count + 5, j)
                If j Mod 2 = 1 And j < rgReg.Columns.Count Then 'Mais pas pour les t de student et R2 car aucun sens
                    .Value = Abs(rgReg.Cells(rgReg.Rows.Count + 3, j).Value) / 2 - rgReg.Cells(rgReg.Rows.Count + 4, j).Value
                End If
                .NumberFormat = "0.00"
                .Font.Bold = True
            End With
        Next j
        
        
        'On met en forme les potentiels t de Student en valeur absolue non significatif en fond rouge (toutes les deux colonnes de rgReg)
        For j = 2 To rgReg.Columns.Count - 1 Step 2
            For Each cel In rgReg.Columns(j).Cells
                If cel.Value < 1.96 Then
                    cel.Interior.Color = vbRed
                Else
                    cel.Interior.Color = vbGreen
                End If
            Next cel
            
            'Même chose pour la ligne "Moyenne"
            If rgReg.Cells(rgReg.Rows.Count + 3, j).Value < 1.96 Then
                rgReg.Cells(rgReg.Rows.Count + 3, j).Interior.Color = vbRed
            Else
                rgReg.Cells(rgReg.Rows.Count + 3, j).Interior.Color = vbGreen
            End If
            
            'On vérifie si le signe de "Abs(M)/2-StDev" est négatif, soit signe coefficient instable
            If rgReg.Cells(rgReg.Rows.Count + 5, j - 1).Value < 0 Then
                rgReg.Cells(rgReg.Rows.Count + 5, j - 1).Interior.Color = vbRed
            Else
                rgReg.Cells(rgReg.Rows.Count + 5, j - 1).Interior.Color = vbGreen
            End If
    
        Next j
    Next s
    
    'On vient faire le tableau récapitulatif, la moyenne de chaque indicateur globale tout secteur et tout horizon inclu
    With wsReg.Cells(2, 1)
        .Value = UCase(wsOpt.Range("univers").Value)
        .Font.Bold = True
        .Interior.Color = RGB(255, 192, 0)
    End With
    
    With wsReg.Cells(2, 2).Resize(1, rgReg.Columns.Count)
        .Value = Array("alpha", "t_alpha", "beta", "t_beta", "gamma", "t_gamma", "R2")
        .Font.Bold = True
        .Offset(1, 0).Resize(3, 7).NumberFormat = "0.00"
    End With
    
    With wsReg.Cells(3, 1).Resize(3, 1)
        .Value = WorksheetFunction.Transpose(Array("Moyenne", "Ecart-type", "Abs(M)/2-StDev"))
        .Font.Bold = True
        .Interior.Color = vbCyan
    End With
    
    'On boucle sur les statistiques
    For j = 1 To rgReg.Columns.Count
    
        'On boucle sur les secteurs
        For s = 1 To nbre
            'On ajoute la cellule moyenne de chaque secteur de l'indicateur j
            wsReg.Cells(3, j + 1).Value = wsReg.Cells(3, j + 1).Value + wsReg.Cells(z_memoire + observReg - 1 + 3, j + 1 + (s - 1) * 9).Value
            
            'On ajoute la cellule la variance de chaque secteur de l'indicateur j
            wsReg.Cells(4, j + 1).Value = wsReg.Cells(4, j + 1).Value + (wsReg.Cells(z_memoire + observReg - 1 + 4, j + 1 + (s - 1) * 9).Value) ^ 2
        Next s
        
        'On fait la moyenne
        wsReg.Cells(3, j + 1).Value = wsReg.Cells(3, j + 1).Value / nbre
        
        'On passe en écart-type
        wsReg.Cells(4, j + 1).Value = Sqr(wsReg.Cells(4, j + 1).Value / nbre)
        
        'On détermine "Abs(M)/2-StDev" pour la stabilité du coefficient (positif/négatif) mais pas pour les t de student et R2 car aucun sens
        If j Mod 2 = 1 And j < rgReg.Columns.Count Then
            wsReg.Cells(5, j + 1).Value = Abs(wsReg.Cells(3, j + 1).Value) / 2 - wsReg.Cells(4, j + 1).Value
        End If
        
        'On vérifie le signe du t de Student et le met en rouge si inférieur à 1.96
        If j Mod 2 = 0 Then
            If wsReg.Cells(3, j + 1).Value < 1.96 Then
                wsReg.Cells(3, j + 1).Interior.Color = vbRed
            Else
                wsReg.Cells(3, j + 1).Interior.Color = vbGreen
            End If
        End If
        
        'On vérifie si le signe de "Abs(M)/2-StDev" est négatif, soit coefficient instable
        If j Mod 2 = 1 And j < rgReg.Columns.Count Then
            If wsReg.Cells(5, j + 1).Value < 0 Then
                wsReg.Cells(5, j + 1).Interior.Color = vbRed
            Else
                wsReg.Cells(5, j + 1).Interior.Color = vbGreen
            End If
            If wsReg.Cells(5, j + 1).Value < 0 Then
                wsReg.Cells(5, j + 1).Interior.Color = vbRed
            Else
                wsReg.Cells(5, j + 1).Interior.Color = vbGreen
            End If
        End If
    Next j
    
    'On met en forme les feuilles wsPerf/wsTheo/wsParts/wsReg rapidement
    For Each ws In Array(wsPerf, wsTheo, wsParts, wsReg)
        ws.Cells.HorizontalAlignment = xlCenter
        ws.Columns.AutoFit
    Next ws
    
    'On active la feuille performances réelle pour être dessus à la fin
    wsPerf.Activate
    
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
End Sub



Sub maj()
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
End Sub
