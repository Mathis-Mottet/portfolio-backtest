Attribute VB_Name = "c_Init_optimisation"
Option Explicit

Sub Init_Opti()
    
    Dim wb As Workbook              'Ce workbook
    Dim wsTot As Worksheet          'Feuille tot_ret
    Dim wsR As Worksheet            'Feuille rendements
    Dim wsOpt As Worksheet          'Feuille optimisation
    
    Dim nbre As Integer                 'nombre de séries (titres)
    Dim observ As Integer               'nombre de périodes (rendements)
    Dim i As Integer, j As Integer      'Compteurs
    Dim X() As Variant, Y() As Variant
    
    'Les feuilles
    Set wb = ThisWorkbook
    Set wsTot = wb.Worksheets("tot_ret")
    Set wsR = wb.Worksheets("rendements")
    Set wsOpt = wb.Worksheets("optimisation")
    
    'On calcule le nombre de titres sans l'indice du marché (en colonne B)
    nbre = wsR.Cells(1, wsR.Columns.Count).End(xlToLeft).Column - 2
    
    'On calcule le nombre d'observations
    observ = wsR.Cells(wsR.Rows.Count, 1).End(xlUp).Row - 2
    
    'On efface les données à partir de la ligne 20 sur la feuille wsOPt
    wsOpt.Cells(20, 1).Resize(wsOpt.Rows.Count - 19, wsOpt.Columns.Count).Clear
    
    'On reporte les noms des titres sur la feuille "optimisation" à partir de la ligne 21 colonne A, _
    sur la  ligne 20 à partir de la 4e colonne
    wsOpt.Cells(20, 4).Resize(1, nbre).Value = wsR.Cells(1, 3).Resize(1, nbre).Value
    wsOpt.Cells(21, 1).Resize(nbre, 1).Value = WorksheetFunction.Transpose(wsOpt.Cells(20, 4).Resize(1, nbre))
    wsOpt.Cells(20, 1).Resize(1, 3).Value = Array("titres", "parts", "Er")
    
    'On définit les noms des plages (parts, Er, volat, cov)
    With wsOpt.Cells(21, 2).Resize(nbre, 1)
        .Name = "parts"
        .Offset(0, 1).Name = "Er"
        .Offset(0, 2).Resize(nbre, nbre).Name = "cov"
    End With
    
    'On ajuste la largeur de la colonne A à son contenu
    wsOpt.Columns(1).AutoFit
    
    'On renvoie à la ligne automatique des noms des titres ligne 20 (ligne 0 de la plage "cov")
    wsOpt.Range("cov").Rows(0).WrapText = True
    
    'On met en gras des intitulés (hors noms des titres)
    wsOpt.Cells(20, 1).Resize(1, 3).Font.Bold = True
    
    'On centre les intitulés ligne 20 et du contenu  numérique
    wsOpt.Rows(20).HorizontalAlignment = xlCenter
    wsOpt.Cells(21, 2).Resize(nbre, 2 + nbre).HorizontalAlignment = xlCenter
    
    
    '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
    '% Calcul et report des rendements moyens, des covariances %
    '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
    
    'On boucle sur les titres
    For i = 1 To nbre
    
        'On recupère la série du titre
        X = wsR.Cells(3, 2 + i).Resize(observ, 1).Value
        
        'On calcule le rendement moyen et le met sur la plage "Er" (à la i-eme ligne)
        wsOpt.Range("Er").Cells(i, 1).Value = WorksheetFunction.Average(X)
        
        'On calcule les covariances mais en échantillon donc N-1
        For j = 1 To i
            Y = wsR.Cells(3, 2 + j).Resize(observ, 1).Value
            wsOpt.Range("cov").Cells(i, j).Value = WorksheetFunction.Covariance_S(X, Y)
            wsOpt.Range("cov").Cells(j, i).Value = wsOpt.Range("cov").Cells(i, j).Value
        Next j
    Next i
    
    'On initialise les parts aux valeurs equipondérés
    wsOpt.Range("parts").Value = 1 / nbre
    
    'On met en forme les plages "parts" (en % avec 1 décimale), des Rendements (en % avec 1 décimale), des covariance (en réel avec 4 décimales)
    wsOpt.Range("parts").NumberFormat = "0.0%"
    wsOpt.Range("Er").NumberFormat = "0.0%"
    wsOpt.Range("cov").NumberFormat = "0.0000"
    
    '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
    '% Mise en place des formules %
    '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
    
    'On met en place des formules des cellules
    With wsOpt
        .Range("port_inv").FormulaR1C1 = "=SUM(parts)"
        .Range("port_Er").FormulaR1C1 = "=SUMPRODUCT(parts,Er)*12"
        .Range("port_variance").FormulaArray = "=12*MMult(Transpose(parts),MMult(cov,parts))"
        .Range("port_volatilite").FormulaR1C1 = "=Sqrt(port_variance)"
        .Range("port_VAR").FormulaR1C1 = "=NormInv(0.05,port_Er,port_volatilite)"
        .Range("port_concentration").FormulaR1C1 = "=SumSq(parts)"
        .Range("port_EC").FormulaR1C1 = "=port_Er-aversion/2*port_variance"
        .Range("port_Sharpe").FormulaR1C1 = "=(port_Er-tx_sans_risque)/port_volatilite"
    End With
End Sub

Sub procMinVar()

' procédure mettant en place et lançant le solver pour déterminer le portefeuille de variance minimale

Dim wsOpt As Worksheet

'affectation de wsM à la feuille du modèle
Set wsOpt = ThisWorkbook.Worksheets("optimisation")

'activation de la feuille "optimisation" de ce fichier
wsOpt.Activate

'réinitialisation du solver
SolverReset

'1er modèle
SolverOk SetCell:="port_volatilite", MaxMinVal:=2, ByChange:="parts"

'ajout de la contrainte budgétaire
SolverAdd CellRef:="port_inv", Relation:=2, FormulaText:=1

'ajout de la contrainte sur la VAD en fonction du choix fait dans la cellule "VAD" (If ... Then)
If wsOpt.Range("VAD").Value = False Then
    SolverOptions AssumeNonNeg:=True
Else
    SolverOptions AssumeNonNeg:=False
End If

End Sub

Sub procMaxEC()

' procédure mettant en place et lançant le solver pour déterminer le portefeuille maximisant l'équivalent certain

Dim wsOpt As Worksheet

'affectation de wsM à la feuille du modèle
Set wsOpt = ThisWorkbook.Worksheets("optimisation")

'activation de la feuille "optimisation" de ce fichier
wsOpt.Activate

'réinitialisation du solver
SolverReset

'1er modèle
SolverOk SetCell:="port_EC", MaxMinVal:=1, ByChange:="parts"

'ajout de la contrainte budgétaire
SolverAdd CellRef:="port_inv", Relation:=2, FormulaText:=1

'ajout de la contrainte sur la VAD en fonction du choix fait dans la cellule "VAD" (If ... Then)
If wsOpt.Range("VAD").Value = False Then
    SolverOptions AssumeNonNeg:=True
Else
    SolverOptions AssumeNonNeg:=False
End If

End Sub
