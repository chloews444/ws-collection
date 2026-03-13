Option Explicit

' ====================================================================
'   NOTE IMPORTANTE DE COMPATIBILITÉ (PC / Mac)
' ====================================================================
'   1. CHEMINS DE FICHIERS : Utilisez Application.PathSeparator
'   2. LOGIQUE DE TRI : Compile conditionnelle (#If Mac ...)
' ====================================================================

' ====================================================================
' SECTION 1: DÉCLARATIONS GLOBALES
' ====================================================================
Dim currentRow As Long
Dim totalRows As Long
Dim ws As Worksheet
Dim isEditMode As Boolean

' --- DIVERS ---
Private m_ThemeButtons As Collection
Private m_ThemeCount As Long
Private m_labelActiveColor As Long, m_labelInactiveColor As Long
Private m_bgColorMain As Long, m_bgColorFigurine As Long, m_bgColorOptions As Long
Private m_btnWidth As Long, m_btnHeight As Long
Private m_lblFontSize As Long, m_lblHeight As Long
Private m_paddingX As Long, m_paddingY As Long
Private m_defaultImgPath As String
Private themeEditRow As Long, m_isEditorUpdating As Boolean
Private m_requiredColor As Long, m_normalColor As Long
Private m_colorPalette As Object
Private m_confirmAction As String, m_confirmData As String
Private m_isSearchLoading As Boolean

' --- STYLES ---
Private m_optTitleSize As Long, m_optTitleColor As Long, m_optTitleBold As Boolean
Private m_optLabelSize As Long, m_optLabelColor As Long, m_optLabelBold As Boolean
Private m_optBtnSize As Long, m_optBtnBold As Boolean
Private m_optBtnSmallSize As Long, m_optBtnSmallBold As Boolean
Private m_optBtnFG As Long
Private m_statTotalFigurines As Long, m_statThemeCounts As Object, m_statStatutCounts As Object

' --- IMAGES & LAYOUTS ---
Private m_figImgDebout_W As Long, m_figImgCoucher_W As Long, m_figImgCarre_W As Long
Private m_figImgHauteurBloc As Long
' AJOUT DE m_figImgOffsetX ICI :
Private m_figImgStartLeft As Long, m_figImgStartTop As Long, m_figImgPadding As Long, m_figImgOffsetX As Long
Private m_figImgDefautLayout As String, m_figImgTransparent As Boolean
' --- AJOUTS PHASE 2 (Billets & Star) ---
Private m_figImgPano_W As Long      ' Largeur pour les billets
Private m_StarImageIndex As Integer ' Mémorise quelle image est la favorite (0 à 5)

' --- GESTION STRICTE LOGO ---
Private m_logoSquareSize As Long ' Taille fixe pour le Carré
Private m_logoRectW As Long      ' Largeur Max pour le Rectangle
Private m_logoRectH As Long      ' Hauteur Max pour le Rectangle

' --- BOUTONS DYNAMIQUES ---
Private m_LayoutButtons As Collection       ' Pour les Layouts
Private m_layoutButtonsBuilt As Boolean
Private m_currentLayoutName As String
Private m_LanguageButtons As Collection     ' <-- POUR LES DRAPEAUX

' --- LABELS ---
Private m_dataLblSize As Long, m_dataLblBold As Boolean, m_dataLblTransparent As Boolean
' ====================================================================
' SECTION 2: FONCTIONS D'ACCÈS AUX PARAMÈTRES ET UTILITAIRES
' ====================================================================

Private Sub MasquerFenetresTemporaires()
    On Error Resume Next
    If ControlExists("lblNumeroMessage") Then Me.lblNumeroMessage.Visible = False
    If ControlExists("lblResultats") Then Me.lblResultats.Visible = False
    If ControlExists("lstFigurines") Then Me.lstFigurines.Visible = False
    If ControlExists("lstResultats") Then Me.lstResultats.Visible = False
    On Error GoTo 0
End Sub

Private Sub HideAllPopups()
    On Error Resume Next
    If ControlExists("frmNouvelleFigurine") Then Me.frmNouvelleFigurine.Visible = False
    If ControlExists("frmOptions") Then Me.frmOptions.Visible = False
    If ControlExists("frmConfirmation") Then Me.frmConfirmation.Visible = False
    On Error GoTo 0
End Sub

Private Function ControlExists(ctrlName As String) As Boolean
    On Error Resume Next
    ControlExists = Not Me.Controls(ctrlName) Is Nothing
    On Error GoTo 0
End Function

' ### MODIFIÉ : Utilise Application.PathSeparator ###
Private Function GetThemePath(ByVal ThemeName As String, ByVal pathType As String) As String
    Dim wsParam As Worksheet, lastRow As Long, i As Long
    Dim col As Long
    GetThemePath = ""
    
    On Error Resume Next
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    If wsParam Is Nothing Then Exit Function
    On Error GoTo 0
    
    ' --- 1. Chercher dans les Thèmes (Col A/B/C) ---
    If UCase(pathType) = "OFF" Then col = 2 Else col = 3
    lastRow = wsParam.Cells(wsParam.Rows.count, "A").End(xlUp).Row
    For i = 2 To lastRow
        If LCase(Trim(wsParam.Cells(i, "A").Value)) = LCase(Trim(ThemeName)) Then
            GetThemePath = Trim(wsParam.Cells(i, col).Value)
            ' Remplace les DEUX types de séparateurs par le bon
            GetThemePath = Replace(GetThemePath, "/", Application.PathSeparator)
            GetThemePath = Replace(GetThemePath, "\", Application.PathSeparator)
            Exit Function
        End If
    Next i
    
    ' --- 2. Si non trouvé, chercher dans les Boutons Spéciaux (Col M/N/O) ---
    If UCase(pathType) = "OFF" Then col = 14 Else col = 15
    lastRow = wsParam.Cells(wsParam.Rows.count, "M").End(xlUp).Row
    For i = 2 To lastRow
        If LCase(Trim(wsParam.Cells(i, "M").Value)) = LCase(Trim(ThemeName)) Then
            GetThemePath = Trim(wsParam.Cells(i, col).Value)
            ' Remplace les DEUX types de séparateurs par le bon
            GetThemePath = Replace(GetThemePath, "/", Application.PathSeparator)
            GetThemePath = Replace(GetThemePath, "\", Application.PathSeparator)
            Exit Function
        End If
    Next i
End Function

' ====================================================================
' FONCTION DE CHARGEMENT SÉCURISÉ (Gère Absolu, Relatif & Défaut)
' ====================================================================
Private Function LoadImageWithFallback(ByVal imagePath As String) As StdPicture
    Dim fullPath As String
    Dim fullDefaultPath As String
    Dim basePath As String
    
    Set LoadImageWithFallback = Nothing
    basePath = ThisWorkbook.path & Application.PathSeparator
    
    ' 1. Si la cellule est vide, on passe direct au défaut
    If Trim(imagePath) = "" Then GoTo LoadDefault
    
    ' 2. Nettoyage des slashs (pour être sûr que Windows/Mac comprenne)
    imagePath = Replace(imagePath, "/", Application.PathSeparator)
    imagePath = Replace(imagePath, "\", Application.PathSeparator)
    
    ' 3. DÉTECTION INTELLIGENTE : Chemin Absolu ou Relatif ?
    ' Si le chemin contient ":" (ex: "C:\..." ou "D:\...") ou commence par "\\" (Serveur)
    ' Alors c'est un chemin complet, on ne touche à rien.
    If InStr(imagePath, ":") > 0 Or Left(imagePath, 2) = "\\" Then
        fullPath = imagePath
    Else
        ' Sinon, c'est un chemin relatif, on ajoute le dossier du fichier Excel devant
        fullPath = basePath & imagePath
    End If
    
    ' 4. Tentative de chargement de TON image
    If Dir(fullPath) <> "" Then
        On Error Resume Next
        Set LoadImageWithFallback = LoadPicture(fullPath)
        On Error GoTo 0
    End If
    
    ' Si l'image est chargée, on s'arrête là (Succès !)
    If Not LoadImageWithFallback Is Nothing Then Exit Function

LoadDefault:
    ' 5. Si on arrive ici, c'est que ton image n'a pas été trouvée.
    ' On charge l'image par défaut (définie dans les paramètres).
    fullDefaultPath = basePath & m_defaultImgPath
    
    If m_defaultImgPath <> "" Then
        If Dir(fullDefaultPath) <> "" Then
            On Error Resume Next
            Set LoadImageWithFallback = LoadPicture(fullDefaultPath)
            On Error GoTo 0
        End If
    End If
End Function


' *** FONCTION UNIVERSELLE (CORRIGÉE) ***
Private Function GetSetting(ByVal key As String, ByVal colLetter As String) As String
    Dim wsParam As Worksheet
    Dim lastRow As Long
    Dim i As Long
    
    GetSetting = "" ' Par défaut
    
    On Error Resume Next
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    If wsParam Is Nothing Then Exit Function
    On Error GoTo 0
    
    lastRow = wsParam.Cells(wsParam.Rows.count, "G").End(xlUp).Row
    
    For i = 1 To lastRow
        If UCase(Trim(wsParam.Cells(i, "G").Value)) = UCase(Trim(key)) Then
            GetSetting = Trim(wsParam.Cells(i, colLetter).Value)
            Exit Function
        End If
    Next i
End Function

' *** MIS À JOUR (pour utiliser GetSetting) ***
Private Sub GetColorFromSetting(ByVal key As String, ByRef outColor As Long, ByVal colLetter As String)
    Dim hexRGB As String
    
    hexRGB = GetSetting(key, colLetter) ' Lit la Col I, J, etc.
    
    If hexRGB = "" Then
        Exit Sub
    End If
    
    hexRGB = Replace(hexRGB, "#", "")
    If Len(hexRGB) = 6 Then
        On Error Resume Next
        outColor = CLng("&H" & Mid(hexRGB, 5, 2) & Mid(hexRGB, 3, 2) & Left(hexRGB, 2))
        On Error GoTo 0
    End If
End Sub

' Accepte un "defaultBackColor" optionnel pour les messages de frmOptions
Private Sub GetMessageColor(ByVal key As String, ByRef outTextColor As Long, ByRef outBackColor As Long, Optional ByVal defaultBackColor As Long = -1)
    Dim wsParam As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim hexRGB As String
    
    ' --- Définit les couleurs par défaut ---
    outTextColor = RGB(0, 0, 0)     ' Texte noir
    
    ' Utilise le fond par défaut fourni, ou m_bgColorMain sinon
    If defaultBackColor = -1 Then
        outBackColor = m_bgColorMain
    Else
        outBackColor = defaultBackColor
    End If
    
    On Error Resume Next
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    If wsParam Is Nothing Then Exit Sub
    On Error GoTo 0
    
    ' Cherche la clé en Colonne G
    lastRow = wsParam.Cells(wsParam.Rows.count, "G").End(xlUp).Row
    
    For i = 1 To lastRow
        If UCase(Trim(wsParam.Cells(i, "G").Value)) = UCase(Trim(key)) Then
            
            ' 1. Récupérer la couleur du texte (Col I)
            hexRGB = Trim(wsParam.Cells(i, "I").Value)
            If hexRGB <> "" Then
                hexRGB = Replace(hexRGB, "#", "")
                If Len(hexRGB) = 6 Then
                    On Error Resume Next
                    outTextColor = CLng("&H" & Mid(hexRGB, 5, 2) & Mid(hexRGB, 3, 2) & Left(hexRGB, 2))
                    On Error GoTo 0
                End If
            End If
            
            ' 2. Récupérer la couleur de fond (Col J)
            hexRGB = Trim(wsParam.Cells(i, "J").Value)
            If hexRGB <> "" Then
                hexRGB = Replace(hexRGB, "#", "")
                If Len(hexRGB) = 6 Then
                    On Error Resume Next
                    outBackColor = CLng("&H" & Mid(hexRGB, 5, 2) & Mid(hexRGB, 3, 2) & Left(hexRGB, 2))
                    On Error GoTo 0
                End If
            End If
            
            Exit Sub ' Clé trouvée
        End If
    Next i
End Sub

Private Sub GetStatutColor(Statut As String, ByRef TextColor As Long, ByRef backColor As Long)
    Dim wsParam As Worksheet, lastRow As Long, i As Long, hexRGB As String, statutRecherche As String
    If Trim(Statut) = "" Then statutRecherche = "Non défini" Else statutRecherche = Statut
    TextColor = RGB(0, 0, 0)
    backColor = Me.backColor
    On Error Resume Next
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    If wsParam Is Nothing Then Exit Sub
    On Error GoTo 0
    lastRow = wsParam.Cells(wsParam.Rows.count, "D").End(xlUp).Row
    For i = 2 To lastRow
        If LCase(Trim(wsParam.Cells(i, "D").Value)) = LCase(Trim(statutRecherche)) Then
            hexRGB = Trim(wsParam.Cells(i, "E").Value)
            If hexRGB <> "" Then
                hexRGB = Replace(hexRGB, "#", "")
                On Error Resume Next
                TextColor = CLng("&H" & Mid(hexRGB, 5, 2) & Mid(hexRGB, 3, 2) & Left(hexRGB, 2))
                On Error GoTo 0
            End If
            hexRGB = Trim(wsParam.Cells(i, "F").Value)
            If hexRGB <> "" Then
                hexRGB = Replace(hexRGB, "#", "")
                On Error Resume Next
                backColor = CLng("&H" & Mid(hexRGB, 5, 2) & Mid(hexRGB, 3, 2) & Left(hexRGB, 2))
                On Error GoTo 0
            End If
            Exit Sub
        End If
    Next i
End Sub

' --- NOUVELLE FONCTION (pour lire le style GRAS Col K) ---
Private Function GetBooleanSetting(ByVal key As String, ByVal defaultValue As Boolean) As Boolean
    Dim val As String
    val = GetSetting(key, "K") ' Lit la Colonne K
    
    If val = "" Then
        GetBooleanSetting = defaultValue
    ElseIf val = "1" Or LCase(val) = "vrai" Then
        GetBooleanSetting = True
    Else
        GetBooleanSetting = False
    End If
End Function

' Vérifie si un nom de bouton est un Thème (en Col A)
Private Function IsTheme(ByVal ThemeName As String) As Boolean
    Dim wsParam As Worksheet
    Dim lastRow As Long
    Dim i As Long
    
    IsTheme = False
    
    On Error Resume Next
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    If wsParam Is Nothing Then Exit Function
    On Error GoTo 0
    
    lastRow = wsParam.Cells(wsParam.Rows.count, "A").End(xlUp).Row
    For i = 2 To lastRow
        If LCase(Trim(wsParam.Cells(i, "A").Value)) = LCase(Trim(ThemeName)) Then
            IsTheme = True
            Exit Function
        End If
    Next i
End Function

' Trouve la clé (Nom) à partir de la valeur (HEX)
Private Function GetKeyFromValue(dict As Object, val As String) As String
    Dim key As Variant
    GetKeyFromValue = ""
    For Each key In dict.Keys
        If LCase(dict(key)) = LCase(val) Then
            GetKeyFromValue = key
            Exit Function
        End If
    Next key
End Function

' *** NOUVELLE FONCTION UTILITAIRE (AJOUTÉE À LA SECTION 2) ***
' Convertit un code couleur Hexadécimal (ex: "#FF00AA") en type Long (VBA)
Private Function HexToLong(ByVal hexRGB As String) As Long
    Dim s As String
    s = Replace(hexRGB, "#", "")
    
    If Len(s) = 6 Then
        On Error Resume Next
        ' VBA utilise le format BGR, donc nous inversons les composantes
        HexToLong = CLng("&H" & Mid(s, 5, 2) & Mid(s, 3, 2) & Left(s, 2))
        If Err.Number <> 0 Then
            Err.Clear
            HexToLong = RGB(255, 255, 255) ' Blanc par défaut en cas d'erreur
        End If
        On Error GoTo 0
    Else
        HexToLong = RGB(255, 255, 255) ' Blanc par défaut si format incorrect
    End If
End Function

' *** NOUVELLE FONCTION (SECTION 2) ***
' Crée une clé de tri qui gère les numéros et le texte (ex: "103 Bis")
Private Function GetSortKey(ByVal numero As String) As String
    Dim numPart As String
    Dim txtPart As String
    Dim i As Long
    Dim s As String
    
    ' 1. Nettoyer le numéro (enlever #)
    s = Trim(Replace(numero, "#", ""))
    
    ' 2. Séparer le numéro et le texte (ex: "103" et "Bis")
    For i = 1 To Len(s)
        If Not IsNumeric(Mid(s, i, 1)) Then
            ' Nous avons trouvé le premier caractère non numérique
            numPart = Trim(Left(s, i - 1))
            txtPart = Trim(Mid(s, i))
            Exit For
        End If
    Next i
    
    ' 3. Si aucun texte n'a été trouvé (c'est un numéro pur)
    If i > Len(s) Then
        numPart = s
        txtPart = ""
    End If
    
    ' 4. Créer la clé de tri
    '    Format(Val(numPart), "0000000000") transforme "103" en "0000000103"
    '    Le "0000..." permet de trier 9, 10, 11 correctement.
    GetSortKey = Format(val(numPart), "0000000000") & txtPart
End Function

' ########## NOUVELLE FONCTION (SECTION 2) ##########
' Vérifie les caractères interdits pour les noms de feuilles
Private Function ContainsInvalidChars(ByVal s As String) As Boolean
    Dim invalidChars As String
    Dim i As Long
    
    invalidChars = "[]/\?*:" ' Liste des caractères interdits
    ContainsInvalidChars = False
    
    For i = 1 To Len(invalidChars)
        If InStr(s, Mid(invalidChars, i, 1)) > 0 Then
            ContainsInvalidChars = True
            Exit Function
        End If
    Next i
End Function

' ########## NOUVELLE FONCTION DE TRI (SECTION 2) ##########
' Algorithme de tri à bulles (Bubble Sort) pour le Mac
' Il trie un tableau 2D (dataArray) en se basant sur les clés de tri (keysArray)
Private Sub BubbleSort(ByRef dataArray As Variant, ByRef keysArray As Variant)
    Dim i As Long, j As Long
    Dim tempKey As String
    Dim tempData As Variant
    Dim UBound1 As Long, UBound2 As Long
    
    UBound1 = UBound(keysArray)
    UBound2 = UBound(dataArray, 2)
    
    ' Allouer un tableau temporaire pour une ligne
    ReDim tempData(1 To UBound2)
    
    For i = 1 To UBound1 - 1
        For j = 1 To UBound1 - i
            If keysArray(j) > keysArray(j + 1) Then
                ' Échanger les clés
                tempKey = keysArray(j)
                keysArray(j) = keysArray(j + 1)
                keysArray(j + 1) = tempKey
                
                ' Échanger les lignes complètes dans dataArray
                Dim k As Long
                For k = 1 To UBound2
                    tempData(k) = dataArray(j, k)
                    dataArray(j, k) = dataArray(j + 1, k)
                    dataArray(j + 1, k) = tempData(k)
                Next k
            End If
        Next j
    Next i
End Sub

Private Sub btnContactSupport_Click()
    Call mod_Support.ContacterSupport
End Sub

Private Sub btnCopierInfos_Click()
    ' Sécurité
    If Me.lblNom.Caption = "" Then Exit Sub
    
    ' 1. Appel du module avec TOUS les critères
    ' Assure-toi que les noms (lblVersionFR, cmbTheme) correspondent bien à tes contrôles
    Call mod_Clipboard.CopierInfosFigurine( _
        Me.cmbTheme.Value, _
        Me.lblNom.Caption, _
        Me.lblNumero.Caption, _
        Me.lblOrigine.Caption, _
        Me.lblVersionFR.Caption, _
        Me.Controls("lblStatutValeur").Caption, _
        Me.txtCommentaire.Text _
    )
    
    ' 2. Effet visuel "Flash OK" (Identique à avant)
    Dim oldColor As Long, oldCaption As String
    oldColor = Me.btnCopierInfos.backColor
    oldCaption = Me.btnCopierInfos.Caption
    
    Me.btnCopierInfos.backColor = RGB(144, 238, 144)
    Me.btnCopierInfos.Caption = "OK"
    Me.Repaint
    
    Dim t As Double
    t = Timer + 0.5
    Do While Timer < t
        DoEvents
    Loop
    
    Me.btnCopierInfos.backColor = oldColor
    Me.btnCopierInfos.Caption = oldCaption
End Sub

Private Sub btnExportStatsHTML_Click()
    Dim exportPath As String
    Dim lblMsg As Object ' MSForms.Label
    
    exportPath = ThisWorkbook.path & Application.PathSeparator & "Tableau_de_Bord.html"
    
    ' Afficher le message "en cours"
    On Error Resume Next
    Set lblMsg = Me.frmStatistiques.lblStatsExportMsg
    If Not lblMsg Is Nothing Then
        lblMsg.Caption = "Export HTML en cours..."
        lblMsg.Visible = True
        Me.Repaint
    End If
    On Error GoTo 0
    
    ' Appeler le nouveau moteur de génération HTML (SECTION 19)
    If Not GenerateStatsHTMLReport(exportPath) Then
        If Not lblMsg Is Nothing Then lblMsg.Caption = "Erreur lors de l'export."
    Else
        If Not lblMsg Is Nothing Then lblMsg.Visible = False
        ' Ouvrir le fichier
        ThisWorkbook.FollowHyperlink exportPath
    End If
End Sub

Private Sub btnExportStatsPDF_Click()
    Dim htmlPath As String, pdfPath As String
    Dim lblMsg As Object ' MSForms.Label
    
    htmlPath = ThisWorkbook.path & Application.PathSeparator & "temp_stats.html"
    pdfPath = ThisWorkbook.path & Application.PathSeparator & "Tableau_de_Bord.pdf"

    ' Afficher le message "en cours"
    On Error Resume Next
    Set lblMsg = Me.frmStatistiques.lblStatsExportMsg
    If Not lblMsg Is Nothing Then
        lblMsg.Caption = "Génération PDF en cours..."
        lblMsg.Visible = True
        Me.Repaint
    End If
    On Error GoTo 0

    ' 1. Générer le HTML
    If Not GenerateStatsHTMLReport(htmlPath) Then
        If Not lblMsg Is Nothing Then lblMsg.Caption = "Erreur lors de l'export HTML."
        Exit Sub
    End If
    
    ' 2. Convertir en PDF
    If Not ConvertirHtmlEnPdf(htmlPath, pdfPath) Then
        Call ShowOptionsError("ERR_PDF_CONVERT")
        If Not lblMsg Is Nothing Then lblMsg.Caption = "Erreur conversion PDF."
    Else
        If Not lblMsg Is Nothing Then lblMsg.Visible = False
        ' Ouvrir le fichier
        ThisWorkbook.FollowHyperlink pdfPath
    End If
    
    ' 3. Nettoyer le HTML temporaire
    On Error Resume Next
    Kill htmlPath
    On Error GoTo 0
End Sub

Private Sub btnFermerStats_Click()
    ' 1. Cacher le frame des statistiques
    If ControlExists("frmStatistiques") Then
        Me.frmStatistiques.Visible = False
    End If
    
    ' 2. Réafficher la navigation principale des thèmes
    If ControlExists("Frame_ThemeContainer") Then
        Me.Frame_ThemeContainer.Visible = True
    End If
    
    ' 3. Réactiver le thème qui était sélectionné
    If cmbTheme.listIndex <> -1 Then
        Call UpdateAllButtonVisuals(cmbTheme.Value)
    Else
        Call UpdateAllButtonVisuals("")
    End If
    
    ' 4. Nettoyer l'image temporaire
    On Error Resume Next
    Me.imgChartTheme.Picture = LoadPicture() ' Vider l'image du contrôle
    Kill ThisWorkbook.path & Application.PathSeparator & "temp_chart.gif"
    On Error GoTo 0
End Sub

Private Sub btnModeAdmin_Click()
    ' Lance le mode total (Mot de passe requis)
    Call ThisWorkbook.ActiverModeSuperAdmin
End Sub

Private Sub btnModeConsultation_Click()
    ' Lance le mode lecture seule (Onglets oui, Ruban non)
    Call ThisWorkbook.ActiverModeConsultation
End Sub

Private Sub btnSauvegarder_Click()
    Dim resultat As String
    Dim msg As String
    Dim imgPath As String
    
    ' 1. On change le curseur
    Me.MousePointer = fmMousePointerHourGlass
    Me.Repaint
    
    ' 2. On lance la sauvegarde
    resultat = mod_Backup.CreerSauvegarde()
    
    ' On remet le curseur normal
    Me.MousePointer = fmMousePointerDefault
    
    ' 3. On récupère le chemin de l'image défini dans Excel (Col G / Col H)
    imgPath = GetSetting("IMG_BACKUP", "H")
    
    ' 4. Analyse du résultat
    If resultat <> "" Then
        ' SUCCÈS
        msg = "Sauvegarde de sécurité réussie !" & vbCrLf & vbCrLf & _
              "Fichier créé : " & vbCrLf & resultat
        
        ' On envoie : Le Message, L'Action Spéciale "BackupSuccess", et le Chemin de l'image
        Call ShowConfirmation(msg, "BackupSuccess", imgPath)
    Else
        ' ERREUR
        msg = "Une erreur est survenue lors de la sauvegarde." & vbCrLf & _
              "Consultez le journal pour plus de détails."
        
        Call ShowConfirmation(msg, "SimpleMessage", "")
    End If
End Sub

Private Sub btnStatistiques_Click()
    ' 1. Masquer les fenêtres temporaires (recherche)
    Call MasquerFenetresTemporaires
    ' 2. Masquer les autres popups (Ajouter, Options, Confirmation)
    Call HideAllPopups
    
    ' 3. Masquer la navigation principale des thèmes
    If ControlExists("Frame_ThemeContainer") Then
        Me.Frame_ThemeContainer.Visible = False
    End If
    
    ' 4. Appeler la nouvelle procédure qui remplit les labels
    Call RemplirStatistiques
    
    ' 5. Afficher le frame des statistiques
    If ControlExists("frmStatistiques") Then
        Me.frmStatistiques.Visible = True
        Me.frmStatistiques.ZOrder 0 ' Le mettre au premier plan
    End If
End Sub


Private Sub CommandButton1_Click()
    On Error Resume Next
    
    If Me.frmNouvelleFigurine Is Nothing Then
        MsgBox "Erreur: Le cadre 'frmNouvelleFigurine' n'existe pas."
    
    ElseIf Me.frmNouvelleFigurine.fraLayoutChooser Is Nothing Then
        MsgBox "ERREUR: 'frmNouvelleFigurine' EXISTE, mais 'fraLayoutChooser' n'a PAS été trouvé à l'intérieur." & vbCrLf & _
               "Vérifiez le nom ou refaites le Couper/Coller."
    
    Else
        MsgBox "SUCCÈS !" & vbCrLf & _
               "Le cadre 'fraLayoutChooser' a été trouvé !" & vbCrLf & _
               "Son titre est: " & Me.frmNouvelleFigurine.fraLayoutChooser.Caption
    End If
    
    On Error GoTo 0

End Sub

Private Sub btnVoirLogs_Click()
    frmLogs.Show
End Sub

Private Sub fraLayoutChooser_Click()

End Sub

Private Sub frmNouvelleFigurine_Click()

End Sub

Private Sub frmStatistiques_Click()

End Sub

Private Sub Image1_Click()

End Sub

Private Sub imgChartTheme_Click()
    ' Utilise la visionneuse interne (comme pour les figurines)
    ' au lieu d'ouvrir le fichier externe.
    Call OuvrirVisionneuse(Me.imgChartTheme)
End Sub

Private Sub Label10_Click()

End Sub

Private Sub Label2_Click()

End Sub

Private Sub Label12_Click()

End Sub

Private Sub lblTotal_Num_Click()

End Sub

Private Sub lblVersionFR_Click()
End Sub

' ====================================================================
' CONFIGURATION DES MENUS DÉROULANTS (Style Liste + Fond Blanc)
' ====================================================================
Private Sub VerrouillerMenusDeroulants()
    Dim ctrl As Control
    
    ' Liste de tous les menus déroulants à verrouiller
    Dim listeMenus As Variant
    listeMenus = Array("cmbTheme", "cmbFiltreTheme", "cmbStatut", "cmbFiltre", _
                       "cmbThemeFrame", "cmbStatutFrame", "cmbFigurine", _
                       "cmbThemeSelect", "cmbExportTheme", _
                       "cmbColorMain", "cmbColorFigurine", "cmbColorOptions")
                       
    On Error Resume Next
    Dim i As Long
    For i = LBound(listeMenus) To UBound(listeMenus)
        Set ctrl = Nothing
        ' On cherche le contrôle (soit sur le formulaire principal, soit dans les frames)
        Set ctrl = Me.Controls(listeMenus(i))
        
        ' Si non trouvé direct, on cherche dans les sous-formulaires (Frames)
        If ctrl Is Nothing Then
            If ControlExists("frmNouvelleFigurine") Then Set ctrl = Me.frmNouvelleFigurine.Controls(listeMenus(i))
        End If
        If ctrl Is Nothing Then
            If ControlExists("frmOptions") Then Set ctrl = Me.frmOptions.Controls(listeMenus(i))
        End If
        
        ' APPLICATION DU STYLE
        If Not ctrl Is Nothing Then
            With ctrl
                .style = fmStyleDropDownList    ' 2 = Liste seule (Pas d'écriture)
                .backColor = RGB(255, 255, 255) ' Force le fond BLANC
                .Locked = False                 ' On laisse Locked à False pour que la liste s'ouvre bien
            End With
        End If
    Next i
    On Error GoTo 0
End Sub
' ====================================================================
' SECTION 3: INITIALISATION DU USERFORM (VERSION STABLE & CORRIGÉE)
' ====================================================================
Private Sub btnToggleMode_Click()
    ' 1. On inverse
    mod_UI_Design.IsDarkMode = Not mod_UI_Design.IsDarkMode
    
    ' 2. On SAUVEGARDE le choix (AJ3)
    Call SaveModeState(mod_UI_Design.IsDarkMode)
    
    ' 3. On applique
    Call AppliquerCouleursGlobales
    
    Call mod_Journaling.EcrireLog("btnToggleMode", "Changement mode", "INFO")
End Sub

Private Sub UserForm_Initialize()
    Dim wsParam As Worksheet
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    
    Call mod_Journaling.EcrireLog("UserForm_Initialize", "Démarrage de l'application", "INFO")
    
    ' --- 0. Charger la palette de couleurs ---
    Call LoadColorPalette
    
    ' --- 1. Chargement des couleurs d'interface ---
    m_labelActiveColor = RGB(0, 0, 0)
    m_labelInactiveColor = RGB(0, 0, 0)
    GetColorFromSetting "UI_ACTIVE_COLOR", m_labelActiveColor, "I"
    GetColorFromSetting "UI_INACTIVE_COLOR", m_labelInactiveColor, "I"
    
    ' --- 2. Chargement des couleurs de champs ---
    m_requiredColor = RGB(255, 255, 225)
    m_normalColor = RGB(255, 255, 255)
    GetColorFromSetting "UI_REQUIRED_BG", m_requiredColor, "J"
    GetColorFromSetting "UI_NORMAL_BG", m_normalColor, "J"
    
    ' --- 3. Chargement Couleur de Fond ---
    m_bgColorMain = Me.backColor
    m_bgColorFigurine = Me.backColor
    m_bgColorOptions = Me.backColor
    GetColorFromSetting "UI_BG_MAIN", m_bgColorMain, "J"
    GetColorFromSetting "UI_BG_FIGURINE", m_bgColorFigurine, "J"
    GetColorFromSetting "UI_BG_OPTIONS", m_bgColorOptions, "J"
    
    ' --- 4. Mise en page dynamique ---
    m_btnWidth = val(GetSetting("UI_BTN_WIDTH", "L"))
    m_btnHeight = val(GetSetting("UI_BTN_HEIGHT", "L"))
    m_lblFontSize = val(GetSetting("UI_LBL_FONT_SIZE", "L"))
    m_lblHeight = val(GetSetting("UI_LBL_HEIGHT", "L"))
    m_paddingX = val(GetSetting("UI_PADDING_X", "L"))
    m_paddingY = val(GetSetting("UI_PADDING_Y", "L"))

    ' --- 4c. Styles Labels ---
    m_dataLblSize = val(GetSetting("DATA_LBL_FSIZE", "L"))
    m_dataLblBold = GetBooleanSetting("DATA_LBL_BOLD", False)
    m_dataLblTransparent = (GetSetting("DATA_LBL_TRANSPARENT", "H") = "1")
    
    ' --- 4d. Tailles Images & Layout ---
    m_figImgDebout_W = val(GetSetting("FIG_IMG_DEBOUT_W", "L"))
    m_figImgCoucher_W = val(GetSetting("FIG_IMG_COUCHER_W", "L"))
    m_figImgCarre_W = val(GetSetting("FIG_IMG_CARRE_W", "L"))
    m_figImgHauteurBloc = val(GetSetting("FIG_IMG_HAUTEUR_BLOC", "L"))
    m_figImgStartLeft = val(GetSetting("FIG_IMG_START_LEFT", "L"))
    m_figImgStartTop = val(GetSetting("FIG_IMG_START_TOP", "L"))
    m_figImgPadding = val(GetSetting("FIG_IMG_PADDING", "L"))
    m_figImgOffsetX = val(GetSetting("FIG_IMG_OFFSET_X", "L"))
    m_figImgDefautLayout = GetSetting("FIG_IMG_DEFAUT_LAYOUT", "H")
    m_figImgPano_W = 300 ' Largeur d'un billet (en pixels)
    m_figImgTransparent = (GetSetting("FIG_IMG_BG_TRANSPARENT", "H") = "1")

    ' === GESTION LOGO (CARRÉ vs RECTANGLE) ===
    m_logoSquareSize = val(GetSetting("UI_LOGO_SQUARE", "L"))
    m_logoRectW = val(GetSetting("UI_LOGO_RECT_W", "L"))
    m_logoRectH = val(GetSetting("UI_LOGO_RECT_H", "L"))
    
    ' Sécurités par défaut si Excel vide
    If m_logoSquareSize <= 0 Then m_logoSquareSize = 140
    If m_logoRectW <= 0 Then m_logoRectW = 240
    If m_logoRectH <= 0 Then m_logoRectH = 100
    
    ' Initialisation visuelle (La taille réelle se fait dans LoadFigurine)
    If ControlExists("imgLogo") Then
        Me.imgLogo.PictureSizeMode = fmPictureSizeModeZoom
    End If
    
    ' Valeurs par défaut sécurité Figurines
    If m_figImgDebout_W <= 0 Then m_figImgDebout_W = 100
    If m_figImgCoucher_W <= 0 Then m_figImgCoucher_W = 140
    If m_figImgCarre_W <= 0 Then m_figImgCarre_W = 120
    If m_figImgHauteurBloc <= 0 Then m_figImgHauteurBloc = 140
    If m_figImgStartLeft <= 0 Then m_figImgStartLeft = 150
    If m_figImgStartTop <= 0 Then m_figImgStartTop = 200
    If m_figImgPadding <= 0 Then m_figImgPadding = 10
    If m_figImgDefautLayout = "" Then m_figImgDefautLayout = "LAYOUT_5_DEBOUT"
    
    ' --- 5. Image défaut ---
    m_defaultImgPath = GetSetting("UI_IMG_DEFAULT", "H")
    m_defaultImgPath = Replace(m_defaultImgPath, "/", Application.PathSeparator)
    m_defaultImgPath = Replace(m_defaultImgPath, "\", Application.PathSeparator)
    
    ' --- 6. Styles Options ---
    m_optTitleSize = val(GetSetting("OPT_TITLE_FSIZE", "L"))
    GetColorFromSetting "OPT_TITLE_FCOLOR", m_optTitleColor, "I"
    m_optTitleBold = GetBooleanSetting("OPT_TITLE_BOLD", True)
    m_optLabelSize = val(GetSetting("OPT_LABEL_FSIZE", "L"))
    GetColorFromSetting "OPT_LABEL_FCOLOR", m_optLabelColor, "I"
    m_optLabelBold = GetBooleanSetting("OPT_LABEL_BOLD", False)
    m_optBtnSize = val(GetSetting("OPT_BTN_FSIZE", "L"))
    m_optBtnBold = GetBooleanSetting("OPT_BTN_BOLD", True)
    m_optBtnSmallSize = val(GetSetting("OPT_BTN_SMALL_FSIZE", "L"))
    m_optBtnSmallBold = GetBooleanSetting("OPT_BTN_SMALL_BOLD", False)
    GetColorFromSetting "OPT_BTN_FG", m_optBtnFG, "I"
    
    ' --- 7. Application Fonds ---
    Me.backColor = m_bgColorMain
    If ControlExists("Frame_ThemeContainer") Then Me.Frame_ThemeContainer.backColor = m_bgColorMain
    
    ' === CORRECTION CAPITALE : INITIALISATION DES FENETRES ===
    ' On s'assure que les fenêtres d'Ajout et de Stats sont bien cachées et configurées
    
    ' A. Fenêtre AJOUT FIGURINE
    If ControlExists("frmNouvelleFigurine") Then
        Me.frmNouvelleFigurine.Visible = False
        Me.frmNouvelleFigurine.backColor = m_bgColorFigurine
        
        ' Labels Transparents dans le frame Ajout
        Dim ctrl As MSForms.Control
        On Error Resume Next
        For Each ctrl In Me.frmNouvelleFigurine.Controls
            If TypeName(ctrl) = "Label" Then
                If ctrl.Name <> "lblMessageFrame" Then ctrl.BackStyle = fmBackStyleTransparent
            End If
        Next ctrl
        On Error GoTo 0
    End If

    ' B. Fenêtre OPTIONS
    If ControlExists("frmOptions") Then
        Me.frmOptions.Visible = False
        Me.frmOptions.backColor = m_bgColorOptions
    End If
    
    ' C. Fenêtre STATISTIQUES (Celle qui posait problème)
    If ControlExists("frmStatistiques") Then
        Me.frmStatistiques.Visible = False
        Me.frmStatistiques.Left = (Me.InsideWidth - Me.frmStatistiques.Width) / 2
        Me.frmStatistiques.Top = (Me.InsideHeight - Me.frmStatistiques.Height) / 2
        Me.frmStatistiques.ZOrder 0 ' Premier plan
    End If
    ' =========================================================

    ' Position Frame Theme
    If ControlExists("Frame_ThemeContainer") Then
        Dim settingVal As String
        With Me.Frame_ThemeContainer
            settingVal = GetSetting("UI_FRAME_THEME_TOP", "L")
            If settingVal = "" Then .Top = 108 Else .Top = val(settingVal)
            settingVal = GetSetting("UI_FRAME_THEME_LEFT", "L")
            If settingVal = "" Then .Left = 6 Else .Left = val(settingVal)
            settingVal = GetSetting("UI_FRAME_THEME_WIDTH", "L")
            If settingVal = "" Then .Width = 882 Else .Width = val(settingVal)
            settingVal = GetSetting("UI_FRAME_THEME_HEIGHT", "L")
            If settingVal = "" Then .Height = 420 Else .Height = val(settingVal)
            .ZOrder 1
        End With
    End If
    
    Dim i As Long, Theme As String
    Dim cell As Range
    Dim prefixWidth As Long: prefixWidth = 70
    
    ' --- Initialisation Labels Statuts (Affichage Principal) ---
    On Error Resume Next
    If Me.Controls("lblStatutActuel") Is Nothing Then
        Dim lblStat As MSForms.Label
        Set lblStat = Me.Controls.Add("Forms.Label.1", "lblStatutActuel")
        With lblStat
            .Caption = "Statut actuel : ": .Visible = True
            .Left = cmbStatut.Left: .Top = cmbStatut.Top + cmbStatut.Height + 5
            .Width = prefixWidth: .Height = 15: .Font.Bold = True
            .BackStyle = fmBackStyleTransparent: .TextAlign = fmTextAlignLeft
        End With
    End If
    On Error GoTo 0
    On Error Resume Next
    If Me.Controls("lblStatutValeur") Is Nothing Then
        Dim lblVal As MSForms.Label
        Set lblVal = Me.Controls.Add("Forms.Label.1", "lblStatutValeur")
        With lblVal
            .Caption = "Non défini": .Visible = True
            .Left = Me.Controls("lblStatutActuel").Left + Me.Controls("lblStatutActuel").Width
            .Top = Me.Controls("lblStatutActuel").Top: .Width = cmbStatut.Width + 50 - prefixWidth
            .Height = 15: .Font.Bold = True
            .BackStyle = fmBackStyleTransparent: .TextAlign = fmTextAlignLeft
        End With
    End If
    On Error GoTo 0
    
    ' --- Remplissage Listes ---
    Dim lastRowThemes As Long
    lastRowThemes = wsParam.Cells(wsParam.Rows.count, "A").End(xlUp).Row
    
    ' 1. LISTE THEME PRINCIPALE (VERROUILLÉE EN ÉCRITURE)
    cmbTheme.Clear
    With cmbTheme
        .style = 2 ' fmStyleDropDownList (Bloque l'écriture)
        .backColor = RGB(255, 255, 255)
        For i = 2 To lastRowThemes
            Theme = Trim(wsParam.Cells(i, 1).Value)
            If Theme <> "" Then .AddItem Theme
        Next i
    End With
    
    ' 2. LISTE FILTRE THEME
    cmbFiltreTheme.Clear
    With cmbFiltreTheme
        .style = 2
        .backColor = RGB(255, 255, 255)
        .AddItem GetSetting("THEME", "H")
        For i = 2 To lastRowThemes
            Theme = Trim(wsParam.Cells(i, 1).Value)
            If Theme <> "" Then .AddItem Theme
        Next i
        If .ListCount > 0 Then .listIndex = 0
    End With
    
    ' 3. LISTE STATUT (CHANGEMENT RAPIDE)
    cmbStatut.Clear
    With cmbStatut
        .style = 2
        .backColor = RGB(255, 255, 255)
        .AddItem GetSetting("STATUTS", "H")
        For Each cell In wsParam.Range("D2:D" & wsParam.Cells(wsParam.Rows.count, "D").End(xlUp).Row)
            If cell.Value <> "" Then .AddItem cell.Value
        Next cell
    End With

    ' 4. LISTE FILTRE RECHERCHE
    cmbFiltre.Clear
    With cmbFiltre
        .style = 2
        .backColor = RGB(255, 255, 255)
        .AddItem GetSetting("FILTRE", "H")
        .AddItem "N° de figurine"
        .AddItem "Nom"
        .AddItem "Origine"
        .AddItem "Version FR"
        .AddItem "Statut"
        .listIndex = 0
    End With
    
    txtNumeroRecherche.Visible = False
    txtNumeroRecherche.Text = "#"
    txtNumeroRecherche.ForeColor = RGB(150, 150, 150)
    
    lstResultats.Clear
    lstResultats.Visible = False
    Call MasquerFenetresTemporaires
    
    ' 5. LISTE THEME (DANS FRAME AJOUT)
    Me.cmbThemeFrame.Clear
    With Me.cmbThemeFrame
        .style = 2
        .backColor = RGB(255, 255, 255)
        .AddItem "Choisir un thème"
        For i = 2 To lastRowThemes
            Theme = Trim(wsParam.Cells(i, 1).Value)
            If Theme <> "" Then .AddItem Theme
        Next i
        .listIndex = 0
    End With
    
    ' 6. LISTE STATUT (DANS FRAME AJOUT)
    Me.cmbStatutFrame.Clear
    With Me.cmbStatutFrame
        .style = 2
        .backColor = RGB(255, 255, 255)
        .AddItem "Choisir un statut"
        For Each cell In wsParam.Range("D2:D" & wsParam.Cells(wsParam.Rows.count, "D").End(xlUp).Row)
            If Trim(cell.Value) <> "" Then .AddItem cell.Value
        Next cell
        .listIndex = 0
    End With
    
    If cmbTheme.ListCount > 0 Then
        cmbTheme.listIndex = 0
        cmbTheme_Change
    End If
    
    If ControlExists("lblPages") Then
        With Me.lblPages
            .TextAlign = fmTextAlignCenter
            .Font.Bold = True
            .Font.size = 10
            .BackStyle = fmBackStyleTransparent
        End With
        UpdatePageLabel
    End If
    
    ' --- Construction Boutons Thèmes ---
    Call BuildDynamicThemeButtons
    
    ' --- CONSTRUCTION DES DRAPEAUX (LANGUES) ---
    Call BuildDynamicLanguageButtons
    
    ' --- APPLIQUER LA LANGUE (Traduction) ---
    Call ApplyLanguage
    
    ' --- Styles Labels ---
    Call ApplyDataLabelStyles
    
    ' =====================================================================
    ' ### GESTION DES COULEURS D'ONGLETS SYSTEME ###
    ' =====================================================================
    On Error Resume Next
    ThisWorkbook.Sheets("Paramètres").Tab.Color = RGB(255, 69, 0)
    ThisWorkbook.Sheets("Accueil").Tab.Color = RGB(25, 25, 112)
    ThisWorkbook.Sheets("Donne").Tab.Color = RGB(25, 25, 112)
    ThisWorkbook.Sheets("Données").Tab.Color = RGB(25, 25, 112)
    On Error GoTo 0
    
   ' --- Activer premier thème (Version Sûre) ---
    If Me.cmbTheme.ListCount > 0 Then
        Me.cmbTheme.listIndex = 0 ' Sélectionne le 1er thème de la liste
        ' Cela va lancer le chargement automatiquement
        
        ' Juste pour l'aspect visuel des boutons :
        On Error Resume Next
        Call UpdateAllButtonVisuals(Me.cmbTheme.Value)
        On Error GoTo 0
    End If
    
    Call VerrouillerMenusDeroulants
    ' Application du nouveau Design Moderne
    Call mod_UI_Design.AppliquerFlatDesign(Me)
    ' =========================================================
    ' CHARGEMENT DE L'IMAGE DU BOUTON THÈME (VIA PARAMÈTRES)
    ' =========================================================
    Dim strPathTheme As String
    Dim rngTrouve As Range
    
    ' 1. On cherche la clé "IMG_THEME" dans la colonne G des paramètres
    ' (Adapte "Paramètres" si ton onglet s'appelle autrement)
    Set rngTrouve = ThisWorkbook.Sheets("Paramètres").Columns("G").Find("IMG_THEME", LookAt:=xlWhole)
    
    If Not rngTrouve Is Nothing Then
        ' 2. On construit le chemin complet (Dossier Excel + Valeur Col H)
        strPathTheme = ThisWorkbook.path & Application.PathSeparator & rngTrouve.Offset(0, 1).Value
        
        ' 3. On vérifie que le fichier existe avant de charger
        If Dir(strPathTheme) <> "" Then
            Me.btnToggleMode.Picture = LoadPicture(strPathTheme)
            Me.btnToggleMode.Caption = "" ' On efface le texte s'il y en avait
        End If
    End If
    ' CHARGEMENT FINAL DES COULEURS MÉMORISÉES
    Call AppliquerCouleursGlobales
    ' --- CHARGEMENT DU MODE MÉMORISÉ ---
    ' On lit AJ3 pour savoir si on doit être en nuit ou jour
    mod_UI_Design.IsDarkMode = LoadModeState()
    
    ' --- CHARGEMENT FINAL DES COULEURS ---
    Call AppliquerCouleursGlobales
    ' --- INIT ÉTOILES ---
    Call SetupStarLabels
    
    ' --- CHARGEMENT FINAL DES COULEURS ---
    Call AppliquerCouleursGlobales
    
    Call AppliquerDictionnaire
End Sub



' ====================================================================
' SECTION 4 : GESTION DE LA NAVIGATION PRINCIPALE (CORRIGÉE & NETTOYÉE)
' ====================================================================

Private Sub cmbTheme_Change()
    If m_isSearchLoading Then Exit Sub

    Call MasquerFenetresTemporaires
    Call HideAllPopups

    ' Cas de sécurité : Liste vide ou désélectionnée
    If cmbTheme.ListCount = 0 Or cmbTheme.listIndex = -1 Then
        cmbFigurine.Clear
        totalRows = 0
        currentRow = 0
        Call ViderInterfaceComplete ' Nouvelle fonction de nettoyage
        Call UpdateAllButtonVisuals("")
        Exit Sub
    End If

    Dim ThemeName As String
    ThemeName = cmbTheme.Value

    Call UpdateAllButtonVisuals(ThemeName)

    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(ThemeName)
    On Error GoTo 0

    If ws Is Nothing Then
        MsgBox "Erreur : La feuille pour le thème '" & ThemeName & "' est introuvable." & vbCrLf & _
               "Vérifiez la correspondance exacte entre le nom du thème et l’onglet.", vbCritical
        Exit Sub
    End If

    ' Charger la liste des figurines
    LoadFigurines

    ' === C'EST ICI QUE LA MAGIE OPÈRE ===
    If cmbFigurine.ListCount > 0 Then
        ' CAS 1 : IL Y A DES FIGURINES
        cmbFigurine.listIndex = 0
        currentRow = GetRowFromListIndex(0)
        If currentRow <> -1 Then LoadFigurine currentRow
    Else
        ' CAS 2 : LE THÈME EST VIDE (Nouveau thème)
        currentRow = 0
        totalRows = 0
        
        ' -> ON VIDE TOUT L'AFFICHAGE MANUELLEMENT
        Call ViderInterfaceComplete
        
        ' Mise à jour boutons navigation
        UpdateNavButtons
        UpdatePageLabel
    End If
End Sub

' --- NOUVELLE FONCTION POUR VIDER L'ÉCRAN ---
' Ajoute cette petite procédure juste en dessous de cmbTheme_Change
Private Sub ViderInterfaceComplete()
    ' 1. Vider les textes
    Me.lblNumero.Caption = ""
    Me.lblNom.Caption = ""
    Me.lblOrigine.Caption = ""
    Me.lblVersionFR.Caption = ""
    Me.txtCommentaire.Text = ""
    
    ' 2. Vider le statut
    If ControlExists("lblStatutValeur") Then
        Me.Controls("lblStatutValeur").Caption = ""
        Me.Controls("lblStatutValeur").BackStyle = fmBackStyleTransparent
    End If
    
    ' 3. Vider les images
    Call ViderCasesImages
    
    ' 4. Masquer les contrôles d'images (pour ne pas voir des cadres vides)
    Me.img1.Visible = False
    Me.img2.Visible = False
    Me.img3.Visible = False
    Me.img4.Visible = False
    Me.img5.Visible = False
    Me.imgLogo.Visible = False
    
    ' 5. Rafraîchir
    Me.Repaint
End Sub

' ====================================================================
' CHANGEMENT DE FIGURINE PAR LISTE
' ====================================================================
Private Sub cmbFigurine_Change()
    If m_isSearchLoading Then Exit Sub

    Call MasquerFenetresTemporaires
    Call HideAllPopups

    If cmbFigurine.listIndex = -1 Then Exit Sub

    SaveCurrentFigurine

    Dim li As Long
    li = cmbFigurine.listIndex

    currentRow = GetRowFromListIndex(li)
    If currentRow >= 2 Then LoadFigurine currentRow
End Sub

' ====================================================================
' BOUTON : PRÉCÉDENT
' ====================================================================
Private Sub btnPrecedent_Click()
    Call MasquerFenetresTemporaires
    Call HideAllPopups

    Dim currentListIndex As Long
    currentListIndex = cmbFigurine.listIndex

    If currentListIndex > 0 Then
        m_isSearchLoading = False
        SaveCurrentFigurine
        ViderCasesImages
        Me.Repaint
        cmbFigurine.listIndex = currentListIndex - 1
    End If
End Sub

' ====================================================================
' BOUTON : SUIVANT
' ====================================================================
Private Sub btnSuivant_Click()
    Call MasquerFenetresTemporaires
    Call HideAllPopups

    Dim currentListIndex As Long
    Dim totalListCount As Long

    currentListIndex = cmbFigurine.listIndex
    totalListCount = cmbFigurine.ListCount

    If currentListIndex < (totalListCount - 1) Then
        m_isSearchLoading = False
        SaveCurrentFigurine
        ViderCasesImages
        Me.Repaint
        cmbFigurine.listIndex = currentListIndex + 1
    End If
End Sub

' ====================================================================
' GESTION DE L’ÉTAT DES BOUTONS PRÉCÉDENT / SUIVANT
' ====================================================================
Private Sub UpdateNavButtons()
    If cmbFigurine.listIndex = -1 Then
        btnPrecedent.Enabled = False
        btnSuivant.Enabled = False
        Exit Sub
    End If

    Dim idx As Long, total As Long
    idx = cmbFigurine.listIndex
    total = cmbFigurine.ListCount

    btnPrecedent.Enabled = (idx > 0)
    btnSuivant.Enabled = (idx < total - 1)
End Sub

' ====================================================================
' GESTION DU TEXTE "PAGE X / Y"
' ====================================================================
Private Sub UpdatePageLabel()
    If Not ControlExists("lblPages") Then Exit Sub

    Dim total As Long, idx As Long
    total = cmbFigurine.ListCount

    Dim pageText As String
    pageText = IIf(total > 1, " pages", " page")

    If total = 0 Then
        lblPages.Caption = "0/0" & pageText
    Else
        idx = GetListIndexFromRow(currentRow)
        If idx <> -1 Then
            lblPages.Caption = (idx + 1) & "/" & total & pageText
        Else
            lblPages.Caption = "1/" & total & pageText
        End If
    End If

    With lblPages
        .TextAlign = fmTextAlignCenter
        .Font.Bold = True
        .Font.size = 10
        .BackStyle = fmBackStyleTransparent
    End With
End Sub

' ====================================================================
' UTILITAIRE : VIDER LES IMAGES
' ====================================================================
Private Sub ViderCasesImages()
    On Error Resume Next
    imgLogo.Picture = LoadPicture("")
    img1.Picture = LoadPicture("")
    img2.Picture = LoadPicture("")
    img3.Picture = LoadPicture("")
    img4.Picture = LoadPicture("")
    img5.Picture = LoadPicture("")
    On Error GoTo 0
End Sub

' ====================================================================
' SECTION 5: CHARGEMENT ET SAUVEGARDE DES DONNÉES DE FICHE (AVEC ETOILES)
' ====================================================================

Private Sub LoadFigurines()
    Dim i As Long, lastRow As Long
    Dim numeroFigurine As String, nomFigurine As String
    Dim sortKey As String, displayString As String

    If ws Is Nothing Then Exit Sub

    cmbFigurine.Clear
    lastRow = ws.Cells(ws.Rows.count, "A").End(xlUp).Row

    ' --- MÉTHODE WINDOWS (SortedList) ---
    Dim sortedList As Object
    Set sortedList = CreateObject("System.Collections.SortedList")
    For i = 2 To lastRow
        nomFigurine = Trim(ws.Cells(i, 3).Value)
        If nomFigurine <> "" Then
            numeroFigurine = Trim(ws.Cells(i, 2).Value)
            sortKey = GetSortKey(numeroFigurine)
            displayString = numeroFigurine & " - " & nomFigurine
            Do While sortedList.ContainsKey(sortKey)
                sortKey = sortKey & " "
            Loop
            sortedList.Add sortKey, displayString
        End If
    Next i
    For i = 0 To sortedList.count - 1
        cmbFigurine.AddItem sortedList.GetByIndex(i)
    Next i
    Set sortedList = Nothing

    totalRows = lastRow
    If ControlExists("lblPages") Then UpdatePageLabel
End Sub

Private Sub SaveCurrentFigurine()
    If ws Is Nothing Or currentRow < 2 Then Exit Sub
    On Error Resume Next
    ws.Cells(currentRow, 12).Value = Me.txtCommentaire.Text
    On Error GoTo 0
End Sub

Private Sub txtCommentaire_Change()
    SaveCurrentFigurine
End Sub

' --- CHARGEMENT D'UNE FICHE ---
Private Sub LoadFigurine(rowNum As Long)
    If ws Is Nothing Or rowNum < 2 Then Exit Sub

    ' 1. Lire le layout
    Dim layout As String
    On Error Resume Next
    layout = ws.Cells(rowNum, 14).Value
    On Error GoTo 0
    If layout = "" Then layout = m_figImgDefautLayout
    
    ' Applique la disposition
    Call ApplyFigurineLayout(layout)
    
    ' 2. NETTOYAGE
    lblNumero.Caption = ""
    lblNom.Caption = ""
    lblOrigine.Caption = ""
    lblVersionFR.Caption = ""
    txtCommentaire.Text = ""
    
    On Error Resume Next
    Set imgLogo.Picture = Nothing: Set img1.Picture = Nothing: Set img2.Picture = Nothing
    Set img3.Picture = Nothing: Set img4.Picture = Nothing: Set img5.Picture = Nothing
    On Error GoTo 0

    ' 3. CHARGEMENT TEXTES
    lblNumero.Caption = ws.Cells(rowNum, 2).Value
    lblNom.Caption = ws.Cells(rowNum, 3).Value
    lblOrigine.Caption = ws.Cells(rowNum, 4).Value
    lblVersionFR.Caption = ws.Cells(rowNum, 5).Value
    txtCommentaire.Text = ws.Cells(rowNum, 12).Value

    ' 4. CHARGEMENT IMAGES
    On Error Resume Next
    Set imgLogo.Picture = LoadImageWithFallback(ws.Cells(rowNum, 6).Value)
    If Not imgLogo.Picture Is Nothing Then
        imgLogo.Visible = True
        imgLogo.PictureSizeMode = 3: imgLogo.BackStyle = 0
    Else
        imgLogo.Visible = False
    End If
    
    Set img1.Picture = LoadImageWithFallback(ws.Cells(rowNum, 7).Value)
    Set img2.Picture = LoadImageWithFallback(ws.Cells(rowNum, 8).Value)
    Set img3.Picture = LoadImageWithFallback(ws.Cells(rowNum, 9).Value)
    Set img4.Picture = LoadImageWithFallback(ws.Cells(rowNum, 10).Value)
    Set img5.Picture = LoadImageWithFallback(ws.Cells(rowNum, 11).Value)
    On Error GoTo 0
    
    ' --- NOUVEAU : CHARGEMENT DE L'ÉTOILE FAVORITE (COLONNE 15 / O) ---
    On Error Resume Next
    m_StarImageIndex = val(ws.Cells(rowNum, 15).Value)
    On Error GoTo 0
    ' Sécurité : Si vide, on met 3 par défaut (comme avant)
    If ws.Cells(rowNum, 15).Value = "" Then m_StarImageIndex = 3
    
    ' Mise à jour visuelle des étoiles (si on est en mode édition)
    If isEditMode Then UpdateStarVisuals

    ' 5. STATUT
    Dim statutEnregistre As String
    statutEnregistre = ws.Cells(rowNum, 13).Value
    If ControlExists("lblStatutValeur") Then
        Dim colorText As Long, colorBack As Long
        Call GetStatutColor(statutEnregistre, colorText, colorBack)
        With Me.Controls("lblStatutValeur")
            .Caption = IIf(statutEnregistre <> "", statutEnregistre, "Non défini")
            .ForeColor = colorText
            .backColor = colorBack
            .BackStyle = IIf(colorBack <> Me.backColor, 1, 0)
        End With
    End If

    ' 6. NAVIGATION
    cmbStatut.listIndex = 0
    UpdateNavButtons
    If ControlExists("lblPages") Then UpdatePageLabel
    
    Call ApplyFigurineLayout(layout)
    Me.Repaint
End Sub

'====================================================================
' SECTION 6: FONCTIONS UTILITAIRES D'INDEXATION
' ====================================================================

Private Function GetRowFromListIndex(listIndex As Long) As Long
    Dim i As Long, itemText As String
    GetRowFromListIndex = -1: If ws Is Nothing Then Exit Function
    If listIndex < 0 Or listIndex >= cmbFigurine.ListCount Then Exit Function
    
    itemText = cmbFigurine.List(listIndex)
    For i = 2 To ws.Cells(ws.Rows.count, "A").End(xlUp).Row
        If Trim(ws.Cells(i, 3).Value) <> "" Then
            If Trim(ws.Cells(i, 2).Value) & " - " & Trim(ws.Cells(i, 3).Value) = itemText Then GetRowFromListIndex = i: Exit Function
        End If
    Next i
End Function

Private Function GetListIndexFromRow(rowNum As Long) As Long
    Dim i As Long, count As Long: count = 0
    GetListIndexFromRow = -1: If ws Is Nothing Then Exit Function
    For i = 2 To ws.Cells(ws.Rows.count, "A").End(xlUp).Row
        If Trim(ws.Cells(i, 3).Value) <> "" Then
            If i = rowNum Then GetListIndexFromRow = count: Exit Function
            count = count + 1
        End If
    Next i
End Function

' ====================================================================
' SECTION 7: MOTEUR DE RECHERCHE CIBLÉE (CORRECTIONS FINALES)
' ====================================================================

Private Sub PositionnerEtAfficherMessageNumero(Message As String, ByVal TxtColor As Long, ByVal bkColor As Long)
    If Not ControlExists("lblNumeroMessage") Then Exit Sub
    With Me.lblNumeroMessage: .AutoSize = True: .WordWrap = False: .Caption = Message
        .ForeColor = TxtColor: .backColor = bkColor: .BackStyle = IIf(bkColor = Me.backColor, fmBackStyleTransparent, fmBackStyleOpaque)
        .Font.Bold = True: .Visible = True
    End With
End Sub

Private Sub cmbFiltre_Change()
    Call MasquerFenetresTemporaires
    Call HideAllPopups
    
    txtNumeroRecherche.Visible = (cmbFiltre.Value = "N° de figurine")
    If txtNumeroRecherche.Visible Then
        txtNumeroRecherche.Text = "#": txtNumeroRecherche.ForeColor = RGB(150, 150, 150): txtNumeroRecherche.SetFocus
    Else
        txtNumeroRecherche.Text = ""
        Me.cmbFiltre.SetFocus
    End If
End Sub

Private Sub txtNumeroRecherche_Enter()
    If txtNumeroRecherche.Text = "#" Then txtNumeroRecherche.Text = "": txtNumeroRecherche.ForeColor = vbBlack
End Sub

Private Sub txtNumeroRecherche_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Trim(txtNumeroRecherche.Text) = "" Then txtNumeroRecherche.Text = "#": txtNumeroRecherche.ForeColor = RGB(150, 150, 150)
End Sub

Private Sub txtNumeroRecherche_Change()
    lblNumeroMessage.Visible = False
End Sub

Private Sub txtNumeroRecherche_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then KeyCode = 0: RechercherNumeroDirect
End Sub

' *** CORRIGÉ (Syntaxe) ***
Private Sub btnLoupe_Click()
    Call MasquerFenetresTemporaires
    Call HideAllPopups
    Dim msgTextColor As Long, msgBackColor As Long
    
    If cmbFiltre.listIndex <= 0 Then
        Call GetMessageColor("ERR_FILTRE", msgTextColor, msgBackColor)
        Call PositionnerEtAfficherMessageNumero(GetSetting("ERR_FILTRE", "H"), msgTextColor, msgBackColor)
        Exit Sub
    End If
    
    If cmbFiltreTheme.listIndex <= 0 Then
        Call GetMessageColor("ERR_THEME", msgTextColor, msgBackColor)
        Call PositionnerEtAfficherMessageNumero(GetSetting("ERR_THEME", "H"), msgTextColor, msgBackColor)
        Exit Sub
    End If
    
    Select Case cmbFiltre.Value
        Case "N° de figurine": RechercherNumeroDirect
        Case "Nom", "Origine", "Version FR", "Statut": RemplirLstResultats
    End Select
End Sub

' *** CORRIGÉ (Syntaxe) ***
Private Sub RechercherNumeroDirect()
    Dim numeroRecherche As String, wsTmp As Worksheet, i As Long, lastRow As Long, numeroCell As String, numeroCellVal As Long, numeroRechercheVal As Long
    Dim resultatTrouve As Boolean, msgTextColor As Long, msgBackColor As Long
    resultatTrouve = False: lblNumeroMessage.Visible = False
    numeroRecherche = Trim(Replace(txtNumeroRecherche.Text, Chr(160), ""))
    If numeroRecherche = "" Or numeroRecherche = "#" Then
        Call GetMessageColor("ERR_NUM_VIDE", msgTextColor, msgBackColor)
        Call PositionnerEtAfficherMessageNumero(GetSetting("ERR_NUM_VIDE", "H"), msgTextColor, msgBackColor)
        txtNumeroRecherche.SetFocus: Exit Sub
    End If
    numeroRecherche = Replace(numeroRecherche, "#", "")
    If Not IsNumeric(numeroRecherche) Then
        Call GetMessageColor("ERR_NUM", msgTextColor, msgBackColor)
        Call PositionnerEtAfficherMessageNumero("La saisie doit être numérique.", msgTextColor, msgBackColor)
        txtNumeroRecherche.SetFocus: Exit Sub
    End If
    numeroRechercheVal = CLng(numeroRecherche)
    If cmbFiltreTheme.listIndex <= 0 Then
        Call GetMessageColor("ERR_THEME", msgTextColor, msgBackColor)
        Call PositionnerEtAfficherMessageNumero(GetSetting("ERR_THEME", "H"), msgTextColor, msgBackColor)
        Exit Sub
    End If
    On Error Resume Next: Set wsTmp = ThisWorkbook.Sheets(cmbFiltreTheme.Value): If wsTmp Is Nothing Then Exit Sub: On Error GoTo 0
    lastRow = wsTmp.Cells(wsTmp.Rows.count, "A").End(xlUp).Row
    For i = 2 To lastRow
        numeroCell = Trim(CStr(wsTmp.Cells(i, 2).Value))
        If numeroCell <> "" Then
            numeroCell = Replace(numeroCell, "#", "")
            If IsNumeric(numeroCell) Then
                numeroCellVal = CLng(numeroCell)
                If numeroCellVal = numeroRechercheVal Then
                    OpenFigurineDirect wsTmp, i: txtNumeroRecherche.Text = "": txtNumeroRecherche.ForeColor = vbBlack: resultatTrouve = True: Exit For
                End If
            End If
        End If
    Next i
    If Not resultatTrouve Then
        txtNumeroRecherche.Text = "": txtNumeroRecherche.ForeColor = vbBlack
        Call GetMessageColor("ERR_NUM", msgTextColor, msgBackColor)
        Call PositionnerEtAfficherMessageNumero(GetSetting("ERR_NUM", "H"), msgTextColor, msgBackColor)
    Else
        lblNumeroMessage.Visible = False
    End If
    txtNumeroRecherche.SetFocus
End Sub

Private Sub RemplirLstResultats()
    Dim wsTmp As Worksheet, i As Long, lastRow As Long, coll As Collection, valeur As String
    Set wsTmp = ThisWorkbook.Sheets(cmbFiltreTheme.Value): lastRow = wsTmp.Cells(wsTmp.Rows.count, "A").End(xlUp).Row: Set coll = New Collection
    On Error Resume Next
    For i = 2 To lastRow
        Select Case cmbFiltre.Value
            Case "Nom": valeur = wsTmp.Cells(i, 3).Value
            Case "Origine": valeur = wsTmp.Cells(i, 4).Value
            Case "Version FR": valeur = wsTmp.Cells(i, 5).Value
            Case "Statut": valeur = wsTmp.Cells(i, 13).Value: If valeur = "" Then valeur = "Non défini"
        End Select
        If valeur <> "" Then coll.Add valeur, CStr(valeur)
    Next i
    On Error GoTo 0
    lstResultats.Clear
    For i = 1 To coll.count: lstResultats.AddItem coll(i): Next i
    lstResultats.Visible = (coll.count > 0)
    If coll.count > 0 Then lstResultats.Height = 100
End Sub

Private Sub lstResultats_Click()
    Dim wsTmp As Worksheet, i As Long, choix As String
    If lstResultats.listIndex = -1 Then Exit Sub
    choix = lstResultats.Value
    Set wsTmp = ThisWorkbook.Sheets(cmbFiltreTheme.Value)
    
    For i = 2 To wsTmp.Cells(wsTmp.Rows.count, "A").End(xlUp).Row
        Select Case cmbFiltre.Value
            Case "Nom": If LCase(wsTmp.Cells(i, 3).Value) = LCase(choix) Then OpenFigurineDirect wsTmp, i: Exit For
            Case "Origine": If LCase(wsTmp.Cells(i, 4).Value) = LCase(choix) Then OpenFigurineDirect wsTmp, i: Exit For
            Case "Version FR": If LCase(wsTmp.Cells(i, 5).Value) = LCase(choix) Then OpenFigurineDirect wsTmp, i: Exit For
            Case "Statut"
                Dim statutCell As String: statutCell = wsTmp.Cells(i, 13).Value
                If statutCell = "" Then statutCell = "Non défini"
                If LCase(statutCell) = LCase(choix) Then OpenFigurineDirect wsTmp, i: Exit For
        End Select
    Next i
    
    Me.lstResultats.Visible = False
    Me.cmbFiltre.SetFocus
End Sub

' ### MODIFIÉ : Ajout du drapeau m_isSearchLoading ###
Private Sub OpenFigurineDirect(wsTmp As Worksheet, rowNum As Long)
    ' ### CORRECTION BUG RECHERCHE : Activation du drapeau ###
    m_isSearchLoading = True
    
    Call SaveCurrentFigurine
    Set ws = wsTmp: currentRow = rowNum
    
    ' Changer le thème (si nécessaire) ne déclenchera plus le mauvais code
    If cmbTheme.Value <> wsTmp.Name Then
        cmbTheme.Value = wsTmp.Name
        LoadFigurines ' Charge la liste, mais cmbTheme_Change est bloqué
    End If
    
    Dim li As Long: li = GetListIndexFromRow(currentRow)
    
    ' Sélectionner la bonne figurine (ne déclenchera pas cmbFigurine_Change)
    If li >= 0 And li <= cmbFigurine.ListCount - 1 Then
        cmbFigurine.listIndex = li
    End If
    
    LoadFigurine currentRow ' Charger les données
    
    ' ### CORRECTION BUG RECHERCHE : Libération du drapeau ###
    m_isSearchLoading = False
End Sub

' ====================================================================
' SECTION 8: MOTEUR DE RECHERCHE GLOBALE (SOLUTION DÉFINITIVE)
' ====================================================================

Private Function NettoyerTexte(texte As String) As String
    Dim temp As String: temp = LCase(Trim(texte))
    temp = Replace(temp, "#", ""): temp = Replace(temp, "-", " "): temp = Replace(temp, "'", ""): temp = Replace(temp, """", "")
    temp = Replace(temp, ".", " "): temp = Replace(temp, ",", " ")
    NettoyerTexte = temp
End Function

' *** CORRIGÉ (Syntaxe) ***
Private Sub txtFiltreCle_Change()
    Static enRecherche As Boolean
    Dim wb As Workbook, wsTmp As Worksheet, i As Long, lastRow As String, searchText As String, rowText As String, nb As Long
    Dim themesTrouves As Collection, t As Variant, msgTextColor As Long, msgBackColor As Long
    If enRecherche Then Exit Sub
    enRecherche = True
    searchText = NettoyerTexte(txtFiltreCle.Text): lstFigurines.Clear: lblResultats.Caption = ""
    If searchText = "" Then lstFigurines.Visible = False: lblResultats.Visible = False: GoTo Fin
    Set wb = ThisWorkbook: Set themesTrouves = New Collection: nb = 0
    For Each wsTmp In wb.Worksheets
        If wsTmp.Name <> "Paramètres" Then
            lastRow = wsTmp.Cells(wsTmp.Rows.count, "A").End(xlUp).Row
            For i = 2 To lastRow
                rowText = NettoyerTexte(CStr(wsTmp.Cells(i, 2).Value) & " " & CStr(wsTmp.Cells(i, 3).Value) & " " & CStr(wsTmp.Cells(i, 4).Value) & " " & CStr(wsTmp.Cells(i, 5).Value))
                If InStr(rowText, searchText) > 0 Then
                    
                    lstFigurines.AddItem wsTmp.Name ' Col 0
                    lstFigurines.List(nb, 1) = wsTmp.Cells(i, 2).Value ' Col 1
                    lstFigurines.List(nb, 2) = wsTmp.Cells(i, 3).Value ' Col 2
                    lstFigurines.List(nb, 3) = wsTmp.Cells(i, 4).Value ' Col 3
                    
                    nb = nb + 1
                    On Error Resume Next: themesTrouves.Add wsTmp.Name, CStr(wsTmp.Name): On Error GoTo 0
                End If
            Next i
        End If
    Next wsTmp
    With lstFigurines
        .ColumnCount = 4
        .ColumnWidths = "80 pt; 60 pt; 120 pt; 100 pt"
        .Visible = (.ListCount > 0)
    End With
    Dim txtThemes As String: txtThemes = ""
    For Each t In themesTrouves: txtThemes = txtThemes & IIf(txtThemes <> "", ", ", "") & t: Next t
    
    With lblResultats
        .Font.Bold = True: .AutoSize = True: .WordWrap = False
        If nb > 0 Then
            Call GetMessageColor("SUCCES_RECH", msgTextColor, msgBackColor)
            .Caption = Replace(GetSetting("SUCCES_RECH", "H"), "X", nb)
            .Caption = Replace(.Caption, "[Liste]", txtThemes)
        Else
            Call GetMessageColor("AUCUN_RECH", msgTextColor, msgBackColor)
            .Caption = GetSetting("AUCUN_RECH", "H")
        End If
        .ForeColor = msgTextColor: .backColor = msgBackColor: .BackStyle = fmBackStyleOpaque: .Visible = True
    End With
    
Fin:
    enRecherche = False
End Sub

' ### MODIFIÉ : Ajout du drapeau m_isSearchLoading ###
Private Sub lstFigurines_Click()
    Dim Theme As String, nomFig As String
    Dim wsTmp As Worksheet, i As Long, lastRow As Long
    
    If lstFigurines.listIndex = -1 Then Exit Sub
    
    Theme = Trim(lstFigurines.List(lstFigurines.listIndex, 0))
    nomFig = Trim(lstFigurines.List(lstFigurines.listIndex, 2))
    
    If Trim(Theme) = "" Or Trim(nomFig) = "" Then Exit Sub
    
    On Error Resume Next: Set wsTmp = ThisWorkbook.Sheets(Theme): On Error GoTo 0
    If wsTmp Is Nothing Then Exit Sub
    
    lastRow = wsTmp.Cells(wsTmp.Rows.count, "A").End(xlUp).Row
    For i = 2 To lastRow
        If Trim(wsTmp.Cells(i, 3).Value) = nomFig Then
            
            ' ### CORRECTION BUG RECHERCHE : Activation du drapeau ###
            m_isSearchLoading = True
            
            OpenFigurineDirect wsTmp, i
            
            Me.txtFiltreCle.Text = ""
            Me.lstFigurines.Visible = False
            Me.lblResultats.Visible = False
            Me.txtFiltreCle.SetFocus
            
            ' ### CORRECTION BUG RECHERCHE : Libération du drapeau ###
            m_isSearchLoading = False
            
            Exit For
        End If
    Next i
End Sub

Private Sub lstFigurines_LostFocus()
End Sub

Private Sub txtFiltreCle_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then KeyCode = 0: txtFiltreCle_Change: txtFiltreCle.SetFocus
End Sub
' ====================================================================
' SECTION 9: AJOUT, MODIFICATION ET GESTION DES ÉTOILES (COMPLET)
' ====================================================================

Private Sub AppliquerStyleChampsRequis()
    On Error Resume Next
    Me.cmbThemeFrame.backColor = m_requiredColor
    Me.cmbStatutFrame.backColor = m_requiredColor
    Me.txtNum.backColor = m_requiredColor
    Me.txtNom.backColor = m_requiredColor
    Me.txtOrigine.backColor = m_requiredColor
    
    Me.txtVersionFR.backColor = m_normalColor
    Me.txtLogo.backColor = m_normalColor
    Me.txtImg1.backColor = m_normalColor
    Me.txtImg2.backColor = m_normalColor
    Me.txtImg3.backColor = m_normalColor
    Me.txtImg4.backColor = m_normalColor
    Me.txtImg5.backColor = m_normalColor
    Me.txtCommentaireFrame.backColor = m_normalColor
    On Error GoTo 0
End Sub

Private Sub ReinitialiserStyleChamps()
    On Error Resume Next
    Me.cmbThemeFrame.backColor = m_normalColor
    Me.cmbStatutFrame.backColor = m_normalColor
    Me.txtNum.backColor = m_normalColor
    Me.txtNom.backColor = m_normalColor
    Me.txtOrigine.backColor = m_normalColor
    Me.txtVersionFR.backColor = m_normalColor
    Me.txtLogo.backColor = m_normalColor
    Me.txtImg1.backColor = m_normalColor
    Me.txtImg2.backColor = m_normalColor
    Me.txtImg3.backColor = m_normalColor
    Me.txtImg4.backColor = m_normalColor
    Me.txtImg5.backColor = m_normalColor
    Me.txtCommentaireFrame.backColor = m_normalColor
    On Error GoTo 0
End Sub

Private Sub btnAjouter_Click()
    Call MasquerFenetresTemporaires
    Me.frmConfirmation.Visible = False
    Me.frmOptions.Visible = False
    On Error Resume Next
    If Not Me.frmNouvelleFigurine.Controls("lblMessageFrame") Is Nothing Then Me.frmNouvelleFigurine.Controls("lblMessageFrame").Visible = False
    On Error GoTo 0
    
    isEditMode = False
    With Me.frmNouvelleFigurine
        .Visible = True
        .Left = (Me.InsideWidth - .Width) / 2
        .Top = (Me.InsideHeight - .Height) / 2
        .ZOrder 0
    End With

    If Not m_layoutButtonsBuilt Then
        Call BuildDynamicLayoutButtons
        m_layoutButtonsBuilt = True
    End If
    
    Me.cmbThemeFrame.listIndex = 0: Me.cmbStatutFrame.listIndex = 0
    Me.txtNum.Value = "": Me.txtNom.Value = "": Me.txtOrigine.Value = ""
    Me.txtVersionFR.Value = "": Me.txtLogo.Value = "": Me.txtImg1.Value = "": Me.txtImg2.Value = ""
    Me.txtImg3.Value = "": Me.txtImg4.Value = "": Me.txtImg5.Value = ""
    Me.txtCommentaireFrame.Text = ""
    
    ' Reset étoile par défaut (Img 3 ou 1 selon préférence)
    m_StarImageIndex = 1 ' On met 1 par défaut pour l'ajout
    Call UpdateStarVisuals
    
    Call AppliquerStyleChampsRequis
    Call A_Layout_Button_Was_Clicked(m_figImgDefautLayout)
End Sub

Private Sub btnModifier_Click()
    Call MasquerFenetresTemporaires
    Me.frmConfirmation.Visible = False
    Me.frmOptions.Visible = False
    If currentRow < 2 Or ws Is Nothing Then Exit Sub
    
    isEditMode = True
    With Me.frmNouvelleFigurine
        .Visible = True
        .Left = (Me.InsideWidth - .Width) / 2
        .Top = (Me.InsideHeight - .Height) / 2
        .ZOrder 0
    End With

    If Not m_layoutButtonsBuilt Then
        Call BuildDynamicLayoutButtons
        m_layoutButtonsBuilt = True
    End If

    Me.cmbThemeFrame.Value = ws.Name: Me.cmbStatutFrame.Value = ws.Cells(currentRow, 13).Value
    Me.txtNum.Value = ws.Cells(currentRow, 2).Value
    Me.txtNom.Value = ws.Cells(currentRow, 3).Value: Me.txtOrigine.Value = ws.Cells(currentRow, 4).Value
    Me.txtVersionFR.Value = ws.Cells(currentRow, 5).Value
    Me.txtLogo.Value = ws.Cells(currentRow, 6).Value
    Me.txtImg1.Value = ws.Cells(currentRow, 7).Value: Me.txtImg2.Value = ws.Cells(currentRow, 8).Value
    Me.txtImg3.Value = ws.Cells(currentRow, 9).Value: Me.txtImg4.Value = ws.Cells(currentRow, 10).Value
    Me.txtImg5.Value = ws.Cells(currentRow, 11).Value
    Me.txtCommentaireFrame.Text = ws.Cells(currentRow, 12).Value
    
    ' On met à jour l'étoile chargée depuis LoadFigurine
    Call UpdateStarVisuals
    
    Call AppliquerStyleChampsRequis
    Dim layout As String
    layout = ws.Cells(currentRow, 14).Value
    If layout = "" Then layout = m_figImgDefautLayout
    Call A_Layout_Button_Was_Clicked(layout)
End Sub

Private Sub btnValider_Click()
    ' Vérifications
    If Me.cmbThemeFrame.listIndex <= 0 Then Call ShowFrameMessage("ERR_THEME"): Exit Sub
    If Trim(Me.txtNum.Value) = "" Then Call ShowFrameMessage("ERR_NUMERO"): Exit Sub
    If Trim(Me.txtNom.Value) = "" Then Call ShowFrameMessage("ERR_NOM"): Exit Sub
    If Trim(Me.txtOrigine.Value) = "" Then Call ShowFrameMessage("ERR_ORIGINE"): Exit Sub
    If Me.cmbStatutFrame.listIndex <= 0 Then Call ShowFrameMessage("ERR_STATUT"): Exit Sub
    If Left(Trim(Me.txtNum.Value), 1) <> "#" Then Me.txtNum.Value = "#" & Trim(Me.txtNum.Value)
    
    ' Image pour confirmation (On prend la Star si possible)
    Dim imgPath As String
    Dim ctrlName As String
    
    If m_StarImageIndex = 0 Then ctrlName = "txtLogo" Else ctrlName = "txtImg" & m_StarImageIndex
    On Error Resume Next
    imgPath = Me.frmNouvelleFigurine.Controls(ctrlName).Value
    On Error GoTo 0
    If imgPath = "" Then imgPath = Me.txtImg1.Value ' Fallback

    Dim msg As String, actionType As String, newName As String, oldName As String
    newName = UCase(Trim(Me.txtNom.Value))
    
    If isEditMode Then
        If Not ws Is Nothing And currentRow >= 2 Then oldName = UCase(Trim(ws.Cells(currentRow, 3).Value)) Else oldName = newName
        If oldName <> newName Then
            msg = "Voulez-vous RENOMMER cette figurine ?" & vbCrLf & "Ancien : " & oldName & vbCrLf & "Nouveau : " & newName
        Else
            msg = "Voulez-vous enregistrer les modifications pour :" & vbCrLf & newName & " ?"
        End If
        actionType = "SaveFigurine"
    Else
        msg = "Voulez-vous ajouter cette nouvelle figurine :" & vbCrLf & newName & " ?"
        actionType = "SaveFigurine"
    End If
    Call ShowConfirmation(msg, actionType, imgPath)
End Sub

Private Sub btnSupprimerFigurine_Click()
    If currentRow < 2 Or ws Is Nothing Then Exit Sub
    Dim nomFig As String: nomFig = ws.Cells(currentRow, 3).Value
    Dim rawImgName As String, fullImgPath As String
    
    ' On essaie de prendre l'image Star pour la suppression aussi
    If m_StarImageIndex = 0 Then rawImgName = ws.Cells(currentRow, 6).Value _
    Else rawImgName = ws.Cells(currentRow, m_StarImageIndex + 6).Value
    
    If rawImgName = "" Then rawImgName = ws.Cells(currentRow, 7).Value ' Fallback Img1

    If rawImgName <> "" Then
        If InStr(rawImgName, "\") > 0 Or InStr(rawImgName, "/") > 0 Then fullImgPath = rawImgName Else fullImgPath = ThisWorkbook.path & Application.PathSeparator & rawImgName
    Else
        fullImgPath = ""
    End If
    
    Dim msg As String
    msg = "Voulez-vous VRAIMENT supprimer :" & vbCrLf & UCase(nomFig) & vbCrLf & "Cette action est irréversible."
    Call ShowConfirmation(msg, "DeleteFigurine", fullImgPath)
End Sub

Public Sub ExecuteSaveFigurine()
    Dim targetRow As Long, ThemeName As String, statutChoisi As String, wsTarget As Worksheet
    Dim imgPath As String, wsLog As Worksheet
    Dim OldThemeName As String
    
    ThemeName = Me.cmbThemeFrame.Value
    statutChoisi = Me.cmbStatutFrame.Value
    
    On Error Resume Next
    Set wsTarget = ThisWorkbook.Sheets(ThemeName)
    On Error GoTo 0
    
    If wsTarget Is Nothing Then
        MsgBox "Erreur critique : L'onglet thème '" & ThemeName & "' n'existe pas.", vbCritical
        Exit Sub
    End If
    
    ' --- GESTION INTELLIGENTE MODIFICATION / DÉPLACEMENT ---
    Dim MovingSheet As Boolean
    MovingSheet = False
    
    If isEditMode Then
        ' Si on est en édition, on vérifie si on a changé de thème (déplacement)
        If Not ws Is Nothing Then
            If ws.Name <> ThemeName Then
                MovingSheet = True ' On change de feuille !
            End If
        End If
        
        If MovingSheet Then
            ' Si on change de feuille, on ajoute une NOUVELLE ligne dans la cible
            targetRow = wsTarget.Cells(wsTarget.Rows.count, "A").End(xlUp).Row + 1
        Else
            ' Sinon on écrase la ligne actuelle
            targetRow = currentRow
        End If
    Else
        ' Mode Ajout : Nouvelle ligne
        targetRow = wsTarget.Cells(wsTarget.Rows.count, "A").End(xlUp).Row + 1
    End If

    ' --- ÉCRITURE DES DONNÉES ---
    With wsTarget
        .Cells(targetRow, 1).Value = ThemeName
        .Cells(targetRow, 2).Value = Me.txtNum.Value
        .Cells(targetRow, 3).Value = Me.txtNom.Value
        .Cells(targetRow, 4).Value = Me.txtOrigine.Value
        .Cells(targetRow, 5).Value = Me.txtVersionFR.Value
        .Cells(targetRow, 6).Value = Me.txtLogo.Value
        .Cells(targetRow, 7).Value = Me.txtImg1.Value
        .Cells(targetRow, 8).Value = Me.txtImg2.Value
        .Cells(targetRow, 9).Value = Me.txtImg3.Value
        .Cells(targetRow, 10).Value = Me.txtImg4.Value
        .Cells(targetRow, 11).Value = Me.txtImg5.Value
        .Cells(targetRow, 12).Value = Me.txtCommentaireFrame.Text
        .Cells(targetRow, 13).Value = statutChoisi
        .Cells(targetRow, 14).Value = m_currentLayoutName
        .Cells(targetRow, 15).Value = m_StarImageIndex
    End With
    
    ' --- NETTOYAGE SI DÉPLACEMENT (On supprime l'ancienne) ---
    If MovingSheet Then
        Application.EnableEvents = False
        ws.Rows(currentRow).Delete
        Application.EnableEvents = True
    End If
    
    ' --- LOG ---
    On Error Resume Next
    Set wsLog = ThisWorkbook.Sheets("z_Log")
    If Not wsLog Is Nothing Then
        wsLog.Rows(2).Insert Shift:=xlDown
        wsLog.Cells(2, 1).Value = Now()
        wsLog.Cells(2, 2).Value = ThemeName
        wsLog.Cells(2, 3).Value = Me.txtNom.Value
        If m_StarImageIndex = 0 Then imgPath = Me.txtLogo.Value Else imgPath = Me.Controls("txtImg" & m_StarImageIndex).Value
        wsLog.Cells(2, 4).Value = imgPath
    End If
    On Error GoTo 0
    
    ' --- FIN ---
    Call ShowFrameMessage("SUCCES")
    Me.frmNouvelleFigurine.Visible = False
    Call ReinitialiserStyleChamps
    isEditMode = False
    
    ' Rechargement intelligent
    If ThemeName <> cmbTheme.Value Or MovingSheet Then
        Call RefreshApplication ' On recharge tout si on a changé de thème
    Else
        Call LoadFigurines ' Sinon on recharge juste la liste
        ' On essaie de retrouver notre figurine
        Dim i As Long
        Dim searchStr As String: searchStr = Me.txtNum.Value & " - " & Me.txtNom.Value
        For i = 0 To cmbFigurine.ListCount - 1
            If cmbFigurine.List(i) = searchStr Then
                cmbFigurine.listIndex = i
                Exit For
            End If
        Next i
    End If
End Sub

Private Sub btnAnnuler_Click()
    Me.frmNouvelleFigurine.Visible = False
    Call ReinitialiserStyleChamps
End Sub

Private Sub ShowFrameMessage(ByVal key As String)
    Dim lblMsg As MSForms.Label, msgTextColor As Long, msgBackColor As Long
    On Error Resume Next: Set lblMsg = Me.frmNouvelleFigurine.Controls("lblMessageFrame"): On Error GoTo 0
    If lblMsg Is Nothing Then
        Set lblMsg = Me.frmNouvelleFigurine.Controls.Add("Forms.Label.1", "lblMessageFrame")
        With lblMsg: .Visible = True: .Left = 10: .Top = Me.frmNouvelleFigurine.Height - 30: .Width = Me.frmNouvelleFigurine.Width - 20: .Height = 20: .Font.Bold = True: .FontSize = 10: .TextAlign = 2: End With
    End If
    Call GetMessageColor(key, msgTextColor, msgBackColor, Me.frmNouvelleFigurine.backColor)
    With lblMsg
        .Caption = GetSetting(key, "H")
        .ForeColor = msgTextColor
        .backColor = msgBackColor
        .BackStyle = IIf(.backColor = Me.frmNouvelleFigurine.backColor, 0, 1)
        .Visible = True
    End With
End Sub

' ====================================================================
' GESTION IMAGE STAR (VISUEL & LOGIQUE)
' ====================================================================
Private Sub UpdateStarVisuals()
    Dim i As Integer
    Dim lblName As String, txtName As String
    Dim lbl As Control, txt As Control
    On Error Resume Next
    For i = 0 To 5
        lblName = "lblStar" & i
        If i = 0 Then txtName = "txtLogo" Else txtName = "txtImg" & i
        Set lbl = Me.frmNouvelleFigurine.Controls(lblName)
        Set txt = Me.frmNouvelleFigurine.Controls(txtName)
        If Not lbl Is Nothing And Not txt Is Nothing Then
            If txt.Visible Then
                lbl.Visible = True
                If i = m_StarImageIndex Then
                    lbl.Caption = ChrW(9733) ' ?
                    lbl.ForeColor = RGB(255, 215, 0) ' OR
                    lbl.Font.size = 18
                Else
                    lbl.Caption = ChrW(9734) ' ?
                    lbl.ForeColor = RGB(180, 180, 180) ' GRIS
                    lbl.Font.size = 14
                End If
            Else
                lbl.Visible = False
            End If
        End If
    Next i
    On Error GoTo 0
End Sub

' --- INIT AU DEMARRAGE ---
Private Sub SetupStarLabels()
    Dim i As Integer
    Dim lblName As String
    Dim lbl As Control
    On Error Resume Next
    For i = 0 To 5
        lblName = "lblStar" & i
        Set lbl = Me.frmNouvelleFigurine.Controls(lblName)
        If Not lbl Is Nothing Then
            With lbl
                .Caption = ChrW(9734)
                .Font.Name = "Segoe UI Symbol"
                .Font.size = 14
                .ForeColor = RGB(200, 200, 200)
                .BackStyle = 0
                .MousePointer = 99
                .MouseIcon = LoadPicture("")
            End With
        End If
    Next i
    On Error GoTo 0
End Sub

' --- EVENEMENTS CLIC ---
Private Sub lblStar0_Click(): m_StarImageIndex = 0: UpdateStarVisuals: End Sub
Private Sub lblStar1_Click(): m_StarImageIndex = 1: UpdateStarVisuals: End Sub
Private Sub lblStar2_Click(): m_StarImageIndex = 2: UpdateStarVisuals: End Sub
Private Sub lblStar3_Click(): m_StarImageIndex = 3: UpdateStarVisuals: End Sub
Private Sub lblStar4_Click(): m_StarImageIndex = 4: UpdateStarVisuals: End Sub
Private Sub lblStar5_Click(): m_StarImageIndex = 5: UpdateStarVisuals: End Sub




' ====================================================================
' PROCÉDURE MANQUANTE : SUPPRESSION D'UNE FIGURINE
' ====================================================================
Private Sub ExecuteDeleteFigurine()
    ' 1. Sécurité : Vérifie qu'on a bien une figurine sélectionnée
    If currentRow < 2 Or ws Is Nothing Then Exit Sub

    Dim nomFig As String
    nomFig = ws.Cells(currentRow, 3).Value ' On récupère le nom pour le journal

    On Error GoTo DeleteError
    Application.ScreenUpdating = False
    
    ' 2. Suppression de la ligne dans Excel
    ws.Rows(currentRow).Delete
    
    Application.ScreenUpdating = True

    ' 3. Historique (Log)
    Call mod_Journaling.EcrireLog("ExecuteDeleteFigurine", "Suppression de : " & nomFig, "WARNING")

    ' 4. Message de confirmation discret
    Call ShowFrameMessage("SUCCES")
    
    ' 5. Mise à jour de l'interface
    ' On recharge la liste pour faire disparaître l'élément supprimé
    Call LoadFigurines
    
    ' On vide l'affichage ou on sélectionne le premier élément restant
    If cmbFigurine.ListCount > 0 Then
        cmbFigurine.listIndex = 0
    Else
        Call ViderInterfaceComplete
    End If
    
    ' 6. On ferme le mode édition
    Me.frmNouvelleFigurine.Visible = False
    isEditMode = False
    
    Exit Sub

DeleteError:
    Application.ScreenUpdating = True
    MsgBox "Erreur lors de la suppression : " & Err.Description, vbCritical
End Sub

' ====================================================================
' SECTION 10: GESTION DES CHEMINS & PARCOURIR (OPTIMISÉE)
' ====================================================================

' --------------------------------------------------------------------
' 1. MOTEUR CENTRAL (VERSION AUTOMATIQUE - SANS QUESTION)
' --------------------------------------------------------------------
' --------------------------------------------------------------------
' 1. MOTEUR CENTRAL (CORRIGÉ : FORCE LE DOSSIER "Themes")
' --------------------------------------------------------------------
Private Sub ParcourirImage(txtControl As MSForms.TextBox)
    Dim fd As FileDialog
    Dim fichierChoisi As String
    Dim dossierRacine As String
    Dim dossierMaster As String
    Dim nomTheme As String
    Dim nomFigurine As String
    Dim nomFichierFinal As String
    Dim sep As String
    Dim dossierCible As String
    Dim dossierFinal As String
    
    sep = Application.PathSeparator
    dossierRacine = ThisWorkbook.path & sep
    
    ' Le dossier maître obligatoire
    dossierMaster = "Themes"
    
    ' 1. Récupération et Nettoyage du Thème
    nomTheme = Me.cmbThemeFrame.Value
    If nomTheme = "" Or nomTheme = "Choisir un thème" Then nomTheme = "Divers"
    nomTheme = CleanFolderName(nomTheme)
    
    ' 2. Récupération et Nettoyage du Nom de la Figurine
    nomFigurine = CleanFolderName(Me.txtNom.Value)
    
    ' SÉCURITÉ : Nom obligatoire
    If nomFigurine = "" Then
        MsgBox "Veuillez saisir le 'Nom' de la figurine avant de choisir une image." & vbCrLf & _
               "Cela permet de créer le dossier de rangement correctement.", vbExclamation
        Me.txtNom.SetFocus
        Exit Sub
    End If
    
    ' Fenêtre de sélection
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Sélectionner une image"
        .Filters.Clear
        .Filters.Add "Images", "*.jpg; *.jpeg; *.png; *.bmp; *.gif; *.webp; *.heic"
        .AllowMultiSelect = False
        
        If .Show = -1 Then
            fichierChoisi = .SelectedItems(1)
            
            ' Préparation du chemin final ABSOLU : Excel \ Themes \ Sport \ Zidane
            dossierFinal = dossierRacine & dossierMaster & sep & nomTheme & sep & nomFigurine
            
            ' A. L'image est-elle DÉJÀ dans le bon sous-dossier ?
            If InStr(1, fichierChoisi, dossierFinal, vbTextCompare) = 1 Then
                 ' Oui : On garde le chemin relatif (ex: Themes\Sport\Zidane\img.jpg)
                 txtControl.Value = Replace(fichierChoisi, dossierRacine, "")
            Else
                ' B. L'image est ailleurs -> CONVERSION ET RANGEMENT
                
                Me.MousePointer = fmMousePointerHourGlass
                
                ' 1. Création dossier Maître "Themes" (si inexistant)
                Call mod_Outils_Image.VerifierEtCreerDossier(dossierRacine & dossierMaster)
                
                ' 2. Création dossier Thème "Themes\Sport" (si inexistant)
                Call mod_Outils_Image.VerifierEtCreerDossier(dossierRacine & dossierMaster & sep & nomTheme)
                
                ' 3. Création sous-dossier Figurine "Themes\Sport\Zidane" (si inexistant)
                dossierCible = dossierFinal & sep
                Call mod_Outils_Image.VerifierEtCreerDossier(dossierCible)
                
                ' 4. Conversion dans le sous-dossier final
                nomFichierFinal = mod_Outils_Image.ConvertirUneImageDirecte(fichierChoisi, dossierCible)
                
                ' 5. Résultat
                If nomFichierFinal <> "" Then
                    ' Succès : On stocke le chemin relatif complet
                    ' Résultat : Themes \ Sport \ Zidane \ Image.jpg
                    txtControl.Value = dossierMaster & sep & nomTheme & sep & nomFigurine & sep & nomFichierFinal
                Else
                    ' Échec : On garde l'original
                    txtControl.Value = fichierChoisi
                End If
                
                Me.MousePointer = fmMousePointerDefault
            End If
        End If
    End With
End Sub

' Petit nettoyage de texte pour les dossiers
Private Function CleanFolderName(ByVal s As String) As String
    Dim invalid As String, i As Long
    invalid = "\/:*?""<>|"
    For i = 1 To Len(invalid)
        s = Replace(s, Mid(invalid, i, 1), "-")
    Next i
    CleanFolderName = Trim(s)
End Function

' --------------------------------------------------------------------
' 2. LES 6 BOUTONS (Ils sont tout petits maintenant, c'est normal !)
' --------------------------------------------------------------------
Private Sub btnParcourirLogo_Click(): ParcourirImage Me.txtLogo: End Sub
Private Sub btnParcourirImg1_Click(): ParcourirImage Me.txtImg1: End Sub
Private Sub btnParcourirImg2_Click(): ParcourirImage Me.txtImg2: End Sub
Private Sub btnParcourirImg3_Click(): ParcourirImage Me.txtImg3: End Sub
Private Sub btnParcourirImg4_Click(): ParcourirImage Me.txtImg4: End Sub
Private Sub btnParcourirImg5_Click(): ParcourirImage Me.txtImg5: End Sub

' --------------------------------------------------------------------
' 3. GESTION DES MINIATURES (Pour voir l'image quand le lien change)
' --------------------------------------------------------------------
Private Sub SmartPreviewResize(imgControl As MSForms.Image, imgPath As String)
    On Error Resume Next
    Dim pic As StdPicture
    Set pic = LoadPicture(imgPath)
    
    If pic Is Nothing Or Err.Number <> 0 Then
        imgControl.Picture = Nothing
        imgControl.Visible = False
        Exit Sub
    End If
    
    Dim ratio As Double
    If pic.Width = 0 Then ratio = 1 Else ratio = pic.Height / pic.Width
    
    ' Taille fixe de la prévisualisation (35 pixels de haut)
    Const FIXED_HEIGHT As Long = 35
    imgControl.Height = FIXED_HEIGHT
    imgControl.Width = FIXED_HEIGHT / ratio
    
    ' Limite largeur
    If imgControl.Width > 80 Then imgControl.Width = 50
    
    imgControl.Picture = pic
    imgControl.PictureSizeMode = fmPictureSizeModeZoom
    imgControl.BackStyle = fmBackStyleTransparent
    imgControl.Visible = True
    On Error GoTo 0
End Sub

' --------------------------------------------------------------------
' 4. DÉCLENCHEURS DES MINIATURES (Dès que le texte change)
' --------------------------------------------------------------------
Private Sub txtLogo_Change()
    If Trim(Me.txtLogo.Text) = "" Then Me.imgPreviewLogo.Visible = False Else Call SmartPreviewResize(Me.imgPreviewLogo, ThisWorkbook.path & Application.PathSeparator & Replace(Me.txtLogo.Text, "/", Application.PathSeparator))
End Sub
Private Sub txtImg1_Change()
    If Trim(Me.txtImg1.Text) = "" Then Me.imgPreviewImg1.Visible = False Else Call SmartPreviewResize(Me.imgPreviewImg1, ThisWorkbook.path & Application.PathSeparator & Replace(Me.txtImg1.Text, "/", Application.PathSeparator))
End Sub
Private Sub txtImg2_Change()
    If Trim(Me.txtImg2.Text) = "" Then Me.imgPreviewImg2.Visible = False Else Call SmartPreviewResize(Me.imgPreviewImg2, ThisWorkbook.path & Application.PathSeparator & Replace(Me.txtImg2.Text, "/", Application.PathSeparator))
End Sub
Private Sub txtImg3_Change()
    If Trim(Me.txtImg3.Text) = "" Then Me.imgPreviewImg3.Visible = False Else Call SmartPreviewResize(Me.imgPreviewImg3, ThisWorkbook.path & Application.PathSeparator & Replace(Me.txtImg3.Text, "/", Application.PathSeparator))
End Sub
Private Sub txtImg4_Change()
    If Trim(Me.txtImg4.Text) = "" Then Me.imgPreviewImg4.Visible = False Else Call SmartPreviewResize(Me.imgPreviewImg4, ThisWorkbook.path & Application.PathSeparator & Replace(Me.txtImg4.Text, "/", Application.PathSeparator))
End Sub
Private Sub txtImg5_Change()
    If Trim(Me.txtImg5.Text) = "" Then Me.imgPreviewImg5.Visible = False Else Call SmartPreviewResize(Me.imgPreviewImg5, ThisWorkbook.path & Application.PathSeparator & Replace(Me.txtImg5.Text, "/", Application.PathSeparator))
End Sub

' --------------------------------------------------------------------
' VARIANTE : PARCOURIR POUR L'ÉDITEUR DE THÈMES (AUTO)
' --------------------------------------------------------------------
Private Sub ParcourirThemeImage(txtControl As MSForms.TextBox)
    Dim fd As FileDialog
    Dim fichierChoisi As String
    Dim dossierRacine As String
    Dim nomThemeEnCours As String
    Dim nomFichierFinal As String
    Dim sep As String
    Dim dossierCible As String
    Dim dossierFinal As String
    
    sep = Application.PathSeparator
    dossierRacine = ThisWorkbook.path & sep
    
    ' 1. On récupère le nom du thème qu'on est en train de créer/modifier
    nomThemeEnCours = CleanFolderName(Me.txtThemeName.Text)
    
    ' Si l'utilisateur n'a pas encore mis de nom, on met dans un dossier générique
    If nomThemeEnCours = "" Then nomThemeEnCours = "_NouveauxThemes"
    
    ' 2. On décide de ranger les images de boutons dans un sous-dossier propre
    ' pour ne pas polluer la racine. Ex: "DossierExcel\_Themes\StarWars\"
    Dim dossierStockageThemes As String
    dossierStockageThemes = "_Themes"
    
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Sélectionner une image pour le bouton"
        .Filters.Clear
        .Filters.Add "Images", "*.jpg; *.jpeg; *.png; *.bmp; *.gif; *.webp; *.heic"
        .AllowMultiSelect = False
        
        If .Show = -1 Then
            fichierChoisi = .SelectedItems(1)
            
            ' Préparation des chemins : Racine \ _Themes \ NomDuTheme \
            dossierFinal = dossierRacine & dossierStockageThemes & sep & nomThemeEnCours
            
            ' A. Déjà au bon endroit ?
            If InStr(1, fichierChoisi, dossierFinal, vbTextCompare) = 1 Then
                 txtControl.Value = Replace(fichierChoisi, dossierRacine, "")
            Else
                ' B. Conversion Automatique
                Me.MousePointer = fmMousePointerHourGlass
                
                ' Création du dossier "_Themes" puis du dossier du thème
                dossierCible = dossierFinal & sep
                Call mod_Outils_Image.VerifierEtCreerDossier(dossierRacine & dossierStockageThemes) ' Crée _Themes
                Call mod_Outils_Image.VerifierEtCreerDossier(dossierCible) ' Crée _Themes\NomTheme
                
                ' Conversion
                nomFichierFinal = mod_Outils_Image.ConvertirUneImageDirecte(fichierChoisi, dossierCible)
                
                If nomFichierFinal <> "" Then
                    ' Succès : Chemin relatif (ex: _Themes\StarWars\bouton_off.jpg)
                    txtControl.Value = dossierStockageThemes & sep & nomThemeEnCours & sep & nomFichierFinal
                Else
                    txtControl.Value = fichierChoisi
                End If
                
                Me.MousePointer = fmMousePointerDefault
            End If
            
            ' Petit bonus : Mise à jour immédiate de la prévisualisation dans l'éditeur
            If txtControl.Name = "txtThemeImgOff" Then
                SmartPreviewResize Me.imgPreviewOff, ThisWorkbook.path & sep & txtControl.Value
            ElseIf txtControl.Name = "txtThemeImgOn" Then
                SmartPreviewResize Me.imgPreviewOn, ThisWorkbook.path & sep & txtControl.Value
            End If
            
        End If
    End With
End Sub

' ====================================================================
' SECTION 11: ÉVÉNEMENTS DIVERS ET FERMETURE
' ====================================================================

' ### MODIFIÉ : "Call HideAllPopups" a été supprimé ###


Private Sub UserForm_Click()
    On Error Resume Next

    ' CAS 1 : Fermer les listes de recherche si elles sont visibles
    If Me.lstFigurines.Visible Or Me.lstResultats.Visible Then
        Me.txtFiltreCle.Text = ""
        MasquerFenetresTemporaires
        Me.txtFiltreCle.SetFocus
    End If

    ' CAS 2 : Fermer le cadre des statistiques si présent et visible
    If ControlExists("frmStatistiques") Then
        If Me.frmStatistiques.Visible Then
            Call btnFermerStats_Click
        End If
    End If

    On Error GoTo 0
End Sub


Private Sub btnFermer_Click()
    On Error Resume Next
    If Not Me.frmNouvelleFigurine.Controls("lblMessageFrame") Is Nothing Then Me.frmNouvelleFigurine.Controls("lblMessageFrame").Visible = False
    On Error GoTo 0
    SaveCurrentFigurine
    ThisWorkbook.Save
    Call mod_Journaling.EcrireLog("btnFermer", "Fermeture normale de l'application.", "INFO")
    Unload Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    Dim btn As Object
    If Not m_ThemeButtons Is Nothing Then
        For Each btn In m_ThemeButtons
            Set btn = Nothing
        Next btn
    End If
    Set m_ThemeButtons = Nothing
    Set m_colorPalette = Nothing
End Sub

' Procédures Vides
Private Sub TextBox2_Change(): End Sub
Private Sub Frame1_Click(): End Sub
Private Sub btnEnregistrer_Click(): End Sub

' ====================================================================================
' SECTION 12: BOUTONS THEMES (ELASTIQUE + GESTION TEXTE LONG)
' ====================================================================================

Private Sub BuildDynamicThemeButtons()
    Dim wsParam As Worksheet
    Dim basePath As String
    Dim i As Long, lastRow As Long
    Dim buttonName As String, pathOff As String
    Dim cont As MSForms.Frame
    Dim newImg As MSForms.Image, newLbl As MSForms.Label
    Dim btn As clsThemeButton
    
    ' Une seule liste pour tout le monde
    Dim globalQueue As Collection
    Dim buttonInfo As Object
    
    ' --- CONFIGURATION ---
    Const MAX_SIZE As Long = 58     ' Taille maximale
    Const MIN_SIZE As Long = 30     ' Taille minimale
    Const MARGIN_X As Long = 5      ' Marges gauche/droite
    Const PADDING_X As Long = 4     ' Espace entre boutons
    Const MARGIN_Y As Long = 6      ' Marge du haut
    
    Dim calculatedSize As Long      ' Taille du bouton (Image)
    Dim baseFontSize As Double      ' Taille de base de la police
    Dim finalFontSize As Double     ' Taille finale ajustée par mot
    
    Dim xPos As Long, startX As Long
    Dim TotalAvailableWidth As Long
    Dim TotalItems As Long
    
    Dim ctrlCounter As Long
    
    On Error GoTo ErrorHandler
    
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    Set cont = Me.Frame_ThemeContainer
    basePath = ThisWorkbook.path & Application.PathSeparator
    
    Set m_ThemeButtons = New Collection
    Set globalQueue = New Collection
    
    ' 1. CADRE FIXE
    cont.Width = 1000
    cont.ScrollBars = fmScrollBarsNone
    
    ' 2. CHARGEMENT UNIFIÉ
    ' A. Thèmes (Col A)
    lastRow = wsParam.Cells(wsParam.Rows.count, "A").End(xlUp).Row
    For i = 2 To lastRow
        buttonName = Trim(wsParam.Cells(i, "A").Value)
        If buttonName <> "" Then
            Set buttonInfo = CreateObject("Scripting.Dictionary")
            buttonInfo.Add "Name", buttonName
            buttonInfo.Add "ImgOff", Trim(wsParam.Cells(i, "B").Value)
            globalQueue.Add buttonInfo
        End If
    Next i
    
    ' B. Options (Col M)
    lastRow = wsParam.Cells(wsParam.Rows.count, "M").End(xlUp).Row
    For i = 2 To lastRow
        buttonName = Trim(wsParam.Cells(i, "M").Value)
        If buttonName <> "" Then
            Set buttonInfo = CreateObject("Scripting.Dictionary")
            buttonInfo.Add "Name", buttonName
            buttonInfo.Add "ImgOff", Trim(wsParam.Cells(i, "N").Value)
            globalQueue.Add buttonInfo
        End If
    Next i
    
    TotalItems = globalQueue.count
    If TotalItems = 0 Then Exit Sub
    
    ' ---------------------------------------------------------
    ' 3. CALCUL MATHÉMATIQUE DE LA TAILLE DU BOUTON
    ' ---------------------------------------------------------
    
    TotalAvailableWidth = cont.InsideWidth - (MARGIN_X * 2)
    
    Dim rawSize As Double
    Dim totalSpacing As Long
    
    totalSpacing = (TotalItems - 1) * PADDING_X
    rawSize = (TotalAvailableWidth - totalSpacing) / TotalItems
    
    ' Limites
    If rawSize >= MAX_SIZE Then
        calculatedSize = MAX_SIZE
    ElseIf rawSize < MIN_SIZE Then
        calculatedSize = MIN_SIZE
    Else
        calculatedSize = Int(rawSize)
    End If
    
    ' ---------------------------------------------------------
    ' 3 BIS. DÉFINITION DE LA POLICE DE BASE
    ' ---------------------------------------------------------
    
    Select Case calculatedSize
        Case Is >= 50: baseFontSize = m_lblFontSize    ' Standard (ex: 10)
        Case 42 To 49: baseFontSize = 9                ' Moyen
        Case 35 To 41: baseFontSize = 8                ' Petit
        Case Else:     baseFontSize = 7.5              ' Très petit
    End Select
    
    ' ---------------------------------------------------------
    ' 4. CALCUL DU CENTRAGE
    ' ---------------------------------------------------------
    
    Dim finalBlockWidth As Long
    finalBlockWidth = (TotalItems * calculatedSize) + ((TotalItems - 1) * PADDING_X)
    
    startX = (cont.InsideWidth - finalBlockWidth) / 2
    If startX < MARGIN_X Then startX = MARGIN_X
    
    ' ---------------------------------------------------------
    ' 5. DESSIN DES BOUTONS
    ' ---------------------------------------------------------
    
    xPos = startX
    ctrlCounter = 0
    
    For Each buttonInfo In globalQueue
        ctrlCounter = ctrlCounter + 1
        
        buttonName = buttonInfo("Name")
        pathOff = Replace(buttonInfo("ImgOff"), "/", Application.PathSeparator)
        pathOff = Replace(pathOff, "\", Application.PathSeparator)
        
        ' --- Image ---
        Set newImg = cont.Controls.Add("Forms.Image.1", "ThemeImg_" & ctrlCounter, True)
        With newImg
            .Left = xPos
            .Top = MARGIN_Y
            .Width = calculatedSize
            .Height = calculatedSize
            On Error Resume Next
            .Picture = LoadPicture(basePath & pathOff)
            If Err.Number <> 0 Then .Picture = LoadPicture(basePath & m_defaultImgPath)
            On Error GoTo 0
            .PictureSizeMode = fmPictureSizeModeZoom
            .SpecialEffect = fmSpecialEffectRaised
            .Tag = buttonName
        End With
        
        ' --- Label (GESTION DU TEXTE AMÉLIORÉE) ---
        
        ' Calcul spécifique pour ce mot : s'il est long, on réduit encore un peu la police
        finalFontSize = baseFontSize
        If Len(buttonName) > 9 And calculatedSize < 50 Then
            finalFontSize = finalFontSize - 1 ' Réduit de 1 pt si le mot est long (>9 lettres)
            If finalFontSize < 6 Then finalFontSize = 6
        End If
        
        Set newLbl = cont.Controls.Add("Forms.Label.1", "ThemeLbl_" & ctrlCounter, True)
        With newLbl
            .Caption = buttonName
            .Left = xPos - 2 ' Légère marge à gauche pour laisser respirer
            .Top = MARGIN_Y + calculatedSize + 2
            
            ' On permet au texte d'être un tout petit peu plus large que l'image (+4px)
            .Width = calculatedSize + 4
            
            ' On augmente la hauteur pour permettre 2 lignes si nécessaire
            .Height = m_lblHeight * 2
            
            .Visible = True
            .WordWrap = True ' Autorise le passage à la ligne au lieu de couper
            
            .Font.size = finalFontSize
            .Font.Bold = True
            .ForeColor = m_labelInactiveColor
            .BackStyle = fmBackStyleTransparent
            .TextAlign = fmTextAlignCenter
            .Tag = buttonName
        End With
        
        ' --- Classe ---
        Set btn = New clsThemeButton
        btn.Attach newImg, newLbl, buttonName, Me
        m_ThemeButtons.Add btn, "ThemeBtn_" & ctrlCounter
        
        xPos = xPos + calculatedSize + PADDING_X
        
    Next buttonInfo
    
    Exit Sub
    
ErrorHandler:
    Call ShowConfirmation("Erreur BuildButtons", "SimpleMessage", "")
End Sub


' ====================================================================================
' SECTION 12 BIS : LES FONCTIONS DE CLIC (A COLLER APRES BUILDDYNAMICTHEMEBUTTONS)
' ====================================================================================

Public Sub A_Button_Was_Clicked(ThemeName As String)
    Call HideAllPopups
    Call UpdateAllButtonVisuals(ThemeName)
    
    If IsTheme(ThemeName) Then
        Call LoadTheme(ThemeName)
    Else
        If LCase(ThemeName) = "options" Then Call PrepareThemeEditor
    End If
End Sub

Private Sub UpdateAllButtonVisuals(ActiveThemeName As String)
    Dim ctrl As MSForms.Control
    Dim basePath As String: basePath = ThisWorkbook.path & Application.PathSeparator
    Dim themePath As String
    
    On Error Resume Next
    For Each ctrl In Me.Frame_ThemeContainer.Controls
        If TypeName(ctrl) = "Image" Then
            Dim img As MSForms.Image: Set img = ctrl
            Dim currentButtonName As String: currentButtonName = img.Tag
            Err.Clear
            If currentButtonName = ActiveThemeName Then
                themePath = GetThemePath(currentButtonName, "ON")
                img.SpecialEffect = fmSpecialEffectSunken
                img.Picture = LoadPicture(basePath & themePath)
                If Err.Number <> 0 Then
                    themePath = GetThemePath(currentButtonName, "OFF")
                    img.Picture = LoadPicture(basePath & themePath)
                End If
            Else
                themePath = GetThemePath(currentButtonName, "OFF")
                img.SpecialEffect = fmSpecialEffectRaised
                img.Picture = LoadPicture(basePath & themePath)
            End If
            If Err.Number <> 0 Then img.Picture = LoadPicture(basePath & m_defaultImgPath)
            
        ElseIf TypeName(ctrl) = "Label" Then
            Dim lbl As MSForms.Label: Set lbl = ctrl
            If lbl.Tag = ActiveThemeName Then
                lbl.ForeColor = m_labelActiveColor
                lbl.Font.Bold = False
                lbl.Font.size = m_lblFontSize
            Else
                lbl.ForeColor = m_labelInactiveColor
                lbl.Font.Bold = True
                lbl.Font.size = m_lblFontSize
            End If
        End If
    Next ctrl
    On Error GoTo 0
    Me.Repaint
End Sub
' ====================================================================
' SECTION 13: PROCÉDURE UTILITAIRE DE THÈME
' ====================================================================

Private Sub LoadTheme(ByVal ThemeName As String)
    Dim i As Long
    For i = 0 To Me.cmbTheme.ListCount - 1
        If LCase(Trim(Me.cmbTheme.List(i))) = LCase(Trim(ThemeName)) Then
            Me.cmbTheme.listIndex = i
            Exit Sub
        End If
    Next i
End Sub


' ====================================================================
' SECTION 14: GESTIONNAIRE DE THÈMES (VERSION PREMIUM DYNAMIQUE)
' ====================================================================

Private Sub ApplyOptionsStyling()
    On Error Resume Next
    ' --- Titre ---
    With Me.lblOptionsTitle.Font
        .size = m_optTitleSize
        .Bold = m_optTitleBold
    End With
    Me.lblOptionsTitle.ForeColor = m_optTitleColor
    Me.lblOptionsTitle.BackStyle = fmBackStyleTransparent

    ' --- Labels ---
    Dim lbls As Variant
    lbls = Array(Me.lblOptionsNom, Me.lblOptionsOff, Me.lblOptionsOn, Me.lblColorMain, Me.lblColorFigurine, Me.lblColorOptions)
    Dim lbl As Variant
    For Each lbl In lbls
        With lbl
            .Font.size = m_optLabelSize
            .Font.Bold = m_optLabelBold
            .ForeColor = m_optLabelColor
            .BackStyle = fmBackStyleTransparent
        End With
    Next lbl

    ' --- Boutons principaux ---
    Dim btns As Variant
    btns = Array(Me.btnAjouterTheme, Me.btnModifierTheme, Me.btnCancelTheme, Me.btnNewTheme, Me.btnSupprimerTheme)
    Dim btn As Variant
    For Each btn In btns
        With btn
            .Font.size = m_optBtnSize
            .Font.Bold = m_optBtnBold
            .ForeColor = m_optBtnFG
        End With
    Next btn

    ' --- Boutons supplémentaires ---
    If ControlExists("btnRangerFeuilles") Then
        With Me.btnRangerFeuilles
            .Font.size = m_optBtnSize
            .Font.Bold = m_optBtnBold
            .ForeColor = m_optBtnFG
        End With
    End If
    If ControlExists("btnExportHTML") Then
        With Me.btnExportHTML
            .Font.size = m_optBtnSize
            .Font.Bold = m_optBtnBold
            .ForeColor = m_optBtnFG
        End With
    End If
    If ControlExists("btnExportPDF") Then
        With Me.btnExportPDF
            .Font.size = m_optBtnSize
            .Font.Bold = m_optBtnBold
            .ForeColor = m_optBtnFG
        End With
    End If

    ' =========================================================
    ' >>> AJOUT : STYLE POUR LES BOUTONS CONVERTISSEUR <<<
    ' =========================================================
    If ControlExists("btnOptConvertirStd") Then
        With Me.btnOptConvertirStd
            .Font.size = m_optBtnSize
            .Font.Bold = m_optBtnBold
            .ForeColor = m_optBtnFG
        End With
    End If
    
    If ControlExists("btnOptConvertirRogner") Then
        With Me.btnOptConvertirRogner
            .Font.size = m_optBtnSize
            .Font.Bold = m_optBtnBold
            .ForeColor = m_optBtnFG
        End With
    End If
    ' =========================================================

    ' --- Boutons "Parcourir" ---
    With Me.btnBrowseOff.Font
        .size = m_optBtnSmallSize
        .Bold = m_optBtnSmallBold
    End With
    With Me.btnBrowseOn.Font
        .size = m_optBtnSmallSize
        .Bold = m_optBtnSmallBold
    End With

    ' --- Boutons de confirmation ---
    If ControlExists("frmConfirmation") Then
        With Me.btnConfirmYes
            .Font.size = m_optBtnSize
            .Font.Bold = m_optBtnBold
            .ForeColor = m_optBtnFG
        End With
        With Me.btnConfirmNo
            .Font.size = m_optBtnSize
            .Font.Bold = m_optBtnBold
            .ForeColor = m_optBtnFG
        End With
        
        ' Style du message d'alerte
        If ControlExists("lblConfirmMessage") Then
            Me.lblConfirmMessage.Font.Bold = True
            Me.lblConfirmMessage.Font.size = 10
            Me.lblConfirmMessage.ForeColor = RGB(139, 0, 0) ' Rouge foncé
            Me.lblConfirmMessage.TextAlign = fmTextAlignCenter
        End If
    End If

    On Error GoTo 0
End Sub
Private Sub PrepareThemeEditor()
    Dim wsParam As Worksheet, i As Long, ThemeName As String
    Dim HexMain As String, HexFig As String, HexOpt As String
    
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    If wsParam Is Nothing Then Exit Sub

    Call ApplyOptionsStyling
    m_isEditorUpdating = True

    ' --- Remplir ComboBox thème (Code existant) ---
    Me.cmbThemeSelect.Clear
    Me.cmbThemeSelect.AddItem "--- Choisir un thème à modifier ---"
    Dim lastRow As Long: lastRow = wsParam.Cells(wsParam.Rows.count, "A").End(xlUp).Row
    For i = 2 To lastRow
        ThemeName = Trim(wsParam.Cells(i, "A").Value)
        If ThemeName <> "" Then Me.cmbThemeSelect.AddItem ThemeName
    Next i

    ' --- ComboBox export (Code existant) ---
    If ControlExists("cmbExportTheme") Then
        Me.cmbExportTheme.Clear
        Me.cmbExportTheme.AddItem "Exporter TOUS les thèmes"
        For i = 2 To lastRow
            ThemeName = Trim(wsParam.Cells(i, "A").Value)
            If ThemeName <> "" Then Me.cmbExportTheme.AddItem ThemeName
        Next i
        Me.cmbExportTheme.listIndex = 0
    End If

    ' >>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>
    ' >>> ICI : ON BRANCHE LE CHARGEMENT DES TYPES !!! >>>
    Call LoadCollectionTypes
    ' >>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>

    ' --- Couleurs (Code existant) ---
    Call PopulateColorComboBoxes
    
    HexMain = LoadColorMemory("PRINCIPAL")
    HexFig = LoadColorMemory("FIGURINE")
    HexOpt = LoadColorMemory("OPTIONS")
    
    If HexMain <> "" Then Me.cmbColorMain.Value = GetKeyFromValue(m_colorPalette, HexMain)
    If HexFig <> "" Then Me.cmbColorFigurine.Value = GetKeyFromValue(m_colorPalette, HexFig)
    If HexOpt <> "" Then Me.cmbColorOptions.Value = GetKeyFromValue(m_colorPalette, HexOpt)

    m_isEditorUpdating = False
    Call btnNewTheme_Click
    
    ' --- Centrage ---
    With Me.frmOptions
        .Left = (Me.InsideWidth - .Width) / 2
        .Top = (Me.InsideHeight - .Height) / 2
        .Visible = True
    End With
End Sub

Private Sub cmbThemeSelect_Change()
    If m_isEditorUpdating Then Exit Sub
    If Me.cmbThemeSelect.listIndex <= 0 Then
        Call btnNewTheme_Click
    Else
        Dim ThemeName As String: ThemeName = Me.cmbThemeSelect.Value
        themeEditRow = FindThemeRow(ThemeName)
        If themeEditRow = -1 Then Exit Sub

        Me.txtThemeName.Text = ThemeName
        Me.txtThemeImgOff.Text = GetThemePath(ThemeName, "OFF")
        Me.txtThemeImgOn.Text = GetThemePath(ThemeName, "ON")
        
        ' Gestion des boutons : Mode Modification
        Me.btnAjouterTheme.Enabled = False
        Me.btnModifierTheme.Enabled = True
        Me.btnSupprimerTheme.Enabled = True
        
        Call ShowOptionsInfo("OPT_MSG_EDIT", ThemeName)
        Me.txtThemeName.backColor = m_normalColor
        Me.txtThemeImgOff.backColor = m_normalColor
        Me.txtThemeImgOn.backColor = m_normalColor
    End If
End Sub

Private Sub btnNewTheme_Click()
    themeEditRow = -1
    m_isEditorUpdating = True
    If Me.cmbThemeSelect.ListCount > 0 Then Me.cmbThemeSelect.listIndex = 0
    m_isEditorUpdating = False
    
    Me.txtThemeName.Text = ""
    Me.txtThemeImgOff.Text = ""
    Me.txtThemeImgOn.Text = ""
    Me.imgPreviewOff.Picture = Nothing
    Me.imgPreviewOn.Picture = Nothing
    
    ' Gestion des boutons : Mode Ajout
    Me.btnAjouterTheme.Enabled = True
    Me.btnModifierTheme.Enabled = False
    Me.btnSupprimerTheme.Enabled = False
    
    Call ShowOptionsInfo("OPT_MSG_ADD")
    Me.txtThemeName.backColor = m_requiredColor
    Me.txtThemeImgOff.backColor = m_normalColor
    Me.txtThemeImgOn.backColor = m_normalColor
End Sub

Private Sub btnCancelTheme_Click()
    ' 1. On cache la fenêtre d'options
    Me.frmOptions.Visible = False
    
    ' 2. On nettoie les champs (esthétique)
    If ControlExists("lblOptionsMessage") Then Me.lblOptionsMessage.Visible = False
    Me.txtThemeName.backColor = m_normalColor
    Me.txtThemeImgOff.backColor = m_normalColor
    Me.txtThemeImgOn.backColor = m_normalColor
    
    ' 3. CORRECTION MAJEURE ICI :
    ' On ne force plus "m_bgColorMain" partout.
    ' On demande au moteur de recharger les 3 couleurs distinctes (AJ, AK, AL)
    Call AppliquerCouleursGlobales
    
    ' 4. On rafraîchit les boutons du menu
    Call UpdateAllButtonVisuals(cmbTheme.Value)
End Sub

Private Sub btnAjouterTheme_Click()
    Dim wsParam As Worksheet, ThemeName As String, nextRow As Long
    ThemeName = Trim(Me.txtThemeName.Text)
    
    ' Vérifications
    If ThemeName = "" Then Call ShowOptionsError("ERR_THEME_NOM"): Me.txtThemeName.SetFocus: Exit Sub
    If Len(ThemeName) > 31 Then Call ShowOptionsError("ERR_THEME_LONG"): Me.txtThemeName.SetFocus: Exit Sub
    If ContainsInvalidChars(ThemeName) Then Call ShowOptionsError("ERR_THEME_CHARS"): Me.txtThemeName.SetFocus: Exit Sub
    If FindThemeRow(ThemeName) <> -1 Then Call ShowOptionsError("ERR_THEME_EXIST"): Exit Sub

    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    nextRow = wsParam.Cells(wsParam.Rows.count, "A").End(xlUp).Row + 1
    
    ' Écriture
    wsParam.Cells(nextRow, "A").Value = ThemeName
    wsParam.Cells(nextRow, "B").Value = Me.txtThemeImgOff.Text
    wsParam.Cells(nextRow, "C").Value = Me.txtThemeImgOn.Text
    
    ' Création
    Call CreateNewThemeSheet(ThemeName)
    Call RefreshApplication
    
    If ControlExists("lblOptionsMessage") Then Me.lblOptionsMessage.Visible = False
    Me.txtThemeName.backColor = m_normalColor
    Me.txtThemeImgOff.backColor = m_normalColor
    Me.txtThemeImgOn.backColor = m_normalColor
    Me.frmOptions.Visible = False
    
    Call mod_Journaling.EcrireLog("btnAjouterTheme", "Nouveau thème créé : " & ThemeName, "INFO")
End Sub

' ### BOUTON MODIFIER AVEC VALIDATION ###
Private Sub btnModifierTheme_Click()
    Dim wsParam As Worksheet
    Dim ThemeName As String, existingRow As Long, OldThemeName As String
    
    ThemeName = Trim(Me.txtThemeName.Text)
    
    ' 1. Vérifications de base
    If ThemeName = "" Then Call ShowOptionsError("ERR_THEME_NOM"): Me.txtThemeName.SetFocus: Exit Sub
    If Len(ThemeName) > 31 Then Call ShowOptionsError("ERR_THEME_LONG"): Me.txtThemeName.SetFocus: Exit Sub
    If ContainsInvalidChars(ThemeName) Then Call ShowOptionsError("ERR_THEME_CHARS"): Me.txtThemeName.SetFocus: Exit Sub
    If themeEditRow = -1 Then Call ShowOptionsError("ERR_THEME_SELECT"): Exit Sub
    
    ' 2. Vérifier doublons
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    existingRow = FindThemeRow(ThemeName)
    If existingRow <> -1 And existingRow <> themeEditRow Then Call ShowOptionsError("ERR_THEME_EXIST"): Exit Sub
    
    ' 3. APPEL DU CADRE DE CONFIRMATION
    Dim msg As String
    msg = "Voulez-vous vraiment RENOMMER ce thème ?" & vbCrLf & vbCrLf & _
          "Ancien nom : " & Me.cmbThemeSelect.Value & vbCrLf & _
          "Nouveau nom : " & ThemeName
          
    Call ShowConfirmation(msg, "ModifyTheme", ThemeName)
End Sub

' ### BOUTON SUPPRIMER AVEC VALIDATION ###
Private Sub btnSupprimerTheme_Click()
    Dim wsParam As Worksheet, ThemeName As String, themeCount As Long, msg As String
    
    If Me.cmbThemeSelect.listIndex <= 0 Or themeEditRow = -1 Then Call ShowOptionsError("ERR_THEME_SELECT"): Exit Sub
    
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    ThemeName = Me.cmbThemeSelect.Value
    
    ' 1. Vérifier qu'on ne supprime pas le dernier thème
    themeCount = wsParam.Cells(wsParam.Rows.count, "A").End(xlUp).Row - 1
    If themeCount <= 1 Then Call ShowOptionsError("ERR_THEME_LAST"): Exit Sub
    
    ' 2. DEMANDE DE CONFIRMATION
    msg = "Voulez-vous VRAIMENT SUPPRIMER le thème '" & ThemeName & "' ?" & vbCrLf & vbCrLf & _
          "ATTENTION : Cette action est irréversible !"
          
    Call ShowConfirmation(msg, "DeleteTheme", ThemeName)
End Sub

Private Sub btnBrowseOff_Click(): Call ParcourirThemeImage(Me.txtThemeImgOff): End Sub
Private Sub btnBrowseOn_Click(): Call ParcourirThemeImage(Me.txtThemeImgOn): End Sub
' =====================================================================
' FENÊTRE DE CONFIRMATION (NETTOYÉE : GESTION STYLE 100% EXTERNE)
' =====================================================================
Private Sub ShowConfirmation(ByVal Message As String, ByVal Action As String, ByVal data As String)
    ' --- CONSTANTES ---
    Const LBL_WIDTH As Long = 280
    Const PADDING_TOP As Long = 15
    Const GAP_TEXT_BTN As Long = 15
    Const MARGIN_BOTTOM As Long = 15
    
    Dim newHeight As Long
    Dim imgPath As String
    Dim btnTopPos As Long
    
    m_confirmAction = Action
    m_confirmData = data
    
    If Not ControlExists("frmConfirmation") Then Exit Sub

    ' 1. Largeur Fixe
    Me.frmConfirmation.Width = LBL_WIDTH + 40
    
    ' 2. Configuration du Texte (Sans toucher au style de fond)
    With Me.lblConfirmMessage
        .Width = LBL_WIDTH
        .Caption = Message
        .Font.size = 10
        .Font.Bold = True
        .TextAlign = fmTextAlignCenter
        
        ' On laisse le moteur (Section 24) gérer .BackStyle et .ForeColor
        ' On force juste la couleur spécifique Vert/Rouge ici car c'est logique métier
        If Action = "SimpleMessage" Or Action = "SaveFigurine" Or Action = "BackupSuccess" Then
            .ForeColor = RGB(0, 100, 0)
        Else
            .ForeColor = RGB(139, 0, 0)
        End If
        
        .AutoSize = False
        .AutoSize = True
        .Left = (Me.frmConfirmation.InsideWidth - .Width) / 2
    End With

    ' 3. Gestion Image
    Dim topPosition As Long
    topPosition = PADDING_TOP
    
    If ControlExists("imgConfirmTheme") Then
        imgPath = ""
        If Action = "DeleteTheme" Or Action = "ModifyTheme" Then
            imgPath = GetThemePath(data, "OFF")
            If imgPath <> "" Then imgPath = ThisWorkbook.path & Application.PathSeparator & imgPath
        ElseIf Action = "DeleteFigurine" Or Action = "SaveFigurine" Or Action = "BackupSuccess" Then
            imgPath = data
        End If
        
        Me.imgConfirmTheme.Picture = Nothing
        If imgPath <> "" Then
            On Error Resume Next
            Set Me.imgConfirmTheme.Picture = LoadImageWithFallback(imgPath)
            On Error GoTo 0
        End If
        
        If Not Me.imgConfirmTheme.Picture Is Nothing Then
            With Me.imgConfirmTheme
                .Visible = True
                .PictureSizeMode = 3
                .BorderStyle = 0: .SpecialEffect = 0: .BackStyle = 0
                .Width = 100: .Height = 100
                .Left = (Me.frmConfirmation.InsideWidth - .Width) / 2
                .Top = topPosition
            End With
            topPosition = topPosition + 100 + 10
            Me.lblConfirmMessage.Top = topPosition
        Else
            Me.imgConfirmTheme.Visible = False
            Me.lblConfirmMessage.Top = topPosition
        End If
    Else
        Me.lblConfirmMessage.Top = topPosition
    End If
    
    ' 4. Calcul Hauteur
    btnTopPos = Me.lblConfirmMessage.Top + Me.lblConfirmMessage.Height + GAP_TEXT_BTN
    newHeight = btnTopPos + Me.btnConfirmYes.Height + MARGIN_BOTTOM
    
    ' 5. Placement Boutons & Fenêtre
    With Me.frmConfirmation
        .Height = newHeight
        .Left = (Me.InsideWidth - .Width) / 2
        .Top = (Me.InsideHeight - .Height) / 2
        
        Dim btnWidth As Long: btnWidth = Me.btnConfirmYes.Width
        
        If Action = "SimpleMessage" Or Action = "BackupSuccess" Then
            Me.btnConfirmNo.Visible = False
            Me.btnConfirmYes.Visible = True
            Me.btnConfirmYes.Caption = "OK"
            Me.btnConfirmYes.Left = (.InsideWidth - btnWidth) / 2
        Else
            Dim btnPadding As Long: btnPadding = 20
            Dim btnStartX As Long: btnStartX = (.InsideWidth - (btnWidth * 2 + btnPadding)) / 2
            Me.btnConfirmNo.Visible = True
            Me.btnConfirmYes.Visible = True
            Me.btnConfirmYes.Caption = "Oui"
            Me.btnConfirmYes.Left = btnStartX
            Me.btnConfirmNo.Left = btnStartX + btnWidth + btnPadding
        End If
        
        Me.btnConfirmYes.Top = btnTopPos
        Me.btnConfirmNo.Top = btnTopPos
        
        ' 6. APPLICATION DU STYLE (LA CLÉ EST ICI !)
        ' On appelle le moteur JUSTE AVANT d'afficher
        Call AppliquerCouleursGlobales
        
        .Visible = True
        .ZOrder 0
    End With
End Sub
   

' --- ACTIONS DES BOUTONS DU CADRE ---

Private Sub btnConfirmNo_Click()
    Me.frmConfirmation.Visible = False
    m_confirmAction = ""
    m_confirmData = ""
    Me.imgConfirmTheme.Picture = Nothing
End Sub

Private Sub btnConfirmYes_Click()
    Me.frmConfirmation.Visible = False
    
    Select Case m_confirmAction
        Case "DeleteTheme": Call ExecuteDeleteTheme(m_confirmData)
        Case "ModifyTheme": Call ExecuteModifyTheme(m_confirmData)
        Case "SortAllSheets": Call ExecuteSortAllSheets
        Case "SaveFigurine": Call ExecuteSaveFigurine
        Case "DeleteFigurine": Call ExecuteDeleteFigurine
        
        ' >>> AJOUTER ICI <<<
        Case "SimpleMessage", "BackupSuccess"
            ' Ne rien faire, juste fermer la fenêtre (c'est déjà fait au début)
        ' >>> FIN <<<
            
    End Select
    
    m_confirmAction = ""
    m_confirmData = ""
    If ControlExists("imgConfirmTheme") Then Me.imgConfirmTheme.Picture = Nothing
End Sub

' --- LOGIQUE DE SUPPRESSION (AVEC ARCHIVAGE DOSSIER) ---
Private Sub ExecuteDeleteTheme(ByVal ThemeName As String)
    Dim wsParam As Worksheet
    
    If ThemeName = "" Or themeEditRow = -1 Then Exit Sub
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    
    On Error GoTo DeleteError
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    ' =========================================================
    ' 1. ARCHIVER LE DOSSIER PHYSIQUE (AVANT DE TOUT CASSER)
    ' =========================================================
    Call ArchiverDossierTheme(ThemeName)
    ' =========================================================
    
    ' 2. Supprimer l'onglet Excel
    On Error Resume Next
    ThisWorkbook.Sheets(ThemeName).Delete
    On Error GoTo DeleteError
    
    ' 3. Supprimer l'entrée dans Paramètres (Cellules A:C uniquement)
    wsParam.Range("A" & themeEditRow & ":C" & themeEditRow).Delete Shift:=xlUp
    
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    
    If ControlExists("lblOptionsMessage") Then Me.lblOptionsMessage.Visible = False
    Me.frmOptions.Visible = False
    
    ' 4. Rafraîchir l'interface
    Call RefreshApplication
    
    Dim msgTextColor As Long, msgBackColor As Long
    Call GetMessageColor("SUCCES_RECH", msgTextColor, msgBackColor)
    
    ' Petit message adapté
    Dim msgFin As String
    msgFin = "Thème supprimé." & vbCrLf & "Dossier déplacé dans 'Archives'."
    Call PositionnerEtAfficherMessageNumero(msgFin, msgTextColor, msgBackColor)
    Call mod_Journaling.EcrireLog("ExecuteDeleteTheme", "Thème supprimé et archivé : " & ThemeName, "WARNING")
    Exit Sub

DeleteError:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Call mod_Journaling.EcrireLog("ExecuteDeleteTheme", "ERREUR CRITIQUE lors de la suppression : " & Err.Description, "ERREUR")
    Call ShowOptionsError("ERR_TRI")
End Sub

' --- LOGIQUE DE MODIFICATION ---
Private Sub ExecuteModifyTheme(ByVal newName As String)
    Dim wsParam As Worksheet
    Dim oldName As String
    
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    oldName = wsParam.Cells(themeEditRow, "A").Value
    
    On Error GoTo ModifyError
    Application.ScreenUpdating = False
    
    ' 1. Renommer l'onglet
    If oldName <> newName Then
        ThisWorkbook.Sheets(oldName).Name = newName
    End If
    
    ' 2. Mettre à jour Paramètres
    wsParam.Cells(themeEditRow, "A").Value = newName
    wsParam.Cells(themeEditRow, "B").Value = Me.txtThemeImgOff.Text
    wsParam.Cells(themeEditRow, "C").Value = Me.txtThemeImgOn.Text
    
    Application.ScreenUpdating = True
    
    Me.frmOptions.Visible = False
    Call RefreshApplication
    Call ShowOptionsInfo("OPT_MSG_SORT_OK")
    Call mod_Journaling.EcrireLog("ExecuteModifyTheme", "Thème renommé. Ancien : " & oldName & " -> Nouveau : " & newName, "INFO")
    Exit Sub
    
ModifyError:
    Application.ScreenUpdating = True
    Call ShowOptionsError("ERR_SHEET_RENAME")
End Sub

' --- AUTRES BOUTONS ---
Private Sub btnValiderCouleurs_Click()
    ' On force un rafraîchissement global pour être sûr
    Call AppliquerCouleursGlobales
    
    ' On utilise la belle fenêtre au lieu de MsgBox
    Call ShowConfirmation("Vos préférences de couleurs ont été sauvegardées et appliquées avec succès !", "SimpleMessage", "")
End Sub

Private Sub btnRangerFeuilles_Click()
    Dim msg As String
    msg = "Voulez-vous trier toutes les feuilles de données par ordre alphabétique ?" & vbCrLf & "Cette opération peut prendre quelques secondes."
    Call ShowConfirmation(msg, "SortAllSheets", "")
End Sub

Private Sub ExecuteSortAllSheets()
    Dim ws As Worksheet, sheetList As Collection, i As Long
    On Error GoTo SortError
    Application.ScreenUpdating = False
    Set sheetList = New Collection
    For Each ws In ThisWorkbook.Sheets
        If ws.Name <> "Paramètres" And ws.Name <> "Accueil" And ws.Name <> "Donne" And ws.Name <> "z_Log" And ws.Name <> "z_ChartData" Then
            sheetList.Add ws.Name
        End If
    Next ws
    Dim swapped As Boolean, j As Long, tmpName As String
    Dim arr() As String
    ReDim arr(1 To sheetList.count)
    For i = 1 To sheetList.count: arr(i) = sheetList(i): Next i
    
    For i = 1 To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If UCase(arr(i)) > UCase(arr(j)) Then
                tmpName = arr(i)
                arr(i) = arr(j)
                arr(j) = tmpName
            End If
        Next j
    Next i
    
    For i = 1 To UBound(arr)
        ThisWorkbook.Sheets(arr(i)).Move After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.count)
    Next i
    Application.ScreenUpdating = True
    Call ShowOptionsInfo("OPT_MSG_SORT_OK")
    Call mod_Journaling.EcrireLog("ExecuteSortAllSheets", "Toutes les feuilles ont été triées alphabétiquement.", "INFO")
    Exit Sub
SortError:
    Application.ScreenUpdating = True
    Call ShowOptionsError("ERR_TRI")
    
End Sub

' --- GESTION COULEURS ---
Private Sub cmbColorMain_Change()
    If m_isEditorUpdating Then Exit Sub
    Dim hexC As String
    If m_colorPalette.Exists(Me.cmbColorMain.Value) Then
        hexC = m_colorPalette(Me.cmbColorMain.Value)
        Call SaveColorMemory("PRINCIPAL", hexC) ' Écrit en AJ2
        Call AppliquerCouleursGlobales
    End If
End Sub

Private Sub cmbColorFigurine_Change()
    If m_isEditorUpdating Then Exit Sub
    Dim hexC As String
    If m_colorPalette.Exists(Me.cmbColorFigurine.Value) Then
        hexC = m_colorPalette(Me.cmbColorFigurine.Value)
        Call SaveColorMemory("FIGURINE", hexC) ' Écrit en AK2
        Call AppliquerCouleursGlobales
    End If
End Sub

Private Sub cmbColorOptions_Change()
    If m_isEditorUpdating Then Exit Sub
    Dim hexC As String
    If m_colorPalette.Exists(Me.cmbColorOptions.Value) Then
        hexC = m_colorPalette(Me.cmbColorOptions.Value)
        Call SaveColorMemory("OPTIONS", hexC) ' Écrit en AL2
        Call AppliquerCouleursGlobales
    End If
End Sub

' --- HELPERS MESSAGES ---
Private Sub ShowOptionsInfo(ByVal key As String, Optional ByVal param As String = "")
    Dim lblMsg As MSForms.Label, msgTextColor As Long, msgBackColor As Long, msgText As String
    On Error Resume Next: Set lblMsg = Me.frmOptions.Controls("lblOptionsMessage"): On Error GoTo 0
    If lblMsg Is Nothing Then Exit Sub
    msgText = GetSetting(key, "H")
    If param <> "" Then msgText = Replace(msgText, "X", param): msgText = Replace(msgText, "[Liste]", param)
    Call GetMessageColor(key, msgTextColor, msgBackColor, m_bgColorOptions)
    With lblMsg
        .Caption = msgText: .ForeColor = msgTextColor: .backColor = msgBackColor
        If .backColor = m_bgColorOptions Then .BackStyle = fmBackStyleTransparent Else .BackStyle = fmBackStyleOpaque
        .Visible = True
    End With
End Sub

Private Sub ShowOptionsError(ByVal key As String)
    Dim lblMsg As MSForms.Label, msgTextColor As Long, msgBackColor As Long
    On Error Resume Next: Set lblMsg = Me.frmOptions.Controls("lblOptionsMessage"): On Error GoTo 0
    If lblMsg Is Nothing Then Exit Sub
    Call GetMessageColor(key, msgTextColor, msgBackColor, m_bgColorOptions)
    With lblMsg
        .Caption = GetSetting(key, "H"): .ForeColor = msgTextColor: .backColor = msgBackColor
        If .backColor = m_bgColorOptions Then .BackStyle = fmBackStyleTransparent Else .BackStyle = fmBackStyleOpaque
        .Visible = True
    End With
End Sub

' ====================================================================
' >>> AJOUT : DÉCLENCHEURS DES BOUTONS DE CONVERSION D'IMAGES <<<
' (Nécessite le Module: mod_Outils_Image)
' ====================================================================

Private Sub btnOptConvertirStd_Click()
    Dim nbImages As Long
    
    ' Petit message d'attente dans la barre du bas (Optionnel)
    Call ShowOptionsInfo("OPT_MSG_EXPORTING", "Images")
    Me.Repaint

    On Error Resume Next
    nbImages = mod_Outils_Image.Convertir_Standard()
    
    ' On cache le message d'attente
    Me.lblOptionsMessage.Visible = False

    If Err.Number <> 0 Then
        Call ShowOptionsError("ERR_EXPORT")
    Else
        If nbImages > 0 Then
            ' LANCEMENT DE LA BELLE FENÊTRE DE CONFIRMATION
            Call ShowConfirmation("Conversion terminée avec succès !" & vbCrLf & vbCrLf & nbImages & " image(s) traitée(s).", "SimpleMessage", "")
        End If
    End If
    On Error GoTo 0
End Sub

Private Sub btnOptConvertirRogner_Click()
    Dim nbImages As Long
    
    Call ShowOptionsInfo("OPT_MSG_EXPORTING", "Images (Rognage)")
    Me.Repaint

    On Error Resume Next
    nbImages = mod_Outils_Image.Convertir_Rogner()
    
    Me.lblOptionsMessage.Visible = False

    If Err.Number <> 0 Then
        Call ShowOptionsError("ERR_EXPORT")
    Else
        If nbImages > 0 Then
            ' LANCEMENT DE LA BELLE FENÊTRE DE CONFIRMATION
            Call ShowConfirmation("Conversion et Rognage terminés !" & vbCrLf & vbCrLf & nbImages & " image(s) traitée(s).", "SimpleMessage", "")
        End If
    End If
    On Error GoTo 0
End Sub
' --- CHARGEMENT DE LA LISTE DES TYPES DEPUIS EXCEL (COLONNE AU) ---
Private Sub LoadCollectionTypes()
    Dim wsParam As Worksheet
    Dim lastRow As Long, i As Long
    Dim currentType As String
    
    On Error Resume Next
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    If wsParam Is Nothing Then Exit Sub
    
    ' 1. On vide la liste
    Me.cmbCollectionType.Clear
    
    ' 2. On lit la colonne AU (là où tu as collé la grande liste)
    lastRow = wsParam.Cells(wsParam.Rows.count, "AU").End(xlUp).Row
    
    For i = 2 To lastRow
        If Trim(wsParam.Cells(i, "AU").Value) <> "" Then
            Me.cmbCollectionType.AddItem Trim(wsParam.Cells(i, "AU").Value)
        End If
    Next i
    
    ' 3. On sélectionne le type actuel (stocké en AT2)
    currentType = Trim(wsParam.Range("AT2").Value)
    Me.cmbCollectionType.Value = currentType
    On Error GoTo 0
End Sub
' --- CHANGEMENT DYNAMIQUE DU TYPE DE COLLECTION ---
Private Sub cmbCollectionType_Change()
    Dim wsParam As Worksheet
    
    ' Sécurité pour ne pas planter pendant le chargement
    If Me.cmbCollectionType.listIndex = -1 Then Exit Sub
    If m_isEditorUpdating Then Exit Sub ' Empêche la boucle si on est en train d'ouvrir
    
    On Error Resume Next
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    
    ' 1. On sauvegarde le choix en cellule AT2
    Application.EnableEvents = False
    wsParam.Range("AT2").Value = Me.cmbCollectionType.Value
    Application.EnableEvents = True
    
    ' 2. On applique immédiatement les nouveaux titres (Nom, Origine...)
    Call AppliquerDictionnaire
    
    ' 3. Petit effet visuel pour confirmer
    Me.cmbCollectionType.backColor = RGB(220, 255, 220) ' Vert pâle
    DoEvents
    
    ' 4. On remet la couleur normale après un court instant (Optionnel)
    Dim t As Double: t = Timer + 0.2
    Do While Timer < t: DoEvents: Loop
    Me.cmbCollectionType.backColor = RGB(255, 255, 255)
    
    On Error GoTo 0
End Sub


' ====================================================================
' SECTION 15: FONCTIONS MANQUANTES (RESTAURÉES) ET UTILITAIRES
' ====================================================================

Private Function FindThemeRow(ByVal ThemeName As String) As Long
    Dim wsParam As Worksheet
    Dim lastRow As Long
    Dim i As Long
    
    FindThemeRow = -1
    
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    lastRow = wsParam.Cells(wsParam.Rows.count, "A").End(xlUp).Row
    
    For i = 2 To lastRow
        If LCase(Trim(wsParam.Cells(i, "A").Value)) = LCase(Trim(ThemeName)) Then
            FindThemeRow = i
            Exit Function
        End If
    Next i
End Function

Private Sub CreateNewThemeSheet(ByVal newSheetName As String)
    Dim wsTemplate As Worksheet
    Dim wsNew As Worksheet
    Dim wsParam As Worksheet
    Dim firstThemeName As String
    Dim shp As Shape
    
    ' Variables pour la couleur (Palette)
    Dim valR As Long, valG As Long, valB As Long
    Dim choixCouleur As Integer
    
    ' 1. Récupération du nom du modèle
    firstThemeName = ThisWorkbook.Sheets("Paramètres").Cells(2, "A").Value
    
    If firstThemeName = "" Then
        MsgBox "Impossible de créer la feuille : Aucun thème modèle trouvé en A2.", vbCritical
        Exit Sub
    End If
    
    ' 2. Vérification de l'existence du modèle
    On Error Resume Next
    Set wsTemplate = ThisWorkbook.Sheets(firstThemeName)
    If wsTemplate Is Nothing Then
        MsgBox "Impossible de créer la feuille : La feuille modèle '" & firstThemeName & "' n'existe pas.", vbCritical
        Exit Sub
    End If
    On Error GoTo 0
    
    Application.ScreenUpdating = False
    
    ' 3. Copie de la feuille
    wsTemplate.Copy After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.count)
    Set wsNew = ActiveSheet
    
    ' 4. Renommage (Sécurisé)
    On Error Resume Next
    wsNew.Name = newSheetName
    
    If Err.Number <> 0 Then
        Application.DisplayAlerts = False
        wsNew.Delete
        Application.DisplayAlerts = True
        
        ' Correction suppression dans Paramètres (A:C seulement)
        Dim rLog As Long
        Set wsParam = ThisWorkbook.Sheets("Paramètres")
        rLog = wsParam.Cells(wsParam.Rows.count, "A").End(xlUp).Row
        If wsParam.Cells(rLog, "A").Value = newSheetName Then
             wsParam.Range("A" & rLog & ":C" & rLog).Delete Shift:=xlUp
        End If
        
        Application.ScreenUpdating = True
        MsgBox "Erreur : Impossible de nommer la feuille. Vérifiez le nom.", vbCritical
        Exit Sub
    End If
    On Error GoTo 0
    
    ' =========================================================
    ' 5. NETTOYAGE TOTAL
    ' =========================================================
    
    ' A. Vider le texte
    On Error Resume Next
    Dim lastRowData As Long
    lastRowData = wsNew.Cells(wsNew.Rows.count, "A").End(xlUp).Row
    If lastRowData >= 2 Then
        wsNew.Rows("2:" & wsNew.Rows.count).ClearContents
    End If
    On Error GoTo 0
    
    ' B. Supprimer les images
    For Each shp In wsNew.Shapes
        If shp.Type <> msoFormControl Then
             shp.Delete
        End If
    Next shp
    
    ' =========================================================
    ' 6. COULEUR : PALETTE PRÉDÉFINIE (Plus joli, moins de bleu)
    ' =========================================================
    Randomize
    choixCouleur = Int((16 * Rnd) + 1) ' Choix entre 1 et 16
    
    Select Case choixCouleur
        Case 1:  valR = 231: valG = 76:  valB = 60  ' Rouge Alizarin
        Case 2:  valR = 230: valG = 126: valB = 34  ' Orange Carotte
        Case 3:  valR = 241: valG = 196: valB = 15  ' Jaune Tournesol
        Case 4:  valR = 46:  valG = 204: valB = 113 ' Vert Émeraude
        Case 5:  valR = 26:  valG = 188: valB = 156 ' Turquoise
        Case 6:  valR = 155: valG = 89:  valB = 182 ' Violet Améthyste
        Case 7:  valR = 52:  valG = 73:  valB = 94  ' Gris Bleu Foncé
        Case 8:  valR = 243: valG = 156: valB = 18  ' Orange Orange
        Case 9:  valR = 211: valG = 84:  valB = 0   ' Rouille
        Case 10: valR = 192: valG = 57:  valB = 43  ' Rouge Grenade
        Case 11: valR = 142: valG = 68:  valB = 173 ' Violet Wisteria
        Case 12: valR = 39:  valG = 174: valB = 96  ' Vert Nephritis
        Case 13: valR = 22:  valG = 160: valB = 133 ' Vert Mer
        Case 14: valR = 127: valG = 140: valB = 141 ' Gris Asphalte
        Case 15: valR = 255: valG = 20:  valB = 147 ' Rose Profond
        Case 16: valR = 189: valG = 195: valB = 199 ' Argent
        Case Else: valR = 52: valG = 152: valB = 219 ' Bleu par défaut
    End Select
    
    ' A. Couleur Onglet
    On Error Resume Next
    wsNew.Tab.Color = RGB(valR, valG, valB)
    On Error GoTo 0
    
    ' B. Couleur Paramètres (Avec contraste texte blanc/noir)
    On Error Resume Next
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    Dim paramRow As Long
    paramRow = wsParam.Cells(wsParam.Rows.count, "A").End(xlUp).Row
    
    If wsParam.Cells(paramRow, "A").Value = newSheetName Then
        wsParam.Cells(paramRow, "A").Interior.Color = RGB(valR, valG, valB)
        If (valR + valG + valB) < 380 Then
            wsParam.Cells(paramRow, "A").Font.Color = RGB(255, 255, 255)
        Else
            wsParam.Cells(paramRow, "A").Font.Color = RGB(0, 0, 0)
        End If
    Else
        Dim i As Long
        For i = 2 To paramRow
            If wsParam.Cells(i, "A").Value = newSheetName Then
                wsParam.Cells(i, "A").Interior.Color = RGB(valR, valG, valB)
                If (valR + valG + valB) < 380 Then
                     wsParam.Cells(i, "A").Font.Color = RGB(255, 255, 255)
                Else
                     wsParam.Cells(i, "A").Font.Color = RGB(0, 0, 0)
                End If
                Exit For
            End If
        Next i
    End If
    On Error GoTo 0
    
    ' =========================================================
    ' 7. CRÉATION DU DOSSIER PHYSIQUE "Themes\NomTheme"
    ' =========================================================
    Dim pathThemes As String
    Dim pathNewTheme As String
    Dim sep As String
    sep = Application.PathSeparator
    
    ' Dossier principal "Themes"
    pathThemes = ThisWorkbook.path & sep & "Themes"
    Call mod_Outils_Image.VerifierEtCreerDossier(pathThemes)
    
    ' Sous-dossier
    pathNewTheme = pathThemes & sep & newSheetName
    Call mod_Outils_Image.VerifierEtCreerDossier(pathNewTheme)
    
    Application.ScreenUpdating = True
End Sub

Private Sub RefreshApplication()
    Dim wsParam As Worksheet
    Dim lastRowThemes As Long
    Dim i As Long
    Dim Theme As String
    
    ' NETTOYAGE ÉCRAN
    Call ViderCasesImages
    Me.lblNumero.Caption = ""
    Me.lblNom.Caption = ""
    Me.lblOrigine.Caption = ""
    Me.lblVersionFR.Caption = ""
    Me.txtCommentaire.Text = ""
    
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    lastRowThemes = wsParam.Cells(wsParam.Rows.count, "A").End(xlUp).Row
    
    cmbTheme.Clear
    cmbFiltreTheme.Clear
    cmbThemeFrame.Clear
    
    cmbFiltreTheme.AddItem GetSetting("THEME", "H")
    cmbThemeFrame.AddItem "Choisir un thème"
    
    For i = 2 To lastRowThemes
        Theme = Trim(wsParam.Cells(i, 1).Value)
        If Theme <> "" Then
            cmbTheme.AddItem Theme
            cmbFiltreTheme.AddItem Theme
            cmbThemeFrame.AddItem Theme
        End If
    Next i
    
    Dim tempColor As Long
   
    Me.backColor = m_bgColorMain
    If ControlExists("Frame_ThemeContainer") Then Me.Frame_ThemeContainer.backColor = m_bgColorMain
    If ControlExists("frmNouvelleFigurine") Then Me.frmNouvelleFigurine.backColor = m_bgColorFigurine
    If ControlExists("frmOptions") Then Me.frmOptions.backColor = m_bgColorOptions
    
    Dim ctrl As MSForms.Control
    On Error Resume Next
    For Each ctrl In Me.Frame_ThemeContainer.Controls
        Me.Frame_ThemeContainer.Controls.Remove ctrl.Name
    Next ctrl
    On Error GoTo 0
    Set m_ThemeButtons = Nothing
    
    Call BuildDynamicThemeButtons
    
    If ControlExists("Frame_ThemeContainer") Then Me.Frame_ThemeContainer.ZOrder 1
    
    If cmbTheme.ListCount > 0 Then cmbTheme.listIndex = 0
    If cmbFiltreTheme.ListCount > 0 Then cmbFiltreTheme.listIndex = 0
    If cmbThemeFrame.ListCount > 0 Then cmbThemeFrame.listIndex = 0
    
    If cmbTheme.ListCount > 0 Then
        Call A_Button_Was_Clicked(cmbTheme.Value)
    End If
End Sub

' --- HELPERS COULEURS ---
Private Sub LoadColorPalette()
    Set m_colorPalette = CreateObject("Scripting.Dictionary")
    Dim wsParam As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim colorName As String, colorHex As String
    
    On Error Resume Next
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    If wsParam Is Nothing Then Exit Sub
    On Error GoTo 0
    
    lastRow = wsParam.Cells(wsParam.Rows.count, "P").End(xlUp).Row
    For i = 2 To lastRow
        colorName = Trim(wsParam.Cells(i, "P").Value)
        colorHex = Trim(wsParam.Cells(i, "Q").Value)
        If colorName <> "" And colorHex <> "" Then
            If Not m_colorPalette.Exists(colorName) Then
                m_colorPalette.Add colorName, colorHex
            End If
        End If
    Next i
End Sub

Private Sub PopulateColorComboBoxes()
    Dim key As Variant
    Me.cmbColorMain.Clear
    Me.cmbColorFigurine.Clear
    Me.cmbColorOptions.Clear
    
    If m_colorPalette.count = 0 Then
        Me.cmbColorMain.AddItem "Aucune palette définie"
        Me.cmbColorFigurine.AddItem "Aucune palette définie"
        Me.cmbColorOptions.AddItem "Aucune palette définie"
    Else
        For Each key In m_colorPalette.Keys
            Me.cmbColorMain.AddItem key
            Me.cmbColorFigurine.AddItem key
            Me.cmbColorOptions.AddItem key
        Next key
    End If
End Sub

Private Sub SaveUserColors()
    Dim colorName As String, colorHex As String
    colorName = Me.cmbColorMain.Value
    If m_colorPalette.Exists(colorName) Then
        colorHex = m_colorPalette(colorName)
        Call SaveHexColor("UI_BG_MAIN", colorHex, "J")
    End If
    colorName = Me.cmbColorFigurine.Value
    If m_colorPalette.Exists(colorName) Then
        colorHex = m_colorPalette(colorName)
        Call SaveHexColor("UI_BG_FIGURINE", colorHex, "J")
    End If
    colorName = Me.cmbColorOptions.Value
    If m_colorPalette.Exists(colorName) Then
        colorHex = m_colorPalette(colorName)
        Call SaveHexColor("UI_BG_OPTIONS", colorHex, "J")
    End If
End Sub

Private Function GetHexColor(ByVal key As String, ByVal colLetter As String) As String
    GetHexColor = "#FFFFFF"
    GetHexColor = GetSetting(key, colLetter)
    If GetHexColor = "" Then GetHexColor = "#FFFFFF"
End Function

Private Sub SaveHexColor(ByVal key As String, ByVal hexValue As String, ByVal colLetter As String)
    Dim wsParam As Worksheet
    Dim lastRow As Long
    Dim i As Long
    On Error Resume Next
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    If wsParam Is Nothing Then Exit Sub
    On Error GoTo 0
    lastRow = wsParam.Cells(wsParam.Rows.count, "G").End(xlUp).Row
    For i = 1 To lastRow
        If UCase(Trim(wsParam.Cells(i, "G").Value)) = UCase(Trim(key)) Then
            wsParam.Cells(i, colLetter).Value = hexValue
            Exit Sub
        End If
    Next i
End Sub

' ====================================================================
' NOUVEAU HELPER : ARCHIVAGE DU DOSSIER THÈME (DANS Themes\Archives)
' ====================================================================
Private Sub ArchiverDossierTheme(ByVal ThemeName As String)
    Dim fso As Object
    Dim sourcePath As String
    Dim archiveRoot As String
    Dim destPath As String
    Dim sep As String
    
    sep = Application.PathSeparator
    
    ' 1. Chemin Source : DossierExcel\Themes\NomTheme
    sourcePath = ThisWorkbook.path & sep & "Themes" & sep & ThemeName
    
    ' 2. Chemin Archive : DossierExcel\Themes\Archives
    ' (On range les archives DANS le dossier Themes)
    archiveRoot = ThisWorkbook.path & sep & "Themes" & sep & "Archives"
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    ' Si le dossier du thème à supprimer n'existe pas, on sort
    If Not fso.FolderExists(sourcePath) Then
        Set fso = Nothing
        Exit Sub
    End If
    
    ' Si le dossier "Themes\Archives" n'existe pas, on le crée
    If Not fso.FolderExists(archiveRoot) Then
        On Error Resume Next
        fso.CreateFolder archiveRoot
        On Error GoTo 0
    End If
    
    ' 3. Définir le nom de destination (Avec DATE et HEURE)
    ' Ex: Themes\Archives\StarWars_ARCHIVE_2023-10-27_10-30-00
    Dim timestamp As String
    timestamp = Format(Now, "yyyy-mm-dd_hh-mm-ss")
    destPath = archiveRoot & sep & ThemeName & "_ARCHIVE_" & timestamp
    
    ' 4. Déplacer le dossier
    On Error Resume Next
    fso.MoveFolder sourcePath, destPath
    On Error GoTo 0
    
    Set fso = Nothing
End Sub

' ====================================================================
' SECTION 16: EXPORT HTML ET PDF (Complet & Corrigé)
' ====================================================================

' --- 1. ÉVÉNEMENT POUR L'EXPORT HTML ---
Private Sub btnExportHTML_Click()
    Dim exportPath As String
    Dim startTime As Double
    Dim themeToExport As String
    Dim themeDisplayName As String
    Dim timeTaken As String

    startTime = Timer

    ' Vérifie que le ComboBox existe
    If Not ControlExists("cmbExportTheme") Then
        MsgBox "Erreur : Le ComboBox 'cmbExportTheme' est manquant.", vbCritical
        Exit Sub
    End If

    ' Détermine le mode d’export
    If Me.cmbExportTheme.listIndex > 0 Then
        themeToExport = Me.cmbExportTheme.Value
        themeDisplayName = "Thème '" & themeToExport & "'"
        exportPath = ThisWorkbook.path & Application.PathSeparator & "Export_" & themeToExport & ".html"
    Else
        themeToExport = ""
        themeDisplayName = "Tous les thèmes"
        exportPath = ThisWorkbook.path & Application.PathSeparator & "MaCollection_Tous.html"
    End If

    Call ShowOptionsInfo("OPT_MSG_EXPORTING", themeDisplayName)
    Me.Repaint
    DoEvents

    If Not GenerateHTMLReport(exportPath, themeToExport) Then Exit Sub

    timeTaken = Format(Timer - startTime, "0.00")
    Call ShowOptionsInfo("OPT_MSG_EXPORT_OK", timeTaken)
    Call mod_Journaling.EcrireLog("btnExportHTML", "Export HTML réussi pour : " & themeDisplayName, "SUCCES")

    On Error Resume Next
    ThisWorkbook.FollowHyperlink exportPath
    On Error GoTo 0
End Sub


' --- 2. ÉVÉNEMENT POUR L'EXPORT PDF ---
Private Sub btnExportPDF_Click()
    Dim htmlPath As String, pdfPath As String
    Dim themeToExport As String, themeDisplayName As String
    Dim startTime As Double, timeTaken As String

    startTime = Timer

    If Not ControlExists("cmbExportTheme") Then Exit Sub

    If Me.cmbExportTheme.listIndex > 0 Then
        themeToExport = Me.cmbExportTheme.Value
        themeDisplayName = "Thème '" & themeToExport & "'"
        htmlPath = ThisWorkbook.path & Application.PathSeparator & "export_temp.html"
        pdfPath = ThisWorkbook.path & Application.PathSeparator & "Export_" & themeToExport & ".pdf"
    Else
        themeToExport = ""
        themeDisplayName = "Tous les thèmes"
        htmlPath = ThisWorkbook.path & Application.PathSeparator & "export_temp.html"
        pdfPath = ThisWorkbook.path & Application.PathSeparator & "MaCollection_Tous.pdf"
    End If

    Call ShowOptionsInfo("OPT_MSG_EXPORTING", themeDisplayName & " (PDF)")
    Me.Repaint
    DoEvents

    ' 1. Générer le HTML (Base du PDF)
    If Not GenerateHTMLReport(htmlPath, themeToExport) Then Exit Sub

    ' 2. Convertir via Word
    If Not ConvertirHtmlEnPdf(htmlPath, pdfPath) Then
        Call ShowOptionsError("ERR_PDF_CONVERT")
        On Error Resume Next
        Kill htmlPath
        On Error GoTo 0
        Exit Sub
    End If

    ' 3. Nettoyage
    On Error Resume Next
    Kill htmlPath
    On Error GoTo 0

    timeTaken = Format(Timer - startTime, "0.00")
    Call ShowOptionsInfo("OPT_MSG_EXPORT_OK", timeTaken)
    Call mod_Journaling.EcrireLog("btnExportPDF", "Export PDF réussi pour : " & themeDisplayName, "SUCCES")

    On Error Resume Next
    ThisWorkbook.FollowHyperlink pdfPath
    On Error GoTo 0
End Sub


' --- 3. MOTEUR GÉNÉRATEUR PRINCIPAL ---
Private Function GenerateHTMLReport(ByVal fullPath As String, ByVal singleThemeName As String) As Boolean
    Dim wsTheme As Worksheet, Stream As Object
    Dim wsParam As Worksheet, lastRowParam As Long, i As Long
    Dim themeNameFromParam As String

    On Error GoTo ExportError
    GenerateHTMLReport = False

    Set Stream = CreateObject("ADODB.Stream")
    With Stream
        .Type = 2
        .Charset = "UTF-8"
        .Open
    End With

    ' Écrire l'en-tête (CSS Moderne + Bannière)
    Stream.WriteText GetHTMLHeader() & vbCrLf

    ' Contenu : Soit un thème, soit tous
    If singleThemeName <> "" Then
        Set wsTheme = Nothing
        On Error Resume Next
        Set wsTheme = ThisWorkbook.Sheets(singleThemeName)
        On Error GoTo ExportError
        If wsTheme Is Nothing Then
            Call ShowOptionsError("ERR_THEME_NOT_FOUND")
            GoTo ExportError
        End If
        Call ProcessThemeForHTML(Stream, wsTheme)
    Else
        Set wsParam = ThisWorkbook.Sheets("Paramètres")
        If wsParam Is Nothing Then GoTo ExportError

        lastRowParam = wsParam.Cells(wsParam.Rows.count, "A").End(xlUp).Row
        For i = 2 To lastRowParam
            themeNameFromParam = Trim(wsParam.Cells(i, "A").Value)
            If themeNameFromParam <> "" Then
                On Error Resume Next
                Set wsTheme = ThisWorkbook.Sheets(themeNameFromParam)
                On Error GoTo 0
                If Not wsTheme Is Nothing Then
                    Call ProcessThemeForHTML(Stream, wsTheme)
                End If
                Set wsTheme = Nothing
            End If
        Next i
    End If

    ' --- FIN DU FICHIER ET SCRIPT DE PAGINATION ---
    Stream.WriteText "</div>" ' Fin du div .container
    
    ' Injection du script JS pour la pagination (Section 17)
    Stream.WriteText GetPaginationScript() & vbCrLf
    
    Stream.WriteText "</body></html>"
    
    Stream.SaveToFile fullPath, 2
    Stream.Close
    Set Stream = Nothing

    GenerateHTMLReport = True
    Exit Function

ExportError:
    On Error Resume Next
    If Not Stream Is Nothing Then Stream.Close
    Set Stream = Nothing
    Call ShowOptionsError("ERR_EXPORT")
End Function


' --- 4. CONVERTISSEUR HTML -> PDF (VIA WORD) ---
Private Function ConvertirHtmlEnPdf(ByVal cheminHtml As String, ByVal cheminPdf As String) As Boolean
    Dim wdApp As Object, wdDoc As Object
    On Error GoTo GestionErreurWord
    ConvertirHtmlEnPdf = False

    Set wdApp = CreateObject("Word.Application")
    
    ' Ouvrir le HTML
    Set wdDoc = wdApp.Documents.Open(fileName:=cheminHtml, ReadOnly:=True, Visible:=False)
    
    ' Export PDF (17 = wdExportFormatPDF)
    wdDoc.ExportAsFixedFormat OutputFileName:=cheminPdf, ExportFormat:=17
    
    wdDoc.Close False
    wdApp.Quit

    Set wdDoc = Nothing
    Set wdApp = Nothing

    ConvertirHtmlEnPdf = True
    Exit Function

GestionErreurWord:
    If Not wdDoc Is Nothing Then wdDoc.Close False
    If Not wdApp Is Nothing Then wdApp.Quit
    Set wdDoc = Nothing
    Set wdApp = Nothing
    MsgBox "Erreur lors de la conversion PDF :" & vbCrLf & Err.Description, vbCritical, "Erreur Word"
End Function


' --- 5. TRAITEMENT DES FEUILLES (BOUCLE SUR LES LIGNES) ---
Private Sub ProcessThemeForHTML(Stream As Object, wsTheme As Worksheet)
    Dim dataArray As Variant, lastRow As Long, R As Long
    Dim themeImgPath As String

    themeImgPath = GetThemePath(wsTheme.Name, "OFF")

    ' Titre du thème avec Logo
    Stream.WriteText "<div class='theme-title'>" & vbCrLf
    If themeImgPath <> "" Then
        ' Force le style pour Word/PDF
        Stream.WriteText "  <img src='" & themeImgPath & "' alt='Logo' style='height:50px; width:auto; margin-right:15px; vertical-align:middle;'>" & vbCrLf
    End If
    Stream.WriteText "  " & HtmlSafe(wsTheme.Name) & "</div>" & vbCrLf

    lastRow = wsTheme.Cells(wsTheme.Rows.count, "A").End(xlUp).Row
    If lastRow >= 2 Then
        dataArray = wsTheme.Range("A2:M" & lastRow).Value
        For R = 1 To UBound(dataArray, 1)
            ' Appel à la fonction de création de carte (Section 17)
            Stream.WriteText GetFigurineHTML(dataArray, R, wsTheme.Name) & vbCrLf
        Next R
    End If
End Sub

' ====================================================================
' SECTION 17: MOTEUR HTML (STYLE MODERNE, FILTRES, PAGINATION & LIGHTBOX)
' ====================================================================

' ### Fonction 1 : Crée l'en-tête, le CSS, la Bannière et les Conteneurs ###
Private Function GetHTMLHeader() As String
    Dim css As String
    
    ' --- DÉBUT DU CSS MODERNE ---
    css = "<style>" & vbCrLf
    ' Fond global
    css = css & "  body { font-family: 'Segoe UI', Roboto, Helvetica, Arial, sans-serif; background-color: #eaeff2; margin: 0; padding: 20px; color: #333; }" & vbCrLf
    css = css & "  .container { max-width: 1100px; margin: 0 auto; padding-bottom: 60px; }" & vbCrLf
    
    ' Titre Thème (Séparateur visuel)
    css = css & "  .theme-title { background-color: #2c3e50; color: #ecf0f1; padding: 15px 20px; border-radius: 8px 8px 0 0; font-size: 1.8em; font-weight: 600; margin-top: 30px; display: flex; align-items: center; box-shadow: 0 4px 6px rgba(0,0,0,0.1); }" & vbCrLf
    css = css & "  .theme-title img { height: 50px; margin-right: 15px; border-radius: 4px; border: 2px solid #fff; }" & vbCrLf
    
    ' Carte Figurine
    css = css & "  .figurine-card { background-color: #ffffff; border-radius: 0 0 8px 8px; box-shadow: 0 4px 15px rgba(0,0,0,0.05); margin-bottom: 30px; overflow: hidden; padding: 25px; border: 1px solid #e0e0e0; }" & vbCrLf
    
    ' Images (Ajout curseur zoom et animation)
    css = css & "  .figurine-images { margin-bottom: 20px; text-align: center; background: #fafafa; padding: 10px; border-radius: 8px; border: 1px dashed #ccc; }" & vbCrLf
    css = css & "  .main-image-img { border-radius: 4px; box-shadow: 0 2px 5px rgba(0,0,0,0.1); cursor: zoom-in; transition: transform 0.2s, box-shadow 0.2s; }" & vbCrLf
    css = css & "  .main-image-img:hover { transform: scale(1.02); box-shadow: 0 5px 15px rgba(0,0,0,0.2); }" & vbCrLf
    
    ' Galerie (Ajout curseur zoom et animation)
    css = css & "  .thumb-gallery { display: flex; justify-content: center; gap: 10px; margin-top: 15px; flex-wrap: wrap; }" & vbCrLf
    css = css & "  .thumb { border: 2px solid #ddd; border-radius: 4px; transition: all 0.3s; cursor: zoom-in; }" & vbCrLf
    css = css & "  .thumb:hover { transform: scale(1.1); border-color: #3498db; box-shadow: 0 0 8px rgba(52, 152, 219, 0.5); }" & vbCrLf
    
    ' Infos
    css = css & "  .info-header { border-bottom: 2px solid #f0f0f0; padding-bottom: 10px; margin-bottom: 15px; display: flex; align-items: baseline; }" & vbCrLf
    css = css & "  .numero { font-size: 1.5em; font-weight: 900; color: #bdc3c7; margin-right: 15px; letter-spacing: -1px; }" & vbCrLf
    css = css & "  .nom { font-size: 1.6em; font-weight: 700; color: #2c3e50; text-transform: uppercase; letter-spacing: 0.5px; }" & vbCrLf
    
    ' Détails
    css = css & "  .info-details p { margin: 8px 0; font-size: 1.05em; }" & vbCrLf
    css = css & "  .info-details strong { color: #7f8c8d; width: 120px; display: inline-block; font-weight: 600; }" & vbCrLf
    
    ' Badge Statut
    css = css & "  .status-badge { padding: 4px 12px; border-radius: 20px; font-size: 0.85em; font-weight: bold; text-transform: uppercase; letter-spacing: 1px; border: 1px solid rgba(0,0,0,0.1); vertical-align: middle; display: inline-block; }" & vbCrLf
    
    ' Commentaire
    css = css & "  .info-comment { margin-top: 20px; background-color: #fffcf5; border-left: 4px solid #f1c40f; padding: 15px; font-style: italic; color: #555; border-radius: 0 4px 4px 0; }" & vbCrLf
    
    ' Placeholder
    css = css & "  .placeholder { background: #eee; color: #aaa; display: flex; align-items: center; justify-content: center; font-size: 0.8em; cursor: default; }" & vbCrLf
    
    ' Responsive
    css = css & "  @media (min-width: 700px) { .figurine-card { display: flex; gap: 30px; } .figurine-images { flex: 0 0 40%; margin-bottom: 0; } .figurine-info { flex: 1; } }" & vbCrLf
    
    ' --- CSS PAGINATION ---
    css = css & "  .pagination-container { text-align: center; margin-top: 40px; padding: 20px; background: #fff; border-radius: 8px; box-shadow: 0 -2px 10px rgba(0,0,0,0.05); }" & vbCrLf
    css = css & "  .page-btn { background-color: #fff; border: 1px solid #ddd; color: #333; padding: 10px 15px; margin: 0 2px; cursor: pointer; border-radius: 4px; font-weight: 600; transition: all 0.2s; }" & vbCrLf
    css = css & "  .page-btn:hover { background-color: #f0f0f0; border-color: #bbb; }" & vbCrLf
    css = css & "  .page-btn.active { background-color: #2c3e50; color: #fff; border-color: #2c3e50; }" & vbCrLf
    css = css & "  .page-btn:disabled { color: #ccc; cursor: not-allowed; border-color: #eee; }" & vbCrLf
    css = css & "  .page-info { margin: 0 15px; font-weight: bold; color: #777; }" & vbCrLf

    ' --- CSS FILTRES (BOUTONS) ---
    css = css & "  .filter-container { text-align: center; margin-bottom: 20px; padding: 15px; background: #fff; border-radius: 8px; box-shadow: 0 2px 10px rgba(0,0,0,0.05); }" & vbCrLf
    css = css & "  .filter-btn { background-color: #fff; border: 2px solid #3498db; color: #3498db; padding: 8px 16px; margin: 5px; cursor: pointer; border-radius: 20px; font-weight: bold; transition: all 0.2s; }" & vbCrLf
    css = css & "  .filter-btn:hover { background-color: #ebf5fb; }" & vbCrLf
    css = css & "  .filter-btn.active { background-color: #3498db; color: #fff; }" & vbCrLf

    ' --- CSS MODAL (LIGHTBOX) ---
    css = css & "  /* MODAL LIGHTBOX */" & vbCrLf
    css = css & "  .modal { display: none; position: fixed; z-index: 9999; padding-top: 50px; left: 0; top: 0; width: 100%; height: 100%; overflow: auto; background-color: rgba(0,0,0,0.9); flex-direction: column; align-items: center; justify-content: center; }" & vbCrLf
    css = css & "  .modal-content { margin: auto; display: block; max-width: 90%; max-height: 90vh; border-radius: 8px; box-shadow: 0 0 20px rgba(255,255,255,0.2); animation: zoom 0.3s; }" & vbCrLf
    css = css & "  .close { position: absolute; top: 20px; right: 35px; color: #f1f1f1; font-size: 40px; font-weight: bold; transition: 0.3s; cursor: pointer; z-index: 10000; }" & vbCrLf
    css = css & "  .close:hover, .close:focus { color: #bbb; text-decoration: none; cursor: pointer; }" & vbCrLf
    css = css & "  @keyframes zoom { from {transform:scale(0.8); opacity:0} to {transform:scale(1); opacity:1} }" & vbCrLf

    css = css & "</style>" & vbCrLf

    ' --- Construction HTML ---
    GetHTMLHeader = "<!DOCTYPE html><html lang='fr'><head>"
    GetHTMLHeader = GetHTMLHeader & "<meta charset='UTF-8'><meta name='viewport' content='width=device-width, initial-scale=1.0'>"
    GetHTMLHeader = GetHTMLHeader & "<title>Ma Collection</title>" & css & "</head><body><div class='container' id='mainContainer'>"

    ' --- Bannière ---
    Dim bannerPath As String, pdfBannerWidth As String, cleanBannerPath As String
    bannerPath = GetSetting("UI_EXPORT_BANNER", "H")
    If bannerPath <> "" Then
        cleanBannerPath = Replace(bannerPath, "\", "/")
        pdfBannerWidth = GetSetting("PDF_BANNER_WIDTH", "L")
        Dim widthStyle As String: widthStyle = "width:100%; max-width:800px;"
        If val(pdfBannerWidth) > 0 Then widthStyle = "width:" & pdfBannerWidth & "px;"
        GetHTMLHeader = GetHTMLHeader & "<div style='text-align:center; margin-bottom:20px;'><img src='" & HtmlSafe(cleanBannerPath) & "' class='banner' style='" & widthStyle & " display:inline-block; border-radius:8px;'></div>"
    End If
    
    ' --- Zone des Boutons de Filtre ---
    GetHTMLHeader = GetHTMLHeader & "<div class='filter-container' id='filterControls'></div>"
    
End Function


' ### Fonction 2 : Crée le HTML pour une figurine (Ajoute data-theme) ###
' ### Fonction 2 : Crée le HTML pour une figurine (AVEC CASCADE D'IMAGES) ###
Private Function GetFigurineHTML(dataArray As Variant, R As Long, ByVal ThemeName As String) As String
    ' --- 1. Récupération Données ---
    On Error Resume Next
    Dim numero As String: numero = HtmlSafe(CStr(dataArray(R, 2)))
    Dim nom As String: nom = HtmlSafe(CStr(dataArray(R, 3)))
    Dim origine As String: origine = HtmlSafe(CStr(dataArray(R, 4)))
    Dim VersionFR As String: VersionFR = HtmlSafe(CStr(dataArray(R, 5)))
    
    ' Extraction des chemins d'images
    Dim imgLogo As String: imgLogo = CStr(dataArray(R, 6))
    Dim img1 As String: img1 = CStr(dataArray(R, 7))
    Dim img2 As String: img2 = CStr(dataArray(R, 8))
    Dim img3 As String: img3 = CStr(dataArray(R, 9))
    Dim img4 As String: img4 = CStr(dataArray(R, 10))
    Dim img5 As String: img5 = CStr(dataArray(R, 11))
    
    Dim commentaire As String: commentaire = HtmlSafe(CStr(dataArray(R, 12)))
    Dim Statut As String: Statut = CStr(dataArray(R, 13))
    On Error GoTo 0
    
    commentaire = Replace(commentaire, vbCrLf, "<br>")
    
    Dim statutStyle As String, statutText As String
    statutStyle = GetStatutHTML(Statut)
    If Trim(Statut) = "" Then statutText = "Non défini" Else statutText = HtmlSafe(Statut)

    ' =================================================================
    ' LOGIQUE DE PRIORITÉ D'IMAGE (CASCADE)
    ' Ordre : Img3 -> Img1 -> Img2 -> Img4 -> Img5 -> Logo
    ' =================================================================
    Dim mainImgHtml As String, mainImgPath As String
    
    If Trim(img3) <> "" Then
        mainImgPath = img3
    ElseIf Trim(img1) <> "" Then
        mainImgPath = img1
    ElseIf Trim(img2) <> "" Then
        mainImgPath = img2
    ElseIf Trim(img4) <> "" Then
        mainImgPath = img4
    ElseIf Trim(img5) <> "" Then
        mainImgPath = img5
    ElseIf Trim(imgLogo) <> "" Then
        mainImgPath = imgLogo
    Else
        mainImgPath = ""
    End If
    
    ' Génération du HTML de l'image principale
    mainImgHtml = GetImagePathHTML(mainImgPath, nom, "main-image-img")

    ' --- 2. Construction HTML ---
    Dim html As String
    html = "<div class='figurine-card' data-theme='" & HtmlSafe(ThemeName) & "'>" & vbCrLf
    
    html = html & "  <div class='figurine-images'>" & vbCrLf
    html = html & "    <div class='main-image'>" & mainImgHtml & "</div>" & vbCrLf
    html = html & "    <div class='thumb-gallery'>" & vbCrLf
    
    ' --- Gestion intelligente des miniatures (ne pas afficher celle qui est en grand) ---
    If Trim(imgLogo) <> "" And Trim(imgLogo) <> Trim(mainImgPath) Then html = html & GetImagePathHTML(imgLogo, "Logo", "thumb")
    If Trim(img1) <> "" And Trim(img1) <> Trim(mainImgPath) Then html = html & GetImagePathHTML(img1, "Image 1", "thumb")
    If Trim(img2) <> "" And Trim(img2) <> Trim(mainImgPath) Then html = html & GetImagePathHTML(img2, "Image 2", "thumb")
    If Trim(img3) <> "" And Trim(img3) <> Trim(mainImgPath) Then html = html & GetImagePathHTML(img3, "Image 3", "thumb")
    If Trim(img4) <> "" And Trim(img4) <> Trim(mainImgPath) Then html = html & GetImagePathHTML(img4, "Image 4", "thumb")
    If Trim(img5) <> "" And Trim(img5) <> Trim(mainImgPath) Then html = html & GetImagePathHTML(img5, "Image 5", "thumb")
    
    html = html & "    </div>" & vbCrLf
    html = html & "  </div>" & vbCrLf
    
    html = html & "  <div class='figurine-info'>" & vbCrLf
    html = html & "    <div class='info-header'>" & vbCrLf
    html = html & "      <span class='numero'>" & numero & "</span>" & vbCrLf
    html = html & "      <span class='nom'>" & nom & "</span>" & vbCrLf
    html = html & "    </div>" & vbCrLf
    
    html = html & "    <div class='info-details'>" & vbCrLf
    html = html & "      <p><strong>Thème:</strong> " & HtmlSafe(ThemeName) & "</p>" & vbCrLf
    If origine <> "" Then html = html & "      <p><strong>Origine:</strong> " & origine & "</p>" & vbCrLf
    If VersionFR <> "" Then html = html & "      <p><strong>Version FR:</strong> " & VersionFR & "</p>" & vbCrLf
    html = html & "      <p><strong>Statut:</strong> <span class='status-badge' " & statutStyle & ">" & statutText & "</span></p>" & vbCrLf
    html = html & "    </div>" & vbCrLf
    
    If commentaire <> "" Then
        html = html & "    <div class='info-comment'>" & vbCrLf
        html = html & "      <p>" & commentaire & "</p>" & vbCrLf
        html = html & "    </div>" & vbCrLf
    End If
    
    html = html & "  </div>" & vbCrLf
    html = html & "</div>" & vbCrLf

    GetFigurineHTML = html
End Function


' ### Fonction 3 : Image Helper (Compatible PDF + Invitation clic) ###
Private Function GetImagePathHTML(ByVal path As String, ByVal altText As String, ByVal cssClass As String) As String
    Dim cleanPath As String, styleAttr As String, widthAttr As String, pdfWidth As String
    
    styleAttr = ""
    widthAttr = ""
    
    ' Image Principale : Taille forcée
    If cssClass = "main-image-img" Then
        pdfWidth = GetSetting("PDF_IMG_WIDTH", "L")
        If pdfWidth = "" Or val(pdfWidth) = 0 Then pdfWidth = "350"
        widthAttr = " width='" & pdfWidth & "'"
        styleAttr = " style='width: " & pdfWidth & "px; max-width: " & pdfWidth & "px; height: auto;'"
    Else
        ' Vignettes
        widthAttr = " width='60'"
        styleAttr = " style='width: 60px; height: 60px; object-fit: cover;'"
    End If
    
    If Trim(path) = "" Then
        GetImagePathHTML = "<div class='" & cssClass & " placeholder'" & styleAttr & "><span>N/A</span></div>"
    Else
        cleanPath = Replace(path, "\", "/")
        ' ICI : AJOUT DU TITLE POUR L'INFOBULLE "CLIQUEZ POUR AGRANDIR"
        GetImagePathHTML = "<img src='" & HtmlSafe(cleanPath) & "' alt='" & HtmlSafe(altText) & "' title='Cliquez pour agrandir' class='" & cssClass & "'" & widthAttr & styleAttr & ">"
    End If
End Function


' ### Fonction 4 : Nettoyage Texte ###
Private Function HtmlSafe(ByVal Text As String) As String
    Dim s As String
    s = Text
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    s = Replace(s, """", "&quot;")
    HtmlSafe = s
End Function


' ### Fonction 5 : CSS Badge Statut ###
Private Function GetStatutHTML(Statut As String) As String
    Dim wsParam As Worksheet, lastRow As Long, i As Long
    Dim TextColor As String, backColor As String, statutRecherche As String
    
    GetStatutHTML = ""
    If Trim(Statut) = "" Then statutRecherche = "Non défini" Else statutRecherche = Statut

    On Error Resume Next
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    If wsParam Is Nothing Then Exit Function
    On Error GoTo 0
    
    lastRow = wsParam.Cells(wsParam.Rows.count, "D").End(xlUp).Row
    For i = 2 To lastRow
        If LCase(Trim(wsParam.Cells(i, "D").Value)) = LCase(Trim(statutRecherche)) Then
            TextColor = Trim(wsParam.Cells(i, "E").Value)
            backColor = Trim(wsParam.Cells(i, "F").Value)
            
            Dim style As String: style = "style='"
            If TextColor <> "" Then style = style & "color: " & TextColor & ";"
            If backColor <> "" Then style = style & "background-color: " & backColor & "; border-color: " & backColor & ";"
            style = style & "'"
            
            GetStatutHTML = style
            Exit Function
        End If
    Next i
End Function


' ### Fonction 6 : Script JS (Filtres + Pagination + Lightbox) ###
Private Function GetPaginationScript() As String
    Dim js As String
    
    ' Zone pagination en bas
    js = "<div class='pagination-container' id='paginationControls'></div>" & vbCrLf
    
    ' HTML invisible de la MODAL
    js = js & "<div id='imageModal' class='modal'>" & vbCrLf
    js = js & "  <span class='close'>&times;</span>" & vbCrLf
    js = js & "  <img class='modal-content' id='modalImg'>" & vbCrLf
    js = js & "</div>" & vbCrLf
    
    js = js & "<script>" & vbCrLf
    js = js & "  document.addEventListener('DOMContentLoaded', function() {" & vbCrLf
    
    ' --- PARTIE 1 : LOGIQUE PAGINATION & FILTRES ---
    js = js & "    const itemsPerPage = 20;" & vbCrLf
    js = js & "    const allCards = Array.from(document.querySelectorAll('.figurine-card'));" & vbCrLf
    js = js & "    const titles = document.querySelectorAll('.theme-title');" & vbCrLf
    js = js & "    let currentFilteredCards = allCards;" & vbCrLf
    js = js & "    let currentPage = 1;" & vbCrLf
    
    ' 1. Extraire Thèmes
    js = js & "    const themes = new Set();" & vbCrLf
    js = js & "    allCards.forEach(c => themes.add(c.dataset.theme));" & vbCrLf
    
    ' 2. Créer Boutons Filtres
    js = js & "    const filterContainer = document.getElementById('filterControls');" & vbCrLf
    js = js & "    const btnAll = document.createElement('button');" & vbCrLf
    js = js & "    btnAll.innerText = 'TOUS';" & vbCrLf
    js = js & "    btnAll.className = 'filter-btn active';" & vbCrLf
    js = js & "    btnAll.onclick = () => applyFilter('ALL', btnAll);" & vbCrLf
    js = js & "    filterContainer.appendChild(btnAll);" & vbCrLf
    js = js & "    themes.forEach(theme => {" & vbCrLf
    js = js & "        const btn = document.createElement('button');" & vbCrLf
    js = js & "        btn.innerText = theme;" & vbCrLf
    js = js & "        btn.className = 'filter-btn';" & vbCrLf
    js = js & "        btn.onclick = () => applyFilter(theme, btn);" & vbCrLf
    js = js & "        filterContainer.appendChild(btn);" & vbCrLf
    js = js & "    });" & vbCrLf
    
    ' 3. Filtrage
    js = js & "    function applyFilter(theme, btnClicked) {" & vbCrLf
    js = js & "        document.querySelectorAll('.filter-btn').forEach(b => b.classList.remove('active'));" & vbCrLf
    js = js & "        btnClicked.classList.add('active');" & vbCrLf
    js = js & "        if(theme === 'ALL') {" & vbCrLf
    js = js & "            currentFilteredCards = allCards;" & vbCrLf
    js = js & "            titles.forEach(t => t.style.display = 'flex');" & vbCrLf
    js = js & "        } else {" & vbCrLf
    js = js & "            currentFilteredCards = allCards.filter(c => c.dataset.theme === theme);" & vbCrLf
    js = js & "            titles.forEach(t => t.style.display = 'none');" & vbCrLf
    js = js & "        }" & vbCrLf
    js = js & "        currentPage = 1;" & vbCrLf
    js = js & "        showPage(1);" & vbCrLf
    js = js & "    }" & vbCrLf
    
    ' 4. Affichage Page
    js = js & "    function showPage(page) {" & vbCrLf
    js = js & "      const totalItems = currentFilteredCards.length;" & vbCrLf
    js = js & "      const totalPages = Math.ceil(totalItems / itemsPerPage) || 1;" & vbCrLf
    js = js & "      if (page < 1) page = 1;" & vbCrLf
    js = js & "      if (page > totalPages) page = totalPages;" & vbCrLf
    js = js & "      currentPage = page;" & vbCrLf
    js = js & "      const start = (page - 1) * itemsPerPage;" & vbCrLf
    js = js & "      const end = start + itemsPerPage;" & vbCrLf
    js = js & "      allCards.forEach(c => c.style.display = 'none');" & vbCrLf
    js = js & "      currentFilteredCards.forEach((card, index) => {" & vbCrLf
    js = js & "        if (index >= start && index < end) {" & vbCrLf
    js = js & "          card.style.display = 'flex';" & vbCrLf
    js = js & "        }" & vbCrLf
    js = js & "      });" & vbCrLf
    js = js & "      window.scrollTo({ top: 0, behavior: 'smooth' });" & vbCrLf
    js = js & "      updatePaginationControls(totalPages);" & vbCrLf
    js = js & "    }" & vbCrLf
    
    ' 5. Contrôles Pagination
    js = js & "    function updatePaginationControls(totalPages) {" & vbCrLf
    js = js & "      const container = document.getElementById('paginationControls');" & vbCrLf
    js = js & "      container.innerHTML = '';" & vbCrLf
    js = js & "      if (totalPages <= 1 && currentFilteredCards.length > 0) { container.style.display = 'none'; return; }" & vbCrLf
    js = js & "      container.style.display = 'block';" & vbCrLf
    js = js & "      const btnPrev = document.createElement('button');" & vbCrLf
    js = js & "      btnPrev.innerText = '« Précédent';" & vbCrLf
    js = js & "      btnPrev.className = 'page-btn';" & vbCrLf
    js = js & "      if(currentPage === 1) btnPrev.disabled = true;" & vbCrLf
    js = js & "      btnPrev.onclick = () => showPage(currentPage - 1);" & vbCrLf
    js = js & "      container.appendChild(btnPrev);" & vbCrLf
    js = js & "      const spanInfo = document.createElement('span');" & vbCrLf
    js = js & "      spanInfo.className = 'page-info';" & vbCrLf
    js = js & "      spanInfo.innerText = 'Page ' + currentPage + ' / ' + totalPages;" & vbCrLf
    js = js & "      container.appendChild(spanInfo);" & vbCrLf
    js = js & "      const btnNext = document.createElement('button');" & vbCrLf
    js = js & "      btnNext.innerText = 'Suivant »';" & vbCrLf
    js = js & "      btnNext.className = 'page-btn';" & vbCrLf
    js = js & "      if(currentPage === totalPages) btnNext.disabled = true;" & vbCrLf
    js = js & "      btnNext.onclick = () => showPage(currentPage + 1);" & vbCrLf
    js = js & "      container.appendChild(btnNext);" & vbCrLf
    js = js & "    }" & vbCrLf

    ' --- PARTIE 2 : LIGHTBOX (MODAL) ---
    js = js & "    const modal = document.getElementById('imageModal');" & vbCrLf
    js = js & "    const modalImg = document.getElementById('modalImg');" & vbCrLf
    js = js & "    const closeBtn = document.getElementsByClassName('close')[0];" & vbCrLf
    
    ' On applique l événement sur TOUTES les images (Principale ET Thumbnails)
    js = js & "    document.querySelectorAll('.thumb, .main-image-img').forEach(img => {" & vbCrLf
    js = js & "        img.onclick = function() {" & vbCrLf
    js = js & "            modal.style.display = 'flex';" & vbCrLf
    js = js & "            modalImg.src = this.src;" & vbCrLf
    js = js & "        }" & vbCrLf
    js = js & "    });" & vbCrLf
    
    ' Fermeture
    js = js & "    closeBtn.onclick = () => modal.style.display = 'none';" & vbCrLf
    js = js & "    window.onclick = (event) => { if (event.target == modal) modal.style.display = 'none'; }" & vbCrLf

    ' Init
    js = js & "    showPage(1);" & vbCrLf
    js = js & "  });" & vbCrLf
    js = js & "</script>" & vbCrLf
    
    GetPaginationScript = js
End Function

' ====================================================================
' SECTION 18: MOTEUR DE STATISTIQUES (Version finale corrigée)
' ====================================================================

' ####################################################################
' ### PROCÉDURE 1: APPLIQUE LE STYLE (CORRIGÉE NUIT) ###
' ####################################################################
Private Sub ApplyStatisticsStyling()
    Dim tempColor As Long
    Dim tempSize As Long
    Dim IsNight As Boolean
    
    On Error Resume Next
    IsNight = mod_UI_Design.IsDarkMode
    If Err.Number <> 0 Then IsNight = False
    On Error GoTo 0

    ' --- 1. Titres des sections ---
    ' Si Nuit : Blanc, Sinon : Couleur Excel
    If IsNight Then
        tempColor = RGB(255, 255, 255)
    Else
        GetColorFromSetting "STAT_TITLE_FCOLOR", tempColor, "I"
    End If
    
    tempSize = val(GetSetting("STAT_TITLE_FSIZE", "L"))
    
    If ControlExists("frmStatistiques") Then
        With Me.frmStatistiques.lblStatTitleTheme
            If tempSize > 0 Then .Font.size = tempSize
            .ForeColor = tempColor
        End With
        With Me.frmStatistiques.lblStatTitleStatut
            If tempSize > 0 Then .Font.size = tempSize
            .ForeColor = tempColor
        End With
    End If
    
    ' --- 2. Carte KPI (Titre) ---
    tempSize = val(GetSetting("STAT_KPI_TITLE_FSIZE", "L"))
    If ControlExists("fraTotal") And tempSize > 0 Then
        Me.fraTotal.Font.size = tempSize
        ' En Nuit, on force aussi la couleur du cadre si besoin
        If IsNight Then Me.fraTotal.ForeColor = RGB(255, 255, 255)
    End If
    
    ' --- 3. Carte KPI (Gros Chiffre) ---
    tempSize = val(GetSetting("STAT_KPI_NUM_FSIZE", "L"))
    If IsNight Then
        tempColor = RGB(255, 255, 255)
    Else
        GetColorFromSetting "STAT_KPI_NUM_FCOLOR", tempColor, "I"
    End If
    
    If ControlExists("fraTotal") Then
        With Me.fraTotal.Controls("lblTotal_Num")
            If tempSize > 0 Then .Font.size = tempSize
            .ForeColor = tempColor
        End With
    End If
    
    ' --- 4. Carte KPI (Texte) ---
    tempSize = val(GetSetting("STAT_KPI_TXT_FSIZE", "L"))
    If ControlExists("fraTotal") Then
        With Me.fraTotal.Controls("lblTotal_Txt")
             If tempSize > 0 Then .Font.size = tempSize
             ' Force Blanc en nuit
             If IsNight Then .ForeColor = RGB(255, 255, 255)
        End With
    End If
    
    ' --- 5. Polices des Listes & Dernier Ajout ---
    tempSize = val(GetSetting("STAT_LIST_FSIZE", "L"))
    If ControlExists("frmStatistiques") And tempSize > 0 Then
        If ControlExists("lstStats_Themes") Then Me.frmStatistiques.lstStats_Themes.Font.size = tempSize
        If ControlExists("lstStats_Statuts") Then Me.frmStatistiques.lstStats_Statuts.Font.size = tempSize
    End If
    
    tempSize = val(GetSetting("STAT_LAST_FSIZE", "L"))
    If ControlExists("frmStatistiques") And tempSize > 0 Then
        If ControlExists("lblLastAdded") Then Me.frmStatistiques.lblLastAdded.Font.size = tempSize
    End If
    
    ' --- 6. Couleur fond Graphique ---
    tempColor = Me.frmStatistiques.backColor
    GetColorFromSetting "STAT_CHART_BGCOLOR", tempColor, "I"
    If ControlExists("imgChartTheme") Then
        Me.imgChartTheme.backColor = tempColor
    End If
    
    On Error GoTo 0
End Sub


' ####################################################################
' ### PROCÉDURE 2: MOTEUR DE CALCUL (UTILISE VARIABLES GLOBALES) ###
' ####################################################################
Private Sub RemplirStatistiques()
    Dim ws As Worksheet
    Dim wsParam As Worksheet
    Dim ThemeName As String
    'Dim totalFigurines As Long ' <- Devenu global
    Dim themeFigurines As Long
    Dim i As Long, lastRow As Long
    Dim lastThemeRow As Long
    Dim R As Long
    Dim Statut As String
    Dim key As Variant
    
    ' --- APPEL DU STYLER (Étape 0) ---
    Call ApplyStatisticsStyling
    
    ' Dictionnaires pour les compteurs
    ' (Utilise les variables globales)
    Set m_statStatutCounts = CreateObject("Scripting.Dictionary")
    Set m_statThemeCounts = CreateObject("Scripting.Dictionary")
    m_statTotalFigurines = 0
    
    ' --- 1. S'assurer que la feuille "Paramètres" existe ---
    On Error Resume Next
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    On Error GoTo 0
    If wsParam Is Nothing Then
        If ControlExists("fraTotal") Then Me.fraTotal.Controls("lblTotal_Txt").Caption = "Erreur: Paramètres"
        Exit Sub
    End If
    
    ' --- 2. Lire la liste des thèmes (Colonne A) ---
    lastThemeRow = wsParam.Cells(wsParam.Rows.count, "A").End(xlUp).Row
    If lastThemeRow < 2 Then
         If ControlExists("fraTotal") Then Me.fraTotal.Controls("lblTotal_Txt").Caption = "Aucun thème défini"
         Exit Sub
    End If
    
    ' --- 3. Boucle sur les THÈMES DÉFINIS (Calculs) ---
    For R = 2 To lastThemeRow
        ThemeName = Trim(wsParam.Cells(R, "A").Value)
        If ThemeName <> "" Then
            Set ws = Nothing
            On Error Resume Next
            Set ws = ThisWorkbook.Sheets(ThemeName)
            On Error GoTo 0
            
            If Not ws Is Nothing Then
                themeFigurines = 0
                lastRow = ws.Cells(ws.Rows.count, "C").End(xlUp).Row
                If lastRow >= 2 Then
                    For i = 2 To lastRow
                        If Trim(ws.Cells(i, "C").Value) <> "" Then
                            m_statTotalFigurines = m_statTotalFigurines + 1
                            themeFigurines = themeFigurines + 1
                            Statut = Trim(ws.Cells(i, 13).Value)
                            If Statut = "" Then Statut = "Non défini"
                            
                            If m_statStatutCounts.Exists(Statut) Then
                                m_statStatutCounts(Statut) = m_statStatutCounts(Statut) + 1
                            Else
                                m_statStatutCounts.Add Statut, 1
                            End If
                        End If
                    Next i
                End If
                
                If themeFigurines > 0 Then
                    If Not m_statThemeCounts.Exists(ws.Name) Then
                        m_statThemeCounts.Add ws.Name, themeFigurines
                    End If
                End If
            End If
        End If
    Next R
    
    ' --- 4. REMPLIR LE KPI ---
    On Error Resume Next
    If ControlExists("fraTotal") Then
        Me.fraTotal.Controls("lblTotal_Num").Caption = m_statTotalFigurines
        Me.fraTotal.Controls("lblTotal_Txt").Caption = "Figurines Totales"
    End If
    On Error GoTo 0

    ' --- 5. REMPLIR LE GRAPHIQUE CAMEMBERT ---
    Call GenerateThemeChart(m_statThemeCounts)
    
    ' --- 6. REMPLIR LISTBOX STATUTS ---
    On Error Resume Next
    With Me.frmStatistiques.lstStats_Statuts
        .Clear
        .ColumnCount = 2
        .ColumnWidths = "100; 50" ' Ajustez si besoin
        
        If m_statStatutCounts.count = 0 Then
            .AddItem "Aucun statut trouvé"
        Else
            For Each key In m_statStatutCounts.Keys
                .AddItem key
                .List(.ListCount - 1, 1) = m_statStatutCounts(key)
            Next key
        End If
    End With
    On Error GoTo 0
    
    ' --- 7. REMPLIR LISTBOX THÈMES ---
    On Error Resume Next
    With Me.frmStatistiques.lstStats_Themes
        .Clear
        .ColumnCount = 2
        .ColumnWidths = "100; 50" ' Ajustez si besoin
        
        If m_statThemeCounts.count = 0 Then
            .AddItem "Aucun thème trouvé"
        Else
            For Each key In m_statThemeCounts.Keys
                .AddItem key
                .List(.ListCount - 1, 1) = m_statThemeCounts(key)
            Next key
        End If
    End With
    On Error GoTo 0
    
    ' #############################################
    ' ### CORRECTION : Appelle la bonne fonction ###
    ' #############################################
    ' --- 8. AFFICHER LES 10 DERNIERS AJOUTS ---
    Call LoadLast10Items
    
    ' (Nous n'utilisons plus l'ancien "lblLastAdded")
    ' #############################################
    
    ' Nettoyage (NE PAS METTRE LES OBJETS GLOBAUX À NOTHING ICI)
    'Set m_statStatutCounts = Nothing
    'Set m_statThemeCounts = Nothing
End Sub


' ####################################################################
' ### PROCÉDURE 3: MOTEUR DE CRÉATION DE GRAPHIQUE ###
' ### CORRECTION : Camembert plus "droit" (Elevation = 35) ###
' ####################################################################
Private Sub GenerateThemeChart(data As Object)
    ' --- 0. S'assurer que les contrôles existent ---
    If Not ControlExists("imgChartTheme") Then Exit Sub
    If data Is Nothing Or data.count = 0 Then
        On Error Resume Next
        Me.imgChartTheme.Picture = Nothing
        On Error GoTo 0
        Exit Sub
    End If

    Dim wsChart As Worksheet
    Dim chrt As Chart
    Dim chrtObj As ChartObject
    Dim dataRange As Range
    Dim tempImgPath As String
    Dim key As Variant
    Dim i As Long
    
    ' Lire les tailles de police des paramètres
    Dim legendSize As Long: legendSize = val(GetSetting("STAT_CHART_LEGEND_FSIZE", "L"))
    Dim labelSize As Long: labelSize = val(GetSetting("STAT_CHART_LABEL_FSIZE", "L"))
    If legendSize = 0 Then legendSize = 9 ' Valeur par défaut
    If labelSize = 0 Then labelSize = 10 ' Valeur par défaut
    
    ' --- 1. Définir le chemin temporaire de l'image ---
    On Error GoTo ChartError
    tempImgPath = ThisWorkbook.path & Application.PathSeparator & "temp_chart.gif"

    ' --- 2. Créer ou nettoyer la feuille de données ---
    Const SHEET_NAME As String = "z_ChartData"
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    On Error Resume Next
    Set wsChart = ThisWorkbook.Sheets(SHEET_NAME)
    On Error GoTo 0
    
    If wsChart Is Nothing Then
        Set wsChart = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.count))
        wsChart.Name = SHEET_NAME
    Else
        wsChart.Cells.Clear
        For Each chrtObj In wsChart.ChartObjects
            chrtObj.Delete
        Next chrtObj
    End If
    
    ' --- 3. Écrire les données du dictionnaire sur la feuille ---
    i = 1
    Dim legendText As String
    For Each key In data.Keys
        legendText = key & " (" & data(key) & " pces)"
        wsChart.Cells(i, 1).Value = legendText
        wsChart.Cells(i, 2).Value = data(key)
        i = i + 1
    Next key
    
    Set dataRange = wsChart.Range("A1:B" & (data.count))
    
    ' --- 4. Créer le graphique Excel ---
    Set chrtObj = wsChart.ChartObjects.Add(Left:=150, Top:=10, Width:=700, Height:=525)
    Set chrt = chrtObj.Chart
    
    With chrt
        .ChartType = xl3DPie
        
        ' ### NOUVELLE LIGNE AJOUTÉE ###
        ' Change l'angle. (Défaut=15, Max=90)
        .Elevation = 35
        
        .SetSourceData Source:=dataRange
        .HasTitle = False
        .HasLegend = True
        .Legend.Position = xlLegendPositionRight
        .Legend.Font.size = legendSize
        .ChartColor = 10 ' Palette de couleurs "Vive"
        
        .ApplyDataLabels
        With .SeriesCollection(1).DataLabels
            .ShowValue = False
            .ShowPercentage = True
            .NumberFormat = "0%"
            .Font.size = labelSize
        End With
    End With

    ' --- 5. Exporter le graphique en image ---
    chrt.Export fileName:=tempImgPath, FilterName:="GIF"

    ' --- 6. Charger l'image dans le UserForm ---
    Me.imgChartTheme.Picture = LoadPicture()
    Me.imgChartTheme.Picture = LoadPicture(tempImgPath)
    Me.imgChartTheme.PictureSizeMode = 3 ' 3 = fmPictureSizeModeZoom

    ' --- 7. Nettoyage ---
    wsChart.Visible = xlSheetVeryHidden
    ' (On ne supprime PAS "temp_chart.gif")
    
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Set chrt = Nothing
    Set chrtObj = Nothing
    Set wsChart = Nothing
    Exit Sub

ChartError:
    MsgBox "Erreur lors de la création du graphique : " & Err.Description
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
End Sub

' ####################################################################
' ### PROCÉDURE 4: AFFICHER LES 10 DERNIERS AJOUTS (Version originale) ###
' ####################################################################
Private Sub LoadLast10Items()
    Dim wsLog As Worksheet
    Dim cont As MSForms.Frame
    Dim i As Long
    Dim yPos As Long
    
    Const MAX_ITEMS As Long = 10
    Const ITEM_HEIGHT As Long = 25 ' Hauteur de chaque ligne
    Const IMG_SIZE As Long = 20    ' Taille de la miniature
    Const PADDING As Long = 5
    
    On Error GoTo Last10Error
    
    ' --- 1. Vérifier que tout existe ---
    If Not ControlExists("frmStatistiques") Then Exit Sub
    If Not ControlExists("fraLast10Container") Then Exit Sub
    
    Set cont = Me.frmStatistiques.fraLast10Container
    
    ' --- 2. Nettoyer les anciens contrôles ---
    Call ClearDynamicControls(cont)
    
    ' --- 3. Trouver la feuille Log ---
    Set wsLog = Nothing
    On Error Resume Next
    Set wsLog = ThisWorkbook.Sheets("z_Log")
    On Error GoTo Last10Error
    
    If wsLog Is Nothing Then
        Dim lblMsg As MSForms.Label
        Set lblMsg = cont.Controls.Add("Forms.Label.1", "lblNoLog")
        lblMsg.Caption = "Feuille 'z_Log' introuvable."
        lblMsg.Top = 10: lblMsg.Left = 10: lblMsg.Width = 200
        Exit Sub
    End If
    
    ' --- 4. Boucler sur les 10 premières lignes de données ---
    yPos = PADDING
    Dim itemsFound As Boolean: itemsFound = False
    
    For i = 2 To MAX_ITEMS + 1 ' (Lignes 2 à 11)
        Dim figName As String: figName = Trim(wsLog.Cells(i, "C").Value)
        
        If figName <> "" Then
            itemsFound = True
            Dim figTheme As String: figTheme = Trim(wsLog.Cells(i, "B").Value)
            Dim figImgPath As String: figImgPath = Trim(wsLog.Cells(i, "D").Value)
            Dim figDate As String: figDate = Format(wsLog.Cells(i, "A").Value, "dd/mm/yy")

            ' --- 5. Créer les contrôles dynamiques ---
            
            ' A. La Miniature
            Dim img As MSForms.Image
            Set img = cont.Controls.Add("Forms.Image.1", "dynImg_" & i)
            With img
                .Left = PADDING
                .Top = yPos
                .Width = IMG_SIZE
                .Height = IMG_SIZE
                .BorderStyle = fmBorderStyleSingle
                .PictureSizeMode = fmPictureSizeModeZoom
                On Error Resume Next
                .Picture = LoadPicture(ThisWorkbook.path & Application.PathSeparator & figImgPath)
                If Err.Number <> 0 Then
                    .Picture = LoadPicture(ThisWorkbook.path & Application.PathSeparator & m_defaultImgPath)
                End If
                On Error GoTo Last10Error
            End With
            
            ' B. Le Nom et Thème (Combinés)
            Dim lbl As MSForms.Label
            Set lbl = cont.Controls.Add("Forms.Label.1", "dynLbl_" & i)
            With lbl
                .Left = PADDING + IMG_SIZE + PADDING
                .Top = yPos
                .Width = cont.InsideWidth - (PADDING * 4) - IMG_SIZE - 40 ' 40 pour la date
                .Height = ITEM_HEIGHT
                .Caption = figName & " (" & figTheme & ")"
                .Font.size = 9
                .Font.Bold = True
                .BackStyle = fmBackStyleTransparent
            End With
            
            ' C. La Date
            Dim lblDate As MSForms.Label
            Set lblDate = cont.Controls.Add("Forms.Label.1", "dynDate_" & i)
            With lblDate
                .Left = cont.InsideWidth - 40 - PADDING
                .Top = yPos
                .Width = 40
                .Height = ITEM_HEIGHT
                .Caption = figDate
                .Font.size = 8
                .TextAlign = fmTextAlignRight
                .BackStyle = fmBackStyleTransparent
            End With
            
            yPos = yPos + ITEM_HEIGHT + 2
        
        Else
            Exit For
        End If
    Next i
    
    If Not itemsFound Then
        Dim lblNoItem As MSForms.Label
        Set lblNoItem = cont.Controls.Add("Forms.Label.1", "lblNoItem")
        lblNoItem.Caption = "Aucun ajout récent trouvé."
        lblNoItem.Top = 10: lblNoItem.Left = 10: lblNoItem.Width = 200
    End If
    
    Exit Sub
    
Last10Error:
    MsgBox "Erreur dans 'LoadLast10Items': " & Err.Description
End Sub


' ####################################################################
' ### PROCÉDURE 5: Nettoyer les contrôles (Helper) ###
' ####################################################################
Private Sub ClearDynamicControls(frm As MSForms.Frame)
    Dim i As Long
    On Error Resume Next
    ' Nous bouclons à l'envers car nous supprimons des éléments
    For i = frm.Controls.count - 1 To 0 Step -1
        frm.Controls.Remove frm.Controls(i).Name
    Next i
    On Error GoTo 0
End Sub
' ====================================================================
' CODE RESTAURÉ : BOUTONS STATISTIQUES (OUVRIR / FERMER)
' ====================================================================



'

' ====================================================================
' SECTION 19: MOTEUR D'EXPORT STATISTIQUES
' (Version finale, complète et corrigée)
' ====================================================================

' --- Fonction principale qui génère le rapport HTML du Tableau de Bord ---
Private Function GenerateStatsHTMLReport(ByVal fullPath As String) As Boolean
    Dim Stream As Object
    Dim html As String
    
    On Error GoTo StatsExportError
    GenerateStatsHTMLReport = False
    
    Set Stream = CreateObject("ADODB.Stream")
    With Stream
        .Type = 2
        .Charset = "UTF-8"
        .Open
    End With
    
    ' 1. Créer l'en-tête, le CSS, et la BANNIÈRE
    html = GetStatsHTMLHeader()
    
    ' 2. Ajouter le KPI
    html = html & GetStatsKPI_HTML()
    
    ' 3. Ajouter le Graphique et les Derniers Ajouts (dans un conteneur)
    ' (Le CSS pour .row est désactivé, donc ils vont s'empiler)
    html = html & "<div class='row'>"
    html = html & GetStatsChart_HTML()
    html = html & GetStatsLast10_HTML()
    html = html & "</div>" ' Fin de .row
    
    ' 4. Ajouter les Listes Détaillées
    html = html & GetStatsLists_HTML()
    
    ' 5. Fermer le HTML
    html = html & "</div></body></html>"
    
    Stream.WriteText html
    Stream.SaveToFile fullPath, 2 ' 2 = adSaveCreateOverWrite
    Stream.Close
    Set Stream = Nothing
    GenerateStatsHTMLReport = True
    Exit Function

StatsExportError:
    If Not Stream Is Nothing Then Stream.Close
    Set Stream = Nothing
End Function

' --- Helper 1 : Crée l'en-tête, le CSS, et la BANNIÈRE ---
' ### CORRECTION : Méthode Forte pour la Bannière + Nettoyage CSS des miniatures ###
' --- Helper 1 (Optimisé) : Crée l'en-tête Dashboard Moderne ---
Private Function GetStatsHTMLHeader() As String
    Dim css As String
    Dim html As String
    
    css = "<style>"
    css = css & "body { font-family: 'Segoe UI', Arial, sans-serif; background-color: #f0f2f5; margin: 0; padding: 20px; color: #333; }"
    css = css & ".container { max-width: 1000px; margin: 0 auto; background: white; padding: 40px; border-radius: 12px; box-shadow: 0 10px 25px rgba(0,0,0,0.05); }"
    
    ' Titres
    css = css & "h2 { font-weight: 600; color: #2c3e50; border-bottom: 3px solid #3498db; padding-bottom: 10px; margin-top: 0; margin-bottom: 20px; font-size: 1.4em; text-transform: uppercase; letter-spacing: 1px; }"
    
    ' Carte KPI (Le gros chiffre)
    css = css & ".kpi-card { background: linear-gradient(135deg, #3498db, #2980b9); color: white; border-radius: 12px; padding: 30px; text-align: center; margin-bottom: 30px; box-shadow: 0 8px 15px rgba(52, 152, 219, 0.3); }"
    css = css & ".kpi-num { font-size: 4em; font-weight: 800; line-height: 1; margin-bottom: 10px; text-shadow: 2px 2px 4px rgba(0,0,0,0.2); }"
    css = css & ".kpi-txt { font-size: 1.3em; font-weight: 300; opacity: 0.9; text-transform: uppercase; }"
    
    ' Cartes de contenu (Graphique, Listes)
    css = css & ".card { background: #fff; border: 1px solid #e1e8ed; border-radius: 8px; padding: 20px; margin-bottom: 30px; }"
    css = css & ".card img { height: auto; display: block; margin: 0 auto; }"
    
    ' Tableaux de données (Zebra striping)
    css = css & "table { width: 100%; border-collapse: collapse; font-size: 0.95em; }"
    css = css & "th { background-color: #f8f9fa; color: #7f8c8d; font-weight: 600; text-transform: uppercase; padding: 12px 15px; text-align: left; border-bottom: 2px solid #e1e8ed; }"
    css = css & "td { padding: 12px 15px; border-bottom: 1px solid #f1f1f1; color: #2c3e50; }"
    css = css & "tr:last-child td { border-bottom: none; }"
    css = css & "tr:nth-child(even) { background-color: #fcfcfc; }" ' Lignes alternées
    
    ' Liste des derniers ajouts
    css = css & ".last-item { display: flex; align-items: center; padding: 12px 0; border-bottom: 1px solid #f1f1f1; }"
    css = css & ".last-item:last-child { border-bottom: none; }"
    css = css & ".last-item-img { border-radius: 6px; margin-right: 15px; box-shadow: 0 2px 4px rgba(0,0,0,0.1); object-fit: cover; }"
    css = css & ".last-item-name { font-weight: 700; color: #2c3e50; font-size: 1.05em; display: block; }"
    css = css & ".last-item-theme { font-size: 0.85em; color: #95a5a6; text-transform: uppercase; margin-top: 2px; display: block; }"
    css = css & ".last-item-date { font-size: 0.8em; color: #bdc3c7; font-weight: 600; margin-left: auto; background: #f8f9fa; padding: 4px 8px; border-radius: 4px; }"
    
    css = css & "</style>"
    
    ' Ouvre le HTML
    html = "<!DOCTYPE html><html lang='fr'><head>"
    html = html & "<meta charset='UTF-8'><title>Tableau de Bord</title>" & css & "</head><body><div class='container'>"
    
    ' --- Bannière (Code identique à l'autre fonction) ---
    Dim bannerPath As String, pdfBannerWidth As String
    Dim widthAttr As String, styleAttr As String, cleanBannerPath As String
    bannerPath = GetSetting("UI_EXPORT_BANNER", "H")
    If bannerPath <> "" Then
        pdfBannerWidth = GetSetting("PDF_BANNER_WIDTH", "L")
        widthAttr = ""
        styleAttr = ""
        If pdfBannerWidth <> "" And val(pdfBannerWidth) > 0 Then
            widthAttr = " width='" & pdfBannerWidth & "'"
            styleAttr = " style='width: " & pdfBannerWidth & "px; max-width: " & pdfBannerWidth & "px; height: auto; display: block; margin: 0 auto 30px auto; border-radius: 8px;'"
        End If
        cleanBannerPath = Replace(bannerPath, "\", "/")
        html = html & vbCrLf & "  <img src='" & HtmlSafe(cleanBannerPath) & "' alt='Bannière' class='banner'" & widthAttr & styleAttr & ">"
    End If
    
    GetStatsHTMLHeader = html
End Function

' --- Helper 2 : Crée le HTML pour le KPI ---
Private Function GetStatsKPI_HTML() As String
    Dim html As String
    html = "<div class='kpi-card'>"
    html = html & "<div class='kpi-num'>" & m_statTotalFigurines & "</div>"
    html = html & "<div class='kpi-txt'>Figurines Totales</div>"
    html = html & "</div>"
    GetStatsKPI_HTML = html
End Function

' --- Helper 3 : Crée le HTML pour le Graphique Camembert ---
' ### CORRECTION : "Méthode Forte" - Attribut width + Style inline ###
Private Function GetStatsChart_HTML() As String
    Dim html As String
    Dim chartPath As String
    Dim pdfChartWidth As String
    Dim styleAttr As String ' <-- NOUVEAU
    Dim widthAttr As String ' <-- NOUVEAU
    
    chartPath = "temp_chart.gif" ' Doit être un chemin relatif
    
    ' --- NOUVEAU BLOC ---
    ' 1. Lire la largeur du graphique depuis les paramètres (Col L)
    pdfChartWidth = GetSetting("PDF_CHART_WIDTH", "L") ' Lit la Colonne L
    
    ' 2. Mettre une valeur de secours si c'est vide
    If pdfChartWidth = "" Or val(pdfChartWidth) = 0 Then
        pdfChartWidth = "550" ' 550px par défaut (ajustez si besoin)
    End If
    
    ' 3. Construire les DEUX types d'attributs (la "Méthode Forte")
    widthAttr = " width='" & pdfChartWidth & "'"
    styleAttr = " style='width: " & pdfChartWidth & "px; max-width: " & pdfChartWidth & "px; height: auto;'"
    ' --- FIN BLOC ---
    
    html = "<div class='col-left'>"
    html = html & "<div class='card'>"
    html = html & "<h2>Répartition par Thème</h2>"
    
    ' ######################################################################
    ' ### CORRECTION PRINCIPALE : LIGNE MODIFIÉE ###
    ' On ajoute l'attribut ET le style pour forcer Word
    ' ######################################################################
    html = html & "<img src='" & chartPath & "' alt='Graphique des Thèmes'" & widthAttr & styleAttr & ">"
    ' ######################################################################
    
    html = html & "</div>"
    html = html & "</div>"
    GetStatsChart_HTML = html
End Function

' --- Helper 4 : Crée le HTML pour les 10 Derniers Ajouts ---
' ### CORRECTION : Méthode Forte appliquée aux miniatures ###
Private Function GetStatsLast10_HTML() As String
    Dim html As String
    Dim wsLog As Worksheet
    Dim i As Long
    
    html = "<div class='col-right'>"
    html = html & "<div class='card'>"
    html = html & "<h2>Derniers Ajouts</h2>"
    
    On Error Resume Next
    Set wsLog = ThisWorkbook.Sheets("z_Log")
    On Error GoTo 0
    
    If wsLog Is Nothing Then
        html = html & "<p>Aucun historique trouvé.</p>"
    Else
        ' ######################################################################
        ' ### CORRECTION : Définition de la taille des miniatures (logos) ###
        ' ######################################################################
        Dim thumbSize As String: thumbSize = "40" ' Taille en pixels (ex: 40px)
        Dim widthAttr As String: widthAttr = " width='" & thumbSize & "'"
        Dim styleAttr As String: styleAttr = " style='width: " & thumbSize & "px; height: " & thumbSize & "px; object-fit: cover;'"
        ' ######################################################################
        
        For i = 2 To 11 ' Lignes 2 à 11
            Dim figName As String: figName = Trim(wsLog.Cells(i, "C").Value)
            If figName = "" Then Exit For
            
            Dim figTheme As String: figTheme = Trim(wsLog.Cells(i, "B").Value)
            Dim figImgPath As String: figImgPath = Replace(Trim(wsLog.Cells(i, "D").Value), "\", "/")
            Dim figDate As String: figDate = Format(wsLog.Cells(i, "A").Value, "dd/mm/yy")
            
            html = html & "<div class='last-item'>"
            
            ' ### LIGNE MODIFIÉE : Application de la Méthode Forte ###
            html = html & "<img src='" & HtmlSafe(figImgPath) & "' class='last-item-img'" & widthAttr & styleAttr & ">"
            
            ' Utilise des <span> au lieu de <div>
            html = html & "<div class='last-item-name-container'>"
            html = html & "<span class='last-item-name'>" & HtmlSafe(figName) & "</span>"
            html = html & "<span class='last-item-theme'>(" & HtmlSafe(figTheme) & ")</span>"
            html = html & "</div>"
            
            html = html & "<div class='last-item-date'>" & figDate & "</div>"
            html = html & "</div>"
        Next i
    End If
    
    html = html & "</div>"
    html = html & "</div>"
    GetStatsLast10_HTML = html
End Function

' --- Helper 5 : Crée le HTML pour les Listes Détaillées ---
Private Function GetStatsLists_HTML() As String
    Dim html As String
    Dim key As Variant
    
    html = "<div class='row'>"
    ' Colonne 1: Thèmes
    html = html & "<div class='col-left'>"
    html = html & "<div class='card'>"
    html = html & "<h2>Détail Thèmes</h2>"
    html = html & "<table>"
    For Each key In m_statThemeCounts.Keys
        html = html & "<tr><td>" & HtmlSafe(key) & "</td><td>" & m_statThemeCounts(key) & " pces</td></tr>"
    Next key
    html = html & "</table></div></div>"
    
    ' Colonne 2: Statuts
    html = html & "<div class='col-right'>"
    html = html & "<div class='card'>"
    html = html & "<h2>Détail Statuts</h2>"
    html = html & "<table>"
    For Each key In m_statStatutCounts.Keys
        html = html & "<tr><td>" & HtmlSafe(key) & "</td><td>" & m_statStatutCounts(key) & " pces</td></tr>"
    Next key
    html = html & "</table></div></div>"
    
    html = html & "</div>" ' fin de .row
    GetStatsLists_HTML = html
End Function

' ====================================================================
' SECTION 20 : Visionneuse (version corrigée et complète)
' ====================================================================

Private Sub OuvrirVisionneuse(imgMiniature As MSForms.Image)

    ' 1. Vérifier si l'image existe
    If imgMiniature.Picture Is Nothing Then Exit Sub

    ' 2. Contraintes d'affichage
    Const PADDING As Single = 30
    Dim maxWidth As Single: maxWidth = Me.InsideWidth - (PADDING * 2)
    Dim maxHeight As Single: maxHeight = Me.InsideHeight - (PADDING * 2)

    Dim picWidth As Single, picHeight As Single
    Dim picRatio As Double
    Dim pic As StdPicture

    ' 3. Récupérer l’image et ratio
    Set pic = imgMiniature.Picture

    If pic.Width = 0 Then
        picRatio = 1
    Else
        picRatio = pic.Height / pic.Width
    End If

    ' 4. Calcul taille selon ratio
    picWidth = maxWidth
    picHeight = picWidth * picRatio

    If picHeight > maxHeight Then
        picHeight = maxHeight
        picWidth = picHeight / picRatio
    End If

    ' 6. Charger le formulaire de visionneuse
    Load frmVisionneuse

    ' 7. Taille du formulaire
    frmVisionneuse.Width = picWidth + PADDING
    frmVisionneuse.Height = picHeight + PADDING

    ' 8. Centrage de l'image
    With frmVisionneuse.imgGrande
        .Width = picWidth
        .Height = picHeight
        .Left = (frmVisionneuse.InsideWidth - .Width) / 2
        .Top = (frmVisionneuse.InsideHeight - .Height) / 2

        ' 9. Copie de l'image
        Set .Picture = imgMiniature.Picture
    End With

    ' 10. Affichage modal
    frmVisionneuse.Show vbModal

    ' 11. Correction : vider l’image
    On Error Resume Next
    Set frmVisionneuse.imgGrande.Picture = Nothing
    On Error GoTo 0

    ' 12. Correction importante : destruction du formulaire
    Unload frmVisionneuse

End Sub


' ====================================================================
'   Déclencheurs des miniatures (img1 ? img5)
' ====================================================================

Private Sub img1_Click(): OuvrirVisionneuse Me.img1: End Sub
Private Sub img2_Click(): OuvrirVisionneuse Me.img2: End Sub
Private Sub img3_Click(): OuvrirVisionneuse Me.img3: End Sub
Private Sub img4_Click(): OuvrirVisionneuse Me.img4: End Sub
Private Sub img5_Click(): OuvrirVisionneuse Me.img5: End Sub

' ====================================================================
'   DÉCLENCHEUR POUR LE LOGO (À ajouter à la fin de la Section 20)
' ====================================================================
Private Sub imgLogo_Click()
    ' Appelle la même visionneuse que pour les autres images
    Call OuvrirVisionneuse(Me.imgLogo)
End Sub


' ====================================================================
' SECTION 21: GESTION DYNAMIQUE DES STYLES DE LABELS
' ====================================================================

' --- FONCTION 1 : Applique les styles à TOUS les labels de données ---
Private Sub ApplyDataLabelStyles()
    Dim labelsToStyle As Variant
    Dim lbl As MSForms.Label
    Dim i As Long
    
    ' ####################################################################
    ' ### VOTRE LISTE DE LABELS FIXES À MODIFIER ###
    ' ####################################################################
    '
    ' Mettez ici la liste exacte de vos étiquettes fixes
    labelsToStyle = Array(, Me, Me, Me.Label5, Me.Label6, Me.Label7, Me, Me, Me, Me, Me.nom)
    '
    ' ####################################################################
    
    
    On Error Resume Next
    
    ' Applique le style aux labels de la liste
    For i = LBound(labelsToStyle) To UBound(labelsToStyle)
        Set lbl = labelsToStyle(i)
        If Not lbl Is Nothing Then
            Call StyleOneLabel(lbl)
        End If
    Next i
    
    ' Applique le style aux labels créés dynamiquement (Statut)
    If ControlExists("lblStatutActuel") Then
        Call StyleOneLabel(Me.Controls("lblStatutActuel"))
    End If
    ' (J'ai laissé "lblStatutActuel" au cas où vous voudriez le styler aussi)
    
    On Error GoTo 0
End Sub

' --- FONCTION 2 : Fonction "Helper" qui applique le style à UN label ---
Private Sub StyleOneLabel(lblControl As MSForms.Label)
    If lblControl Is Nothing Then Exit Sub
    
    On Error Resume Next
    
    ' 1. Taille de la police (ne l'applique que si > 0)
    If m_dataLblSize > 0 Then
        lblControl.Font.size = m_dataLblSize
    End If
    
    ' 2. Gras
    lblControl.Font.Bold = m_dataLblBold
    
    ' 3. Transparence
    If m_dataLblTransparent Then
        lblControl.BackStyle = fmBackStyleTransparent
    Else
        lblControl.BackStyle = fmBackStyleOpaque
        ' Utilise la couleur de fond principale si opaque
        lblControl.backColor = m_bgColorMain
    End If
    
    ' --- Exception pour lblStatutValeur ---
    ' (Cette partie de votre code gère déjà la couleur du statut,
    ' nous ne voulons pas écraser sa couleur de fond spéciale)
    If lblControl.Name = "lblStatutValeur" Then
        ' Si le statut a sa propre couleur de fond, il reste Opaque
        If lblControl.backColor <> m_bgColorMain Then
            lblControl.BackStyle = fmBackStyleOpaque
        End If
    End If
    
    On Error GoTo 0
End Sub

' ====================================================================
' SECTION 22: GESTIONNAIRE DE LAYOUT (PANORAMIQUE + CLASSIQUE + PREVIEW)
' ====================================================================

' --- 1. CONSTRUCTION DES BOUTONS (Position ajustée) ---
Private Sub BuildDynamicLayoutButtons()
    Dim wsParam As Worksheet, basePath As String
    Dim i As Long, lastRow As Long
    Dim layoutName As String, layoutIcon As String, layoutDesc As String
    Dim cont As MSForms.Frame, newImg As MSForms.Image, newLbl As MSForms.Label
    Dim btn As clsLayoutButton
    Dim xPos As Long, yPos As Long
    
    Const ICON_WIDTH As Long = 40: Const ICON_HEIGHT As Long = 30
    Const LBL_HEIGHT As Long = 20 ' <-- Agrandir un peu la zone de texte
    Const PADDING As Long = 8     ' <-- Un peu plus d'espace
    
    On Error GoTo ErrorHandler
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    Set cont = Me.frmNouvelleFigurine.fraLayoutChooser
    basePath = ThisWorkbook.path & Application.PathSeparator
    Set m_LayoutButtons = New Collection
    
    lastRow = wsParam.Cells(wsParam.Rows.count, "S").End(xlUp).Row
    If lastRow < 2 Then Exit Sub
    
    xPos = PADDING: yPos = PADDING
    For i = 2 To lastRow
        layoutName = Trim(wsParam.Cells(i, "S").Value)
        layoutDesc = Trim(wsParam.Cells(i, "T").Value)
        layoutIcon = Trim(wsParam.Cells(i, "U").Value)
        
        If layoutName <> "" Then
            If xPos + ICON_WIDTH + PADDING > cont.InsideWidth Then
                xPos = PADDING: yPos = yPos + ICON_HEIGHT + LBL_HEIGHT + PADDING
            End If
            
            Set newImg = cont.Controls.Add("Forms.Image.1", "LayoutImg_" & i, True)
            With newImg
                .Left = xPos: .Top = yPos: .Width = ICON_WIDTH: .Height = ICON_HEIGHT
                .PictureSizeMode = 3: .SpecialEffect = 2: .BorderStyle = 1: .Tag = layoutName
                On Error Resume Next
                .Picture = LoadPicture(basePath & layoutIcon)
                If Err.Number <> 0 Then .Picture = LoadPicture(basePath & m_defaultImgPath)
                On Error GoTo ErrorHandler
            End With
            
            Set newLbl = cont.Controls.Add("Forms.Label.1", "LayoutLbl_" & i, True)
            With newLbl
                .Caption = layoutDesc
                .Left = xPos - 5 ' <-- On élargit un peu à gauche pour centrer le texte long
                .Top = yPos + ICON_HEIGHT + 2 ' <-- Petite marge sous l'image
                .Width = ICON_WIDTH + 10 ' <-- Zone plus large pour éviter que ça coupe
                .Height = LBL_HEIGHT
                .Font.size = 8
                .BackStyle = 0
                .TextAlign = 2 ' Centré
            End With
            
            Set btn = New clsLayoutButton
            btn.Attach newImg, layoutName, Me
            m_LayoutButtons.Add btn
            xPos = xPos + ICON_WIDTH + PADDING
        End If
    Next i
    Exit Sub
ErrorHandler:
    MsgBox "Erreur BuildLayouts", vbCritical
End Sub

' --- 2. CALLBACK ---
Public Sub A_Layout_Button_Was_Clicked(layoutName As String)
    m_currentLayoutName = layoutName
    Call UpdateLayoutEditor(layoutName)
End Sub

' --- 3. MISE A JOUR EDITEUR (Champs Visibles + Taille Miniatures) ---
Private Sub UpdateLayoutEditor(layoutName As String)
    Dim btn As clsLayoutButton, img As MSForms.Image
    
    ' A. Visuel Boutons
    On Error Resume Next
    For Each btn In m_LayoutButtons
        Set img = Nothing
        Set img = Me.frmNouvelleFigurine.Controls(btn.GetImageName)
        If Not img Is Nothing Then
            If img.Tag = layoutName Then
                img.SpecialEffect = 2: img.backColor = RGB(220, 255, 220)
            Else
                img.SpecialEffect = 2: img.backColor = m_normalColor
            End If
        End If
    Next btn
    On Error GoTo 0
    
    ' B. Reset
    Call HideAllImageFields
    
    Dim uName As String: uName = UCase(layoutName)
    
    ' C. LOGIQUE D'AFFICHAGE & MINIATURES
    
    ' --- NOUVEAUX : PANORAMIQUES ---
    If InStr(uName, "PANORAMIQUE_1") > 0 Then
        ' 1 seul Panoramique
        ShowImageField 1
        Call ResizeThumbnails(1)
        
    ElseIf InStr(uName, "PANORAMIQUE_2") > 0 Then
        ' 2 Panoramiques l'un sous l'autre
        ShowImageField 1: ShowImageField 2
        Call ResizeThumbnails(2)
        
    ElseIf InStr(uName, "PANORAMIQUE_MIX") > 0 Then
        ' 2 Panoramiques (1 et 2) + 1 Image Classique (3)
        ShowImageField 1: ShowImageField 2: ShowImageField 3
        Call ResizeThumbnails(2) ' Les 2 premières sont larges, la 3ème est carrée
        
    ' --- ANCIENS : FIGURINES ---
    ElseIf InStr(uName, "LAYOUT_1") > 0 Then
         ShowImageField 3
         Call ResizeThumbnails(0)
    ElseIf InStr(uName, "LAYOUT_2") > 0 Then
         ShowImageField 2: ShowImageField 4
         Call ResizeThumbnails(0)
    ElseIf InStr(uName, "LAYOUT_3") > 0 Then
         ShowImageField 2: ShowImageField 3: ShowImageField 4
         Call ResizeThumbnails(0)
    ElseIf InStr(uName, "LAYOUT_4") > 0 Then
         ShowImageField 1: ShowImageField 2: ShowImageField 3: ShowImageField 4
         Call ResizeThumbnails(0)
    Else
         ' Par défaut 5 images
         ShowImageField 1: ShowImageField 2: ShowImageField 3: ShowImageField 4: ShowImageField 5
         Call ResizeThumbnails(0)
    End If
    
    ' D. Mise à jour des étoiles
    Call UpdateStarVisuals
End Sub

' --- 4. APPLICATION VISUELLE (Le Cerveau) ---
Private Sub ApplyFigurineLayout(layoutName As String)
    ' Reset
    Me.img1.Visible = False: Me.img2.Visible = False: Me.img3.Visible = False
    Me.img4.Visible = False: Me.img5.Visible = False
    
    Dim uName As String: uName = UCase(layoutName)
    
    ' --- A. LAYOUTS PANORAMIQUES ---
    If InStr(uName, "PANORAMIQUE_1") > 0 Then
        Call CenterImagesDynamically(Array(Me.img1), 1)
        
    ElseIf InStr(uName, "PANORAMIQUE_2") > 0 Then
        Call CenterImagesDynamically(Array(Me.img1, Me.img2), 2)
        
    ElseIf InStr(uName, "PANORAMIQUE_MIX") > 0 Then
        ' 2 Panos (1 & 2) + 1 Normale (3)
        Call CenterImagesDynamically(Array(Me.img1, Me.img2, Me.img3), 2)

    ' --- B. ANCIENS LAYOUTS (CLASSIQUES) ---
    ElseIf InStr(uName, "LAYOUT_1") > 0 Then
        Call CenterImagesDynamically(Array(Me.img3))
    ElseIf InStr(uName, "LAYOUT_2") > 0 Then
        Call CenterImagesDynamically(Array(Me.img2, Me.img4))
    ElseIf InStr(uName, "LAYOUT_3") > 0 Then
        Call CenterImagesDynamically(Array(Me.img2, Me.img3, Me.img4))
    ElseIf InStr(uName, "LAYOUT_4") > 0 Then
        Call CenterImagesDynamically(Array(Me.img1, Me.img2, Me.img3, Me.img4))
    Else
        Call CenterImagesDynamically(Array(Me.img1, Me.img2, Me.img3, Me.img4, Me.img5))
    End If
End Sub

' --- 5. MOTEUR DE CENTRAGE (CORRIGÉ SYNTAXE) ---
Private Sub CenterImagesDynamically(imgs As Variant, Optional PanoCount As Integer = 0)
    Dim img As Variant, validImages As Collection
    Dim totalWidth As Long, picW As Double, picH As Double, ratio As Double
    Dim targetWidth As Long, i As Long
    
    Set validImages = New Collection
    totalWidth = 0
    
    ' ÉTAPE 1 : Calcul
    For i = LBound(imgs) To UBound(imgs)
        Set img = imgs(i)
        If Not img.Picture Is Nothing Then
            
            ' Est-ce un format Panoramique Forcé ?
            Dim isPano As Boolean: isPano = False
            If i - LBound(imgs) < PanoCount Then isPano = True
            
            picW = img.Picture.Width: picH = img.Picture.Height
            If picW = 0 Then picW = 1
            ratio = picH / picW
            
            ' --- CORRECTION SYNTAXE IF ---
            If isPano Then
                targetWidth = m_figImgPano_W
            Else
                If ratio > 1.1 Then
                    targetWidth = m_figImgDebout_W
                ElseIf ratio < 0.9 Then
                    targetWidth = m_figImgCoucher_W
                Else
                    targetWidth = m_figImgCarre_W
                End If
            End If
            ' -----------------------------
            
            img.Tag = targetWidth
            If totalWidth > 0 Then totalWidth = totalWidth + m_figImgPadding
            totalWidth = totalWidth + targetWidth
            validImages.Add img
        End If
    Next i
    
    If validImages.count = 0 Then Exit Sub
    
    ' ÉTAPE 2 : Centrage
    Dim startLeft As Long
    startLeft = ((Me.InsideWidth - totalWidth) / 2) + m_figImgOffsetX
    
    ' ÉTAPE 3 : Placement
    Dim currentLeft As Long: currentLeft = startLeft
    
    For Each img In validImages
        targetWidth = CLng(img.Tag)
        With img
            .Visible = True
            .Top = m_figImgStartTop
            .Height = m_figImgHauteurBloc
            .Width = targetWidth
            .Left = currentLeft
            
            If m_figImgTransparent Then
                .BackStyle = 0: .BorderStyle = 0
            Else
                .BackStyle = 1: .backColor = m_normalColor
            End If
            
            ' IMPORTANT : Mode Zoom (3)
            .PictureSizeMode = 3
        End With
        currentLeft = currentLeft + targetWidth + m_figImgPadding
    Next img
End Sub

' --- 6. REDIMENSIONNEMENT DES MINIATURES ---
Private Sub ResizeThumbnails(PanoCount As Integer)
    Dim i As Integer
    Dim ctrlName As String, ctrl As MSForms.Control
    
    ' On boucle sur les 5 images de l'éditeur
    For i = 1 To 5
        ctrlName = "imgPreviewImg" & i
        On Error Resume Next
        Set ctrl = Me.frmNouvelleFigurine.Controls(ctrlName)
        If Not ctrl Is Nothing Then
            ' Si c'est un Pano, on l'élargit
            If i <= PanoCount Then
                ctrl.Width = 100 ' Largeur Preview Panoramique
            Else
                ctrl.Width = 35  ' Largeur Preview Carrée Standard
            End If
        End If
        On Error GoTo 0
    Next i
End Sub

' --- 7. HELPERS ---
Private Sub HideAllImageFields()
    On Error Resume Next
    Me.txtLogo.Visible = True: Me.btnParcourirLogo.Visible = True
    Me.txtImg1.Visible = False: Me.btnParcourirImg1.Visible = False
    Me.txtImg2.Visible = False: Me.btnParcourirImg2.Visible = False
    Me.txtImg3.Visible = False: Me.btnParcourirImg3.Visible = False
    Me.txtImg4.Visible = False: Me.btnParcourirImg4.Visible = False
    Me.txtImg5.Visible = False: Me.btnParcourirImg5.Visible = False
    On Error GoTo 0
End Sub

Private Sub ShowImageField(index As Long)
    On Error Resume Next
    Select Case index
        Case 1: Me.txtImg1.Visible = True: Me.btnParcourirImg1.Visible = True
        Case 2: Me.txtImg2.Visible = True: Me.btnParcourirImg2.Visible = True
        Case 3: Me.txtImg3.Visible = True: Me.btnParcourirImg3.Visible = True
        Case 4: Me.txtImg4.Visible = True: Me.btnParcourirImg4.Visible = True
        Case 5: Me.txtImg5.Visible = True: Me.btnParcourirImg5.Visible = True
    End Select
    On Error GoTo 0
End Sub


' ====================================================================
' SECTION 23: GESTIONNAIRE DE LANGUES (DRAPEAUX & TRADUCTION)
' ====================================================================

' --- 1. CONSTRUIRE LES DRAPEAUX (POSITION DYNAMIQUE BAS & DROITE) ---
Private Sub BuildDynamicLanguageButtons()
    Dim wsParam As Worksheet
    Dim basePath As String
    Dim i As Long, lastRow As Long
    Dim langCode As String, iconPath As String
    Dim newImg As MSForms.Image
    Dim btn As clsLanguageButton
    
    ' --- REGLAGES DE POSITION ---
    Dim xPos As Long, yPos As Long
    Dim bottomMargin As Long, rightMargin As Long
    
    Const FLAG_W As Long = 25
    Const FLAG_H As Long = 15
    Const PADDING As Long = 5
    
    ' 1. Lire les marges depuis Excel
    bottomMargin = val(GetSetting("UI_FLAG_BOTTOM_MARGIN", "L"))
    rightMargin = val(GetSetting("UI_FLAG_RIGHT_MARGIN", "L"))
    If bottomMargin <= 0 Then bottomMargin = 40
    If rightMargin <= 0 Then rightMargin = 20
    
    On Error Resume Next
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    basePath = ThisWorkbook.path & Application.PathSeparator
    Set m_LanguageButtons = New Collection
    
    ' ####################################################################
    ' ### MODIFICATION ICI : On lit désormais les colonnes AH et AI    ###
    ' ####################################################################
    ' AH = Lang_Code
    ' AI = Lang_Icone
    
    lastRow = wsParam.Cells(wsParam.Rows.count, "AH").End(xlUp).Row ' Lit la colonne AH
    If lastRow < 2 Then Exit Sub
    
    ' Calcul de la largeur totale
    Dim totalFlags As Long: totalFlags = lastRow - 1
    Dim totalWidth As Long: totalWidth = (totalFlags * FLAG_W) + ((totalFlags - 1) * PADDING)
    
    ' Position de départ
    xPos = Me.InsideWidth - totalWidth - rightMargin
    yPos = Me.InsideHeight - bottomMargin
    
    For i = 2 To lastRow
        ' Lecture des nouvelles colonnes
        langCode = Trim(wsParam.Cells(i, "AH").Value) ' AH
        iconPath = Trim(wsParam.Cells(i, "AI").Value) ' AI
        
        If langCode <> "" Then
            Set newImg = Me.Controls.Add("Forms.Image.1", "Flag_" & langCode, True)
            With newImg
                .Top = yPos
                .Left = xPos
                .Width = FLAG_W
                .Height = FLAG_H
                .PictureSizeMode = fmPictureSizeModeZoom
                .BorderStyle = fmBorderStyleNone
                .Tag = langCode
                .MousePointer = fmMousePointerCustom
                .MouseIcon = LoadPicture("")
                On Error Resume Next
                .Picture = LoadPicture(basePath & iconPath)
                On Error GoTo 0
            End With
            
            Set btn = New clsLanguageButton
            btn.Attach newImg, langCode, Me
            m_LanguageButtons.Add btn
            
            xPos = xPos + FLAG_W + PADDING
        End If
    Next i
End Sub

' --- 2. CALLBACK : CLIC SUR UN DRAPEAU ---
Public Sub A_Language_Button_Was_Clicked(langCode As String)
    Call SaveSettingValue("APP_LANGUAGE", langCode)
    Call ApplyLanguage
End Sub

' --- 3. APPLIQUER LA TRADUCTION ---
Private Sub ApplyLanguage()
    Dim wsParam As Worksheet
    Dim lang As String
    Dim colLang As Long
    Dim lastRow As Long, i As Long
    Dim ctrlName As String, translatedText As String
    Dim ctrl As MSForms.Control
    
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    
    ' Lire la langue actuelle
    lang = UCase(Trim(GetSetting("APP_LANGUAGE", "H")))
    If lang = "" Then lang = "FR"
    
    ' ####################################################################
    ' ### MODIFICATION ICI : Nouvelles correspondances de colonnes     ###
    ' ####################################################################
    Select Case lang
        Case "FR": colLang = 25 ' Colonne Y
        Case "EN": colLang = 26 ' Colonne Z
        Case "ES": colLang = 27 ' Colonne AA
        Case "IT": colLang = 28 ' Colonne AB
        Case "DE": colLang = 29 ' Colonne AC
        
        ' Le Mandarin est maintenant juste après l'Allemand, car on a déplacé le reste
        Case "CN": colLang = 30 ' Colonne AD
        
        Case Else: colLang = 25
    End Select
    ' ####################################################################
    
    lastRow = wsParam.Cells(wsParam.Rows.count, "X").End(xlUp).Row
    On Error Resume Next
    
    For i = 2 To lastRow
        ctrlName = Trim(wsParam.Cells(i, "X").Value)
        translatedText = Trim(wsParam.Cells(i, colLang).Value)
        
        If ctrlName <> "" And translatedText <> "" Then
            Set ctrl = Nothing
            Set ctrl = Me.Controls(ctrlName)
            If ctrl Is Nothing Then Set ctrl = Me.frmNouvelleFigurine.Controls(ctrlName)
            If ctrl Is Nothing And ControlExists("frmOptions") Then Set ctrl = Me.frmOptions.Controls(ctrlName)
            
            If Not ctrl Is Nothing Then
                
                ' Gestion Police Chinoise pour affichage correct
                If lang = "CN" Then
                    ctrl.Font.Name = "Microsoft YaHei"
                Else
                    ctrl.Font.Name = "Segoe UI"
                End If

                ctrl.Caption = translatedText
                ctrl.ControlTipText = translatedText
            End If
        End If
    Next i
    On Error GoTo 0
    
    ' Visuel : Encadrer le drapeau actif
    Dim c As Control
    For Each c In Me.Controls
        If TypeName(c) = "Image" And Left(c.Name, 5) = "Flag_" Then
            If c.Tag = lang Then
                c.BorderStyle = fmBorderStyleSingle
                c.BorderColor = RGB(0, 120, 215)
                c.SpecialEffect = fmSpecialEffectFlat
            Else
                c.BorderStyle = fmBorderStyleNone
                c.SpecialEffect = fmSpecialEffectFlat
            End If
        End If
    Next c
End Sub

' --- 4. UTILITAIRE : Sauvegarde Rapide ---
Private Sub SaveSettingValue(key As String, val As String)
    Dim ws As Worksheet, R As Range
    Set ws = ThisWorkbook.Sheets("Paramètres")
    Set R = ws.Columns("G").Find(key, LookIn:=xlValues, LookAt:=xlWhole)
    If Not R Is Nothing Then R.Offset(0, 1).Value = val
End Sub

' ====================================================================
' GESTION DU SURVOL (HOVER) DES BOUTONS THÈMES
' ====================================================================

' Cette fonction est appelée par le bouton survolé pour éteindre ses voisins
Public Sub ResetOtherButtonsHover(ActiveThemeName As String)
    Dim btn As clsThemeButton
    
    ' On suppose que ta collection s'appelle m_ThemeButtons
    ' (Si elle a un autre nom dans ton code, change-le ici)
    On Error Resume Next
    For Each btn In m_ThemeButtons
        ' Si ce n'est pas le bouton actuel, on le remet en couleur normale
        If btn.ThemeName <> ActiveThemeName Then
            btn.ResetColor
        End If
    Next btn
    On Error GoTo 0
End Sub

' Petite astuce : Quand la souris quitte les boutons (survole le cadre), on éteint tout
' Vérifie le nom de ton Frame (ici Frame_ThemeContainer)
Private Sub Frame_ThemeContainer_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Dim btn As clsThemeButton
    On Error Resume Next
    For Each btn In m_ThemeButtons
        btn.ResetColor
    Next btn
    On Error GoTo 0
End Sub


' ====================================================================
' SECTION 24: MOTEUR GRAPHIQUE FINAL (INTELLIGENCE DES TEXTES)
' ====================================================================

' 1. CALCUL TEINTE
Private Function GetLighterColor(ByVal BaseColor As Long, Optional ByVal Factor As Double = 0.15) As Long
    Dim R As Long, G As Long, B As Long
    On Error Resume Next
    R = BaseColor Mod 256
    G = (BaseColor \ 256) Mod 256
    B = (BaseColor \ 65536) Mod 256
    R = R + (255 - R) * Factor
    G = G + (255 - G) * Factor
    B = B + (255 - B) * Factor
    GetLighterColor = RGB(R, G, B)
    On Error GoTo 0
End Function

' 2. CONTRASTE TEXTE
Private Function GetContrastTextColor(ByVal BgColor As Long) As Long
    Dim R As Long, G As Long, B As Long
    Dim Luminance As Double
    On Error Resume Next
    R = BgColor Mod 256
    G = (BgColor \ 256) Mod 256
    B = (BgColor \ 65536) Mod 256
    Luminance = (0.299 * R + 0.587 * G + 0.114 * B)
    If Luminance < 128 Then GetContrastTextColor = RGB(255, 255, 255) Else GetContrastTextColor = RGB(0, 0, 0)
    On Error GoTo 0
End Function

' 3. MÉMOIRES
Private Sub SaveColorMemory(Zone As String, HexColor As String)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Paramètres")
    If ws Is Nothing Then Exit Sub
    Application.EnableEvents = False
    Select Case Zone
        Case "PRINCIPAL": ws.Range("AJ2").Value = HexColor
        Case "FIGURINE":  ws.Range("AK2").Value = HexColor
        Case "OPTIONS":   ws.Range("AL2").Value = HexColor
    End Select
    Application.EnableEvents = True
    On Error GoTo 0
End Sub

Private Function LoadColorMemory(Zone As String) As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Paramètres")
    If ws Is Nothing Then Exit Function
    Select Case Zone
        Case "PRINCIPAL": LoadColorMemory = Trim(ws.Range("AJ2").Value)
        Case "FIGURINE":  LoadColorMemory = Trim(ws.Range("AK2").Value)
        Case "OPTIONS":   LoadColorMemory = Trim(ws.Range("AL2").Value)
    End Select
    On Error GoTo 0
End Function

Public Sub SaveModeState(IsNight As Boolean)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Paramètres")
    If IsNight Then ws.Range("AJ3").Value = 1 Else ws.Range("AJ3").Value = 0
    On Error GoTo 0
End Sub

Public Function LoadModeState() As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Paramètres")
    If ws.Range("AJ3").Value = 1 Then LoadModeState = True Else LoadModeState = False
    On Error GoTo 0
End Function

' 4. MOTEUR D'APPLICATION GLOBAL
Private Sub AppliquerCouleursGlobales()
    Dim HexMain As String, HexFig As String, HexOpt As String
    Dim ColMain As Long, ColFig As Long, ColOpt As Long
    Dim ColOptLight As Long, ColFigLight As Long
    Dim IsNight As Boolean
    
    Dim TxtColor As Long, DataBg As Long
    Dim OrangeVif As Long: OrangeVif = RGB(255, 140, 0)
    
    On Error Resume Next
    IsNight = mod_UI_Design.IsDarkMode
    If Err.Number <> 0 Then IsNight = False
    On Error GoTo 0
    
    ' --- MODE NUIT ---------------------------------------------------------
    If IsNight Then
        Dim Noir As Long: Noir = RGB(30, 30, 30)
        Dim NoirLeger As Long: NoirLeger = RGB(55, 55, 55)
        Dim Blanc As Long: Blanc = RGB(240, 240, 240)
        
        TxtColor = Blanc
        DataBg = NoirLeger ' Les données seront sur fond gris foncé
        
        ' Principal
        Me.backColor = Noir
        If ControlExists("Frame_ThemeContainer") Then
             Me.Frame_ThemeContainer.backColor = Noir
             Me.Frame_ThemeContainer.BorderStyle = 1
             Me.Frame_ThemeContainer.BorderColor = OrangeVif
        End If
        
        ApplyWindowStyle Me.frmNouvelleFigurine, Noir, OrangeVif
        ApplyWindowStyle Me.frmOptions, Noir, OrangeVif
        ApplyWindowStyle Me.frmStatistiques, Noir, OrangeVif
        ApplyWindowStyle Me.frmConfirmation, Noir, OrangeVif
        
        ' Zones intérieures "Ton sur Ton Nuit"
        ApplyInnerStyle Me.frmNouvelleFigurine, "fraLayoutChooser", NoirLeger
        ApplyInnerStyle Me.frmStatistiques, "fraTotal", NoirLeger
        ApplyInnerStyle Me.frmStatistiques, "fraLast10Container", NoirLeger
        ApplyInnerStyle Me.frmStatistiques, "lstStats_Themes", NoirLeger
        ApplyInnerStyle Me.frmStatistiques, "lstStats_Statuts", NoirLeger
        ApplyInnerStyle Me.frmStatistiques, "lblLastAdded", NoirLeger
        
        ' Peinture Textes
        PaintControls Me, Blanc, DataBg
        PaintControls Me.frmNouvelleFigurine, Blanc, DataBg
        PaintControls Me.frmOptions, Blanc, DataBg
        PaintControls Me.frmStatistiques, Blanc, DataBg
        PaintControls Me.frmConfirmation, Blanc, DataBg
        
        m_labelActiveColor = OrangeVif
        m_labelInactiveColor = RGB(150, 150, 150)
        
    Else
        ' --- MODE JOUR ---------------------------------------------------------
        Dim NoirStd As Long: NoirStd = RGB(0, 0, 0)
        Dim BlancStd As Long: BlancStd = RGB(255, 255, 255)
        Dim OrangeBox As Long: OrangeBox = RGB(255, 140, 0)
        
        TxtColor = NoirStd
        
        HexMain = LoadColorMemory("PRINCIPAL"): If HexMain = "" Then HexMain = "#FFFFFF"
        HexFig = LoadColorMemory("FIGURINE"):   If HexFig = "" Then HexFig = "#FFFFFF"
        HexOpt = LoadColorMemory("OPTIONS"):    If HexOpt = "" Then HexOpt = "#FFFFFF"
        
        ColMain = HexToLong(HexMain)
        ColFig = HexToLong(HexFig)
        ColOpt = HexToLong(HexOpt)
        ColFigLight = GetLighterColor(ColFig, 0.05)
        ColOptLight = GetLighterColor(ColOpt, 0.05)
        
        ' DataBg = Fond pour les données (légèrement différent du fond principal)
        ' On peut utiliser ColFigLight ou un Blanc pur selon ta préférence.
        ' 444
        DataBg = GetLighterColor(ColMain, 0.5)
        
        Dim TextColMain As Long: TextColMain = GetContrastTextColor(ColMain)
        Dim TextColFig As Long: TextColFig = GetContrastTextColor(ColFig)
        Dim TextColOpt As Long: TextColOpt = GetContrastTextColor(ColOpt)
        
        ' A. Principal
        Me.backColor = ColMain
        If ControlExists("Frame_ThemeContainer") Then
            Me.Frame_ThemeContainer.backColor = ColMain
            Me.Frame_ThemeContainer.BorderStyle = 0
        End If
        ' On passe DataBg au peintre
        PaintControls Me, TextColMain, DataBg
        
        ' B. Figurine
        If ControlExists("frmNouvelleFigurine") Then
            Me.frmNouvelleFigurine.backColor = ColFig
            Me.frmNouvelleFigurine.BorderStyle = 0
            If ControlExistsInFrame(Me.frmNouvelleFigurine, "fraLayoutChooser") Then
                Me.frmNouvelleFigurine.fraLayoutChooser.backColor = ColFigLight
            End If
            PaintControls Me.frmNouvelleFigurine, TextColFig, ColFigLight
        End If
        
        ' C. Options
        If ControlExists("frmOptions") Then
            Me.frmOptions.backColor = ColOpt
            Me.frmOptions.BorderStyle = 0
            PaintControls Me.frmOptions, TextColOpt, ColOptLight
        End If
        
        ' D. Stats
        If ControlExists("frmStatistiques") Then
            With Me.frmStatistiques
                .backColor = ColOpt
                .BorderStyle = 0
                ApplyInnerStyle Me.frmStatistiques, "fraTotal", ColOptLight
                ApplyInnerStyle Me.frmStatistiques, "fraLast10Container", ColOptLight
                ApplyInnerStyle Me.frmStatistiques, "lstStats_Themes", ColOptLight
                ApplyInnerStyle Me.frmStatistiques, "lstStats_Statuts", ColOptLight
                ApplyInnerStyle Me.frmStatistiques, "lblLastAdded", ColOptLight
            End With
            PaintControls Me.frmStatistiques, TextColOpt, ColOptLight
        End If
        
        ' E. BOX JOLIE (BLANCHE + LISERÉ ORANGE)
        If ControlExists("frmConfirmation") Then
            With Me.frmConfirmation
                .backColor = RGB(255, 255, 255)
                .BorderStyle = 1
                .BorderColor = OrangeBox
                .SpecialEffect = 0
                If ControlExists("lblConfirmMessage") Then
                    .Controls("lblConfirmMessage").BackStyle = 0
                End If
                PaintControls Me.frmConfirmation, RGB(0, 0, 0), 0
            End With
        End If

        m_labelActiveColor = 0
        m_labelInactiveColor = RGB(80, 80, 80)
    End If
    
    Call UpdateAllButtonVisuals(cmbTheme.Value)
    Me.Repaint
End Sub

' 5. HELPERS VISUELS
Private Sub ApplyWindowStyle(frm As Object, BgColor As Long, BorderCol As Long)
    On Error Resume Next
    If Not frm Is Nothing Then
        frm.backColor = BgColor
        frm.BorderStyle = 1
        frm.BorderColor = BorderCol
        frm.SpecialEffect = 0
    End If
    On Error GoTo 0
End Sub

Private Sub ApplyInnerStyle(ParentFrm As Object, ctrlName As String, BgColor As Long)
    On Error Resume Next
    If Not ParentFrm.Controls(ctrlName) Is Nothing Then
        ParentFrm.Controls(ctrlName).backColor = BgColor
    End If
    On Error GoTo 0
End Sub

' 6. SUPER-PEINTRE INTELLIGENT
' (C'est lui qui fait la distinction Titre / Donnée)
Private Sub PaintControls(Container As Object, TxtColor As Long, DataBg As Long)
    Dim ctrl As Control
    On Error Resume Next
    
    For Each ctrl In Container.Controls
        
        ' --- LABELS ---
        If TypeName(ctrl) = "Label" Then
            ' On vérifie si c'est un Label de DONNÉES (qui doit avoir un fond)
            Select Case ctrl.Name
                ' Liste des noms de tes labels qui affichent des infos
                Case "lblNom", "lblNumero", "lblOrigine", "lblVersionFR", "lblStatutValeur"
                    ctrl.BackStyle = 1 ' Opaque
                    ctrl.backColor = DataBg ' Fond coloré
                    ctrl.ForeColor = TxtColor
                    
                ' Cas par défaut (Titres comme "Nom:", "Réf:"...)
                Case Else
                    If ctrl.Tag <> "NoColorChange" Then
                        ctrl.BackStyle = 0 ' Transparent
                        ctrl.ForeColor = TxtColor
                    End If
            End Select
            
        ' --- CHECKBOX / OPTION ---
        ElseIf TypeName(ctrl) = "CheckBox" Or TypeName(ctrl) = "OptionButton" Then
            ctrl.BackStyle = 0
            ctrl.ForeColor = TxtColor
            
        ' --- LISTES ---
        ElseIf TypeName(ctrl) = "ListBox" Then
            ctrl.ForeColor = TxtColor
            If DataBg <> 0 Then ctrl.backColor = DataBg
            
        ' --- FRAMES (Récursion) ---
        ElseIf TypeName(ctrl) = "Frame" Then
            ctrl.ForeColor = TxtColor
            ' On continue de peindre à l'intérieur
            PaintControls ctrl, TxtColor, DataBg
        End If
    Next ctrl
    On Error GoTo 0
End Sub

' 7. Check simple
Private Function ControlExistsInFrame(ParentFrame As Object, ctrlName As String) As Boolean
    On Error Resume Next
    ControlExistsInFrame = Not ParentFrame.Controls(ctrlName) Is Nothing
    On Error GoTo 0
End Function
' ====================================================================
' SECTION 25: GESTION DU DICTIONNAIRE ET VISIBILITÉ (VERSION FINALE)
' ====================================================================
Private Sub AppliquerDictionnaire()
    Dim wsParam As Worksheet
    Dim typeActif As String
    Dim lastRow As Long, i As Long
    Dim t1 As String, t2 As String, t3 As String
    
    On Error Resume Next
    Set wsParam = ThisWorkbook.Sheets("Paramètres")
    If wsParam Is Nothing Then Exit Sub
    On Error GoTo 0
    
    ' 1. Lecture du Type actif (Cellule AT2)
    typeActif = Trim(wsParam.Range("AT2").Value)
    If typeActif = "" Then typeActif = "Figurines"
    
    ' 2. Recherche des titres dans le tableau (Colonnes AU à AX)
    lastRow = wsParam.Cells(wsParam.Rows.count, "AU").End(xlUp).Row
    
    ' Valeurs par défaut si non trouvé
    t1 = "Nom"
    t2 = "Origine"
    t3 = "Version"
    
    For i = 2 To lastRow
        If LCase(Trim(wsParam.Cells(i, "AU").Value)) = LCase(typeActif) Then
            t1 = Trim(wsParam.Cells(i, "AV").Value)
            t2 = Trim(wsParam.Cells(i, "AW").Value)
            t3 = Trim(wsParam.Cells(i, "AX").Value)
            Exit For
        End If
    Next i
    
    ' 3. Application (Masque si tiret "-", Affiche sinon)
    ' Adapte ici si tes labels d'accueil ne sont pas Label5, 6, 7
    Call ConfigurerChamp(Me.Label5, Me.txtNom, t1)
    Call ConfigurerChamp(Me.Label6, Me.txtOrigine, t2)
    Call ConfigurerChamp(Me.Label7, Me.txtVersionFR, t3)

    ' 4. Application Fenêtre Ajout (Si elle existe)
    If ControlExists("frmNouvelleFigurine") Then
         ' Idem, vérifie les noms des labels dans ta fenêtre d'ajout
         On Error Resume Next
         Call ConfigurerChamp(Me.frmNouvelleFigurine.Controls("lblEditNom"), Me.frmNouvelleFigurine.Controls("txtNom"), t1)
         Call ConfigurerChamp(Me.frmNouvelleFigurine.Controls("lblEditOrigine"), Me.frmNouvelleFigurine.Controls("txtOrigine"), t2)
         Call ConfigurerChamp(Me.frmNouvelleFigurine.Controls("lblEditVersion"), Me.frmNouvelleFigurine.Controls("txtVersionFR"), t3)
         On Error GoTo 0
    End If
End Sub

' Helper pour masquer/afficher
Private Sub ConfigurerChamp(lbl As Object, txt As Object, Titre As String)
    On Error Resume Next
    If Titre = "" Or Titre = "-" Or UCase(Titre) = "N/A" Then
        If Not lbl Is Nothing Then lbl.Visible = False
        If Not txt Is Nothing Then txt.Visible = False
    Else
        If Not lbl Is Nothing Then
            lbl.Visible = True
            lbl.Caption = Titre & " :"
        End If
        If Not txt Is Nothing Then txt.Visible = True
    End If
    On Error GoTo 0
End Sub
