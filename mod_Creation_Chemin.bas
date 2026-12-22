Attribute VB_Name = "mod_Creation_Chemin"
Option Compare Database
Option Explicit

'===============================================================================
' Module TEMPORAIRE : crée la fenêtre F_Synerlink_Chemin
' (chemin complet d'une ligne d'arborescence + bouton pour développer l'arbre).
' Lancer une fois CreerFormulaireChemin depuis la fenêtre Exécution (Ctrl+G),
' puis supprimer ce module.
'===============================================================================

Public Sub CreerFormulaireChemin()
    Const NOM As String = "F_Synerlink_Chemin"
    Const CM As Long = 567                      ' 1 cm en twips
    Dim frm As Form, ctl As Control
    Dim nomTemp As String, code As String

    On Error Resume Next
    DoCmd.Close acForm, NOM, acSaveNo
    DoCmd.DeleteObject acForm, NOM
    On Error GoTo 0

    Set frm = CreateForm()
    nomTemp = frm.Name
    With frm
        .Caption = "Chemin dans l'arborescence"
        .RecordSelectors = False
        .NavigationButtons = False
        .DividingLines = False
        .ScrollBars = 0
        .PopUp = True
        .Modal = True
        .AutoCenter = True
        .AutoResize = True
        .Width = 14.5 * CM
        .Section(acDetail).Height = 8.6 * CM
        .OnLoad = "[Event Procedure]"
    End With

    ' Numéro d'arborescence
    Set ctl = CreateControl(nomTemp, acLabel, acDetail, , , 0.3 * CM, 0.35 * CM, 2.6 * CM, 0.5 * CM)
    ctl.Name = "lblArbo"
    ctl.Caption = "Arborescence :"
    ctl.FontBold = True
    Set ctl = CreateControl(nomTemp, acTextBox, acDetail, , , 3 * CM, 0.3 * CM, 4 * CM, 0.55 * CM)
    ctl.Name = "txtArbo"
    ctl.Locked = True

    ' Chemin complet, un niveau par ligne
    Set ctl = CreateControl(nomTemp, acTextBox, acDetail, , , 0.3 * CM, 1.1 * CM, 13.9 * CM, 6.2 * CM)
    ctl.Name = "txtChemin"
    ctl.Locked = True                           ' lecture seule, mais le texte reste copiable
    ctl.ScrollBars = 2                          ' verticale
    ctl.FontName = "Consolas"                   ' police à chasse fixe : retraits bien alignés
    ctl.FontSize = 10

    ' Boutons
    Set ctl = CreateControl(nomTemp, acCommandButton, acDetail, , , 6 * CM, 7.6 * CM, 5 * CM, 0.75 * CM)
    ctl.Name = "BP_Developper"
    ctl.Caption = "Développer dans l'arbre"
    ctl.OnClick = "[Event Procedure]"
    Set ctl = CreateControl(nomTemp, acCommandButton, acDetail, , , 11.2 * CM, 7.6 * CM, 3 * CM, 0.75 * CM)
    ctl.Name = "BP_Fermer"
    ctl.Caption = "Fermer"
    ctl.Cancel = True                           ' la touche Échap ferme aussi la fenêtre
    ctl.OnClick = "[Event Procedure]"

    ' Code de la fenêtre
    code = ""
    code = code & "' OpenArgs = valeur d'arborescence de la ligne cliquée (ex. 1.1.1.1.2)" & vbCrLf
    code = code & "Private Sub Form_Load()" & vbCrLf
    code = code & "    Me.txtArbo = Nz(Me.OpenArgs, """")" & vbCrLf
    code = code & "    Me.txtChemin = CheminArbo(Nz(Me.OpenArgs, """"))" & vbCrLf
    code = code & "End Sub" & vbCrLf & vbCrLf
    code = code & "Private Sub BP_Developper_Click()" & vbCrLf
    code = code & "    If CurrentProject.AllForms(""F_Synerlink"").IsLoaded Then" & vbCrLf
    code = code & "        Forms(""F_Synerlink"").AfficherDansArbre Nz(Me.txtArbo, """")" & vbCrLf
    code = code & "    End If" & vbCrLf
    code = code & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    code = code & "End Sub" & vbCrLf & vbCrLf
    code = code & "Private Sub BP_Fermer_Click()" & vbCrLf
    code = code & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    code = code & "End Sub"
    frm.HasModule = True
    frm.Module.AddFromString code

    DoCmd.Close acForm, nomTemp, acSaveYes
    DoCmd.Rename NOM, acForm, nomTemp
    MsgBox "Formulaire " & NOM & " créé.", vbInformation
End Sub
