VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Dataformat 
   Caption         =   "Memoire de din d'etudes"
   ClientHeight    =   10620
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   19500
   OleObjectBlob   =   "Dataformat.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Dataformat"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub bntPrint_Click()

End Sub

' USERFORM VBA CALCUL LGV/CLASSIQUE
' ==========================================================



' ==========================================================
' CHANGEMENT CATEGORIE
' ==========================================================
Private Sub cboCategorie_Change()

    With Me.txtVitesse
        .Clear
        
        If Me.cboCategorie.Value = "Classique" Then
            .AddItem "220"
            .AddItem "210"
            .AddItem "200"
            .AddItem "180"
            .AddItem "170"
        ElseIf Me.cboCategorie.Value = "LGV" Then
            .AddItem "350"
            .AddItem "320"
            .AddItem "300"
            .AddItem "270"
            .AddItem "230"
        End If
        
    End With
    
    Call ClearFields

End Sub



Private Sub Hasnae_Click()

End Sub

Private Sub txtK_Change()

End Sub

Private Sub txtLR_Normal_Change()

End Sub

Private Sub txtRminExc_Change()

End Sub

' ==========================================================
' INITIALISATION
' ==========================================================
Private Sub UserForm_Initialize()

    With Me.txtVitesse
        .Clear
        .AddItem "350": .AddItem "320": .AddItem "300": .AddItem "270"
        .AddItem "230": .AddItem "220": .AddItem "210": .AddItem "200"
        .AddItem "180": .AddItem "170"
    End With
    
    With Me.cboCategorie
        .Clear
        .AddItem "Classique"
        .AddItem "LGV"
        .ListIndex = 0
    End With

    Call cboCategorie_Change

End Sub

' ==========================================================
' CALCUL AUTOMATIQUE
' ==========================================================
Private Sub txtVitesse_AfterUpdate()

    Dim v As Double, K As Double, Inorm As Double, Iexc As Double
    Dim RN As Double, RE As Double
    Dim Cat As String
    
    v = Val(Replace(Me.txtVitesse.Value, ",", "."))
    Cat = Me.cboCategorie.Value
    
    If v <= 0 Then
        Call ClearFields
        Exit Sub
    End If

    Me.txtDmax.Value = 160

    ' -------------------
    ' Définition paramètres selon catégorie
    ' -------------------
    If Cat = "Classique" Then
        Select Case v
            Case 170, 180, 200
                K = 6 * (v ^ 2): Inorm = 150: Iexc = 165
            Case 210, 220
                K = 6 * (v ^ 2): Inorm = 140: Iexc = 165
            Case Else
                K = 6 * (v ^ 2): Inorm = 150: Iexc = 165
        End Select
        
        RN = 200
        RE = 150

    ElseIf Cat = "LGV" Then
        Select Case v
            Case 230: K = 390000: Inorm = 110: Iexc = 140
            Case 270: K = 576000: Inorm = 100: Iexc = 130
            Case 300: K = 720000: Inorm = 80: Iexc = 100
            Case 320: K = 850000: Inorm = 75: Iexc = 90
            Case 350: K = 1100000: Inorm = 65: Iexc = 80
            Case Else: K = 6 * (v ^ 2): Inorm = 60: Iexc = 80
        End Select
        
        RN = Int((11.8 * (v ^ 2)) / (160 + Inorm)) + 1
        RE = Int((11.8 * (v ^ 2)) / (180 + Iexc)) + 1
    End If

    ' -------------------
    ' Affichage des valeurs calculées
    ' -------------------
    Me.txtK.Value = K
    Me.txtInormale.Value = Inorm
    Me.txtIexc.Value = Iexc
    Me.txtVarDevNor.Value = Round(180 / v, 2)
    Me.txtVarDevExc.Value = Round(216 / v, 2)
    Me.txtRminNormal.Value = RN
    Me.txtRminExc.Value = RE
    
    ' -------------------
    ' Rayon vertical (profil en long)
    ' -------------------
    Dim RR_N As Double, RR_E As Double, RR_R As Variant
    Dim LR_N As Variant, LR_E As Variant
    
    If Cat = "LGV" Then
        
        ' ===== Rayons verticaux (normes LGV) =====
        Select Case v
            Case 230
                RR_R = 16000: RR_N = 10000: RR_E = 8000
            Case 270
                RR_R = 19000: RR_N = 12500: RR_E = 11000
            Case 300
                RR_R = 25000: RR_N = 15500: RR_E = 13000
            Case 320
                RR_R = 25000: RR_N = 18000: RR_E = 15000
            Case 350
                RR_R = 25000: RR_N = 21000: RR_E = 18000
            Case Else
                RR_R = 25000
                RR_N = 15000
                RR_E = 12000
        End Select
    
    Else
        ' ===== Classique =====
        RR_N = 0.35 * v * v
        RR_E = 0.25 * v * v
        RR_R = "-"
    End If
    
    ' -------------------
    ' Longueur de raccordement (FORMULE EXCEL)
    ' -------------------
    
    ' Normal
    If v >= 230 Then
        LR_N = Application.WorksheetFunction.RoundUp(v / 2.5, 0)
    Else
        LR_N = Application.WorksheetFunction.RoundUp(v / 2, 0)
    End If
    
    ' Exceptionnel
    If v <= 220 Then
        LR_E = Application.WorksheetFunction.RoundUp(v / 2.5, 0)
    Else
        LR_E = "-"
    End If
    
    ' -------------------
    ' Affichage avec arrondi supérieur
    ' -------------------
    
    Me.txtRR_Normal.Value = Application.WorksheetFunction.RoundUp(RR_N, 0)
    Me.txtRR_Exceptionnel.Value = Application.WorksheetFunction.RoundUp(RR_E, 0)
    
    If RR_R <> "" Then
            If Me.cboCategorie.Value = "LGV" Then
        
        Me.txtRR_Recommande.Value = Application.WorksheetFunction.RoundUp(RR_R, 0)
        
        Else
        
        Me.txtRR_Recommande.Value = "-"
        
        End If
        Else
            Me.txtRR_Recommande.Value = ""
        End If
    
    Me.txtLR_Normal.Value = LR_N
    Me.txtLR_Exceptionnel.Value = LR_E
    
    End Sub

    ' ==========================================================
    ' VERIFICATION RP
    ' ==========================================================
Private Sub btnVerification_Click()

    ' ===== Vérification saisie =====
    If Me.txtVitesse.Value = "" Or Not IsNumeric(Me.txtVitesse.Value) Then
        MsgBox "??? ?????? ???? ????"
        Exit Sub
    End If
    
    If Me.txtRayonProjete.Value = "" Or Not IsNumeric(Me.txtRayonProjete.Value) Then
        MsgBox "??? Rayon projeté"
        Exit Sub
    End If

    ' ===== Déclarations =====
    Dim v As Double, RP_proj As Double, K As Double
    Dim d_th As Double, d_KR As Double, d_calc As Double, d_aff As Double, I_p As Double
    Dim RminN As Double, RminE As Double
    Dim varInsNorm As Double, varInsExc As Double
    Dim varDevNorm As Double, varDevExc As Double
    Dim RP_N_I As Double, RP_N_D As Double, RP_E_I As Double, RP_E_D As Double
    Dim RP_Final_Normal As Double, RP_Final_Excep As Double
    Dim RPminNorm_Lim As Double

    ' ===== Lecture =====
    v = CDbl(Replace(Me.txtVitesse.Value, ",", "."))
    RP_proj = CDbl(Replace(Me.txtRayonProjete.Value, ",", "."))
    
    K = Val(Me.txtK.Value)
    RminN = Val(Me.txtRminNormal.Value)
    RminE = Val(Me.txtRminExc.Value)
    varDevNorm = 180 / v
    varDevExc = 216 / v

    ' ===== Sécurité division =====
    If varDevNorm = 0 Or varDevExc = 0 Then
        MsgBox "Erreur: division par zéro"
        Exit Sub
    End If

    varInsNorm = 30
    varInsExc = 50

    ' ===== Vérification conformité =====
    If RP_proj >= RminN Then
        Me.txtVerdict.Value = "Conforme"
    ElseIf RP_proj >= RminE Then
        Me.txtVerdict.Value = "Conforme Exceptionnel"
    Else
        Me.txtVerdict.Value = "Hors Norme"
        Exit Sub
    End If

    ' ==========================================================
    ' ===== CALCUL DEVERS =====
    ' ==========================================================
    d_th = 11.8 * (v ^ 2 / RP_proj)
    d_KR = K / RP_proj

    ' calcul réel (sans arrondi)
    d_calc = WorksheetFunction.Min(d_th, d_KR, 180)

    ' affichage arrondi seulement
    d_aff = Round(d_calc / 5, 0) * 5

    I_p = d_th - d_calc

    ' stabilité
    If Abs(I_p) < 1 Then I_p = 0

    Me.txtDpropose.Value = d_aff
    Me.txtIproposee.Value = Round(I_p, 2)

    ' ==========================================================
    ' ===== CALCUL RP MINIMUM =====
    ' ==========================================================

    ' ---- NORMAL ----
    RP_N_D = d_calc / varDevNorm
    
    If I_p <= 0 Then
        RP_N_I = RP_N_D
    Else
        RP_N_I = (I_p * v) / (3.6 * varInsNorm)
    End If

    ' ---- LIMITE ----
    If v >= 230 And v <= 300 Then
        RPminNorm_Lim = v / 1.5
    ElseIf v > 300 Then
        RPminNorm_Lim = 50
    Else
        RPminNorm_Lim = 30
    End If

    ' ---- EXCEPTIONNEL ----
    RP_E_D = d_calc / varDevExc
    
    If I_p <= 0 Then
        RP_E_I = RP_E_D
    Else
        RP_E_I = (I_p * v) / (3.6 * varInsExc)
    End If

    ' ---- RESULTATS ----
    RP_Final_Normal = Application.Max(RP_N_D, RP_N_I, RPminNorm_Lim)
    RP_Final_Excep = Application.Max(RP_E_D, RP_E_I)

    ' ===== Affichage propre =====
    Me.txtRPminNormal.Value = Application.WorksheetFunction.RoundUp(RP_Final_Normal, 0)
    Me.txtRPminExcep.Value = Application.WorksheetFunction.RoundUp(RP_Final_Excep, 0)

End Sub

' ==========================================================
' CLEAR FIELDS
' ==========================================================
Sub ClearFields()
    Me.txtK = ""
    Me.txtInormale = ""
    Me.txtIexc = ""
    Me.txtVarDevNor = ""
    Me.txtVarDevExc = ""
    Me.txtRminNormal = ""
    Me.txtRminExc = ""
    Me.txtVerdict = ""
    Me.txtDpropose = ""
    Me.txtIproposee = ""
    Me.txtRPminNormal = ""
    Me.txtRPminExcep = ""
    
    Me.txtRR_Normal = ""
    Me.txtRR_Exceptionnel = ""
    Me.txtRR_Recommande = ""
    Me.txtLR_Normal = ""
    Me.txtLR_Exceptionnel = ""
End Sub

' ==========================================================
' RESET FORM
' ==========================================================
Private Sub btnReset_Click()
    Call ClearFields
    Me.cboCategorie.ListIndex = 0
    Call cboCategorie_Change
    Me.txtVitesse = ""
    Me.txtRayonProjete = ""
End Sub

Private Sub btnPrint_Click()
    ' ??????? ??????? ??????? ?? ???????? ?????? ?????? ?????? ??
    Call ImprimerRapportLGV(Me)
End Sub
   
