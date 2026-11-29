Option Strict On
Option Explicit On

Imports System.Drawing
Imports System.IO
Imports System.IO.Compression
Imports System.Windows.Forms
Imports iTextSharp.text.pdf
Imports iTextSharp.text.pdf.parser

Public Class Form1

    Private txtFichier As TextBox
    Private txtDossier As TextBox
    Private btnChoisirFichier As Button
    Private btnChoisirDossier As Button
    Private btnExtraire As Button
    Private btnQuitter As Button
    Private progressBar As ProgressBar
    Private lblEtat As Label
    Private txtJournal As RichTextBox

    ' Couleurs du thème
    Private ReadOnly CouleurFond As Color =
        Color.FromArgb(25, 28, 36)

    Private ReadOnly CouleurPanneau As Color =
        Color.FromArgb(35, 40, 52)

    Private ReadOnly CouleurChamp As Color =
        Color.FromArgb(48, 54, 69)

    Private ReadOnly CouleurBleu As Color =
        Color.FromArgb(45, 140, 240)

    Private ReadOnly CouleurVert As Color =
        Color.FromArgb(40, 180, 120)

    Private ReadOnly CouleurOrange As Color =
        Color.FromArgb(240, 150, 50)

    Private ReadOnly CouleurRouge As Color =
        Color.FromArgb(220, 70, 80)

    Private ReadOnly CouleurTexte As Color =
        Color.FromArgb(235, 238, 245)

    Private ReadOnly CouleurTexteSecondaire As Color =
        Color.FromArgb(170, 180, 195)

    Private Sub Form1_Load(
        sender As Object,
        e As EventArgs) Handles MyBase.Load

        ConstruireInterface()

    End Sub

    Private Sub ConstruireInterface()

        Me.Text = "Extraction des images"
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.Size = New Size(900, 650)
        Me.MinimumSize = New Size(850, 600)
        Me.BackColor = CouleurFond
        Me.ForeColor = CouleurTexte
        Me.Font = New Font("Segoe UI", 10.0F)
        Me.FormBorderStyle = FormBorderStyle.FixedSingle
        Me.MaximizeBox = False

        Dim titre As New Label With {
            .Text = "Extraction des images",
            .Location = New Point(30, 25),
            .Size = New Size(800, 45),
            .Font = New Font(
                "Segoe UI",
                23.0F,
                FontStyle.Bold),
            .ForeColor = CouleurBleu
        }

        Me.Controls.Add(titre)

        Dim sousTitre As New Label With {
            .Text = "PDF, Word, Excel, PowerPoint, OpenOffice et LibreOffice",
            .Location = New Point(34, 72),
            .Size = New Size(800, 28),
            .ForeColor = CouleurTexteSecondaire
        }

        Me.Controls.Add(sousTitre)

        Dim panneau As New Panel With {
            .Location = New Point(30, 115),
            .Size = New Size(825, 205),
            .BackColor = CouleurPanneau
        }

        Me.Controls.Add(panneau)

        Dim lblFichier As New Label With {
            .Text = "Fichier à traiter",
            .Location = New Point(25, 20),
            .Size = New Size(220, 28),
            .ForeColor = CouleurTexte
        }

        panneau.Controls.Add(lblFichier)

        txtFichier = New TextBox With {
            .Location = New Point(25, 52),
            .Size = New Size(625, 32),
            .BackColor = CouleurChamp,
            .ForeColor = CouleurTexte,
            .BorderStyle = BorderStyle.FixedSingle
        }

        panneau.Controls.Add(txtFichier)

        btnChoisirFichier = CreerBouton(
            "Parcourir...",
            CouleurBleu,
            New Point(665, 50),
            New Size(130, 36))

        AddHandler btnChoisirFichier.Click,
            AddressOf ChoisirFichier

        panneau.Controls.Add(btnChoisirFichier)

        Dim lblDossier As New Label With {
            .Text = "Dossier de sortie",
            .Location = New Point(25, 105),
            .Size = New Size(220, 28),
            .ForeColor = CouleurTexte
        }

        panneau.Controls.Add(lblDossier)

        txtDossier = New TextBox With {
            .Location = New Point(25, 137),
            .Size = New Size(625, 32),
            .BackColor = CouleurChamp,
            .ForeColor = CouleurTexte,
            .BorderStyle = BorderStyle.FixedSingle
        }

        panneau.Controls.Add(txtDossier)

        btnChoisirDossier = CreerBouton(
            "Parcourir...",
            CouleurOrange,
            New Point(665, 135),
            New Size(130, 36))

        AddHandler btnChoisirDossier.Click,
            AddressOf ChoisirDossier

        panneau.Controls.Add(btnChoisirDossier)

        btnExtraire = CreerBouton(
            "EXTRAIRE LES IMAGES",
            CouleurVert,
            New Point(30, 345),
            New Size(255, 48))

        AddHandler btnExtraire.Click,
            AddressOf Extraire

        Me.Controls.Add(btnExtraire)

        btnQuitter = CreerBouton(
            "QUITTER",
            CouleurRouge,
            New Point(695, 345),
            New Size(160, 48))

        AddHandler btnQuitter.Click,
            AddressOf QuitterApplication

        Me.Controls.Add(btnQuitter)

        progressBar = New ProgressBar With {
            .Location = New Point(30, 420),
            .Size = New Size(825, 25),
            .Style = ProgressBarStyle.Continuous
        }

        Me.Controls.Add(progressBar)

        lblEtat = New Label With {
            .Text = "Prêt",
            .Location = New Point(30, 455),
            .Size = New Size(825, 28),
            .ForeColor = CouleurTexteSecondaire
        }

        Me.Controls.Add(lblEtat)

        txtJournal = New RichTextBox With {
            .Location = New Point(30, 490),
            .Size = New Size(825, 95),
            .BackColor = Color.FromArgb(18, 20, 26),
            .ForeColor = Color.LightGray,
            .BorderStyle = BorderStyle.FixedSingle,
            .ReadOnly = True,
            .Font = New Font("Consolas", 9.0F)
        }

        Me.Controls.Add(txtJournal)

    End Sub

    Private Function CreerBouton(
        texte As String,
        couleur As Color,
        position As Point,
        taille As Size) As Button

        Dim bouton As New Button With {
            .Text = texte,
            .Location = position,
            .Size = taille,
            .BackColor = couleur,
            .ForeColor = Color.White,
            .FlatStyle = FlatStyle.Flat,
            .Font = New Font(
                "Segoe UI",
                9.0F,
                FontStyle.Bold),
            .Cursor = Cursors.Hand,
            .UseVisualStyleBackColor = False
        }

        bouton.FlatAppearance.BorderSize = 0

        AddHandler bouton.MouseEnter,
            Sub(sender As Object, e As EventArgs)
                bouton.BackColor =
                    EclaircirCouleur(couleur, 25)
            End Sub

        AddHandler bouton.MouseLeave,
            Sub(sender As Object, e As EventArgs)
                bouton.BackColor = couleur
            End Sub

        Return bouton

    End Function

    Private Function EclaircirCouleur(
        couleur As Color,
        valeur As Integer) As Color

        Return Color.FromArgb(
            Math.Min(255, couleur.R + valeur),
            Math.Min(255, couleur.G + valeur),
            Math.Min(255, couleur.B + valeur))

    End Function

    Private Sub ChoisirFichier(
        sender As Object,
        e As EventArgs)

        Using dialogue As New OpenFileDialog()

            dialogue.Title =
                "Sélectionner un fichier"

            dialogue.Multiselect = False

            dialogue.Filter =
                "Formats pris en charge|" &
                "*.pdf;*.docx;*.odt;*.xlsx;*.ods;" &
                "*.pptx;*.odp|" &
                "PDF (*.pdf)|*.pdf|" &
                "Word (*.docx)|*.docx|" &
                "OpenDocument Writer (*.odt)|*.odt|" &
                "Excel (*.xlsx)|*.xlsx|" &
                "OpenDocument Calc (*.ods)|*.ods|" &
                "PowerPoint (*.pptx)|*.pptx|" &
                "OpenDocument Impress (*.odp)|*.odp|" &
                "Tous les fichiers (*.*)|*.*"

            If dialogue.ShowDialog() =
                DialogResult.OK Then

                txtFichier.Text =
                    dialogue.FileName

                Dim dossierParent As String =
                    System.IO.Path.GetDirectoryName(
                        dialogue.FileName)

                If String.IsNullOrWhiteSpace(
                    txtDossier.Text) Then

                    txtDossier.Text =
                        System.IO.Path.Combine(
                            dossierParent,
                            "ImagesExtraites")

                End If

                AjouterJournal(
                    "Fichier sélectionné : " &
                    dialogue.FileName,
                    Color.LightBlue)

            End If

        End Using

    End Sub

    Private Sub ChoisirDossier(
        sender As Object,
        e As EventArgs)

        Using dialogue As New FolderBrowserDialog()

            dialogue.Description =
                "Sélectionner le dossier de sortie"

            If dialogue.ShowDialog() =
                DialogResult.OK Then

                txtDossier.Text =
                    dialogue.SelectedPath

                AjouterJournal(
                    "Dossier de sortie : " &
                    dialogue.SelectedPath,
                    Color.LightGreen)

            End If

        End Using

    End Sub

    Private Sub Extraire(
        sender As Object,
        e As EventArgs)

        If String.IsNullOrWhiteSpace(
            txtFichier.Text) Then

            AfficherAvertissement(
                "Sélectionnez un fichier à traiter.")

            Return
        End If

        If Not File.Exists(txtFichier.Text) Then

            AfficherErreur(
                "Le fichier sélectionné est introuvable.")

            Return
        End If

        If String.IsNullOrWhiteSpace(
            txtDossier.Text) Then

            AfficherAvertissement(
                "Sélectionnez un dossier de sortie.")

            Return
        End If

        Try
            If Not Directory.Exists(txtDossier.Text) Then
                Directory.CreateDirectory(txtDossier.Text)
            End If

            btnExtraire.Enabled = False
            progressBar.Value = 0
            txtJournal.Clear()
            lblEtat.Text = "Analyse du fichier..."

            Dim extension As String =
                System.IO.Path.GetExtension(
                    txtFichier.Text).ToLowerInvariant()

            Dim nombreImages As Integer

            Select Case extension

                Case ".pdf"

                    nombreImages =
                        ExtraireImagesPdf(
                            txtFichier.Text,
                            txtDossier.Text)

                Case ".docx",
                     ".odt",
                     ".xlsx",
                     ".ods",
                     ".pptx",
                     ".odp"

                    nombreImages =
                        ExtraireImagesArchive(
                            txtFichier.Text,
                            txtDossier.Text)

                Case ".doc",
                     ".xls",
                     ".ppt"

                    Throw New ApplicationException(
                        "Les anciens formats DOC, XLS et PPT " &
                        "doivent être convertis en DOCX, XLSX ou PPTX.")

                Case Else

                    Throw New ApplicationException(
                        "Format non pris en charge.")

            End Select

            progressBar.Value = 100

            lblEtat.Text =
                nombreImages.ToString() &
                " image(s) extraite(s)."

            AjouterJournal(
                "Extraction terminée.",
                Color.LightGreen)

            MessageBox.Show(
                nombreImages.ToString() &
                " image(s) ont été extraites.",
                "Extraction terminée",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information)

        Catch ex As Exception

            lblEtat.Text = "Erreur pendant l'extraction."

            AjouterJournal(
                "Erreur : " & ex.Message,
                Color.OrangeRed)

            AfficherErreur(ex.Message)

        Finally

            btnExtraire.Enabled = True

        End Try

    End Sub

    Private Function ExtraireImagesPdf(
        cheminPdf As String,
        dossierSortie As String) As Integer

        Dim lecteur As New PdfReader(cheminPdf)
        Dim compteur As Integer = 0

        Try
            Dim nombrePages As Integer =
                lecteur.NumberOfPages

            For numeroPage As Integer =
                1 To nombrePages

                Dim progression As Integer =
                    CInt(
                        numeroPage /
                        CDbl(nombrePages) *
                        100)

                progressBar.Value =
                    Math.Min(
                        100,
                        Math.Max(0, progression))

                lblEtat.Text =
                    "Analyse de la page " &
                    numeroPage.ToString() &
                    " sur " &
                    nombrePages.ToString()

                Application.DoEvents()

                Dim page As PdfDictionary =
                    lecteur.GetPageN(numeroPage)

                Dim ressources As PdfDictionary =
                    page.GetAsDict(PdfName.RESOURCES)

                If ressources Is Nothing Then
                    Continue For
                End If

                Dim xobjects As PdfDictionary =
                    ressources.GetAsDict(
                        PdfName.XOBJECT)

                If xobjects Is Nothing Then
                    Continue For
                End If

                For Each nomObjet As PdfName In
                    xobjects.Keys

                    Dim referenceObjet As PdfObject =
                        xobjects.Get(nomObjet)

                    Dim objet As PdfObject =
                        PdfReader.GetPdfObject(
                            referenceObjet)

                    If Not TypeOf objet Is PRStream Then
                        Continue For
                    End If

                    Dim flux As PRStream =
                        DirectCast(objet, PRStream)

                    Dim sousType As PdfName =
                        flux.GetAsName(
                            PdfName.SUBTYPE)

                    If Not PdfName.IMAGE.Equals(
                        sousType) Then

                        Continue For
                    End If

                    Dim imagePdf As New PdfImageObject(flux)

                    Dim donnees() As Byte =
                        imagePdf.GetImageAsBytes()

                    If donnees Is Nothing OrElse
                       donnees.Length = 0 Then

                        Continue For
                    End If

                    compteur += 1

                    Dim extension As String =
                        DeterminerExtension(imagePdf)

                    Dim nomFichier As String =
                        String.Format(
                            "page_{0:000}_image_{1:000}.{2}",
                            numeroPage,
                            compteur,
                            extension)

                    Dim cheminImage As String =
                        System.IO.Path.Combine(
                            dossierSortie,
                            nomFichier)

                    File.WriteAllBytes(
                        cheminImage,
                        donnees)

                    AjouterJournal(
                        "Image extraite : " &
                        nomFichier,
                        Color.LightGreen)

                Next

            Next

        Finally

            lecteur.Close()

        End Try

        Return compteur

    End Function

    Private Function ExtraireImagesArchive(
        cheminFichier As String,
        dossierSortie As String) As Integer

        Dim compteur As Integer = 0

        Using archive As ZipArchive =
            ZipFile.OpenRead(cheminFichier)

            For Each entree As ZipArchiveEntry In
                archive.Entries

                If String.IsNullOrWhiteSpace(
                    entree.Name) Then

                    Continue For
                End If

                Dim nom As String =
                    entree.Name.ToLowerInvariant()

                If Not EstUneImage(nom) Then
                    Continue For
                End If

                compteur += 1

                Dim extension As String =
                    System.IO.Path.GetExtension(
                        entree.Name)

                Dim nomFichier As String =
                    String.Format(
                        "image_{0:000}{1}",
                        compteur,
                        extension)

                Dim cheminImage As String =
                    System.IO.Path.Combine(
                        dossierSortie,
                        nomFichier)

                entree.ExtractToFile(
                    cheminImage,
                    True)

                AjouterJournal(
                    "Image extraite : " &
                    nomFichier,
                    Color.LightGreen)

            Next

        End Using

        Return compteur

    End Function

    Private Function EstUneImage(
        nomFichier As String) As Boolean

        Return nomFichier.EndsWith(".jpg") OrElse
               nomFichier.EndsWith(".jpeg") OrElse
               nomFichier.EndsWith(".png") OrElse
               nomFichier.EndsWith(".gif") OrElse
               nomFichier.EndsWith(".bmp") OrElse
               nomFichier.EndsWith(".tif") OrElse
               nomFichier.EndsWith(".tiff") OrElse
               nomFichier.EndsWith(".webp") OrElse
               nomFichier.EndsWith(".svg") OrElse
               nomFichier.EndsWith(".emf") OrElse
               nomFichier.EndsWith(".wmf")

    End Function

    Private Function DeterminerExtension(
        imagePdf As PdfImageObject) As String

        Dim format As String =
            imagePdf.GetFileType()

        If String.IsNullOrWhiteSpace(format) Then
            Return "bin"
        End If

        format =
            format.ToLowerInvariant().TrimStart("."c)

        Select Case format

            Case "jpg", "jpeg"
                Return "jpg"

            Case "png"
                Return "png"

            Case "jp2", "jpx"
                Return "jp2"

            Case "tif", "tiff"
                Return "tiff"

            Case Else
                Return format

        End Select

    End Function

    Private Sub AjouterJournal(
        message As String,
        couleur As Color)

        If txtJournal Is Nothing Then
            Return
        End If

        txtJournal.SelectionStart =
            txtJournal.TextLength

        txtJournal.SelectionColor = couleur

        txtJournal.AppendText(
            DateTime.Now.ToString("HH:mm:ss") &
            " - " &
            message &
            Environment.NewLine)

        txtJournal.ScrollToCaret()

    End Sub

    Private Sub AfficherAvertissement(
        message As String)

        MessageBox.Show(
            message,
            "Information",
            MessageBoxButtons.OK,
            MessageBoxIcon.Warning)

    End Sub

    Private Sub AfficherErreur(
        message As String)

        MessageBox.Show(
            message,
            "Erreur",
            MessageBoxButtons.OK,
            MessageBoxIcon.Error)

    End Sub

    Private Sub QuitterApplication(
        sender As Object,
        e As EventArgs)

        Me.Close()

    End Sub

End Class
