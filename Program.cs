using System.Globalization;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using UglyToad.PdfPig;
using UglyToad.PdfPig.DocumentLayoutAnalysis.WordExtractor;

// ======================================================
// STRUTTURE DATI
// ======================================================

record Voce(string Nome, decimal Subtotale);

record Ddt(string Riferimento, List<Voce> Voci, decimal Totale)
{
    public decimal Somma => Voci.Sum(v => v.Subtotale);

    public bool Ok => Somma + Totale == 0m;
}

record Riga(string Testo, bool Grassetto);

// ======================================================
// ESTRAZIONE DATI DAL PDF
// ======================================================

static class Estrazione
{
    // Ricostruisce le righe del PDF in ordine di lettura.
    public static Ddt Leggi(string path)
    {
        using var pdf = PdfDocument.Open(path);

        var righe = new List<Riga>();

        foreach (var pagina in pdf.GetPages())
        {
            var parole = pagina
                .GetWords(NearestNeighbourWordExtractor.Instance)
                .OrderByDescending(w => w.BoundingBox.Bottom)
                .ToList();

            while (parole.Count > 0)
            {
                var y = parole[0].BoundingBox.Bottom;

                var gruppo = parole
                    .Where(w =>
                        Math.Abs(w.BoundingBox.Bottom - y) <= 3)
                    .OrderBy(w => w.BoundingBox.Left)
                    .ToList();

                foreach (var w in gruppo)
                    parole.Remove(w);

                string testo = string.Join(
                    " ", gruppo.Select(w => w.Text));

                var lettere = gruppo
                    .SelectMany(w => w.Letters)
                    .ToList();

                // Riconoscimento del grassetto.
                int lettereGrassetto = lettere.Count(l =>
                    Regex.IsMatch(
                        l.FontName ?? "",
                        "bold|black|demi|heavy",
                        RegexOptions.IgnoreCase));

                bool grassetto =
                    lettere.Count > 0 &&
                    lettereGrassetto >= lettere.Count * 0.8;

                righe.Add(new Riga(testo, grassetto));
            }
        }

        return Analizza(righe);
    }

    // Riconosce la parola Subtotale anche se contiene
    // spazi anomali tra le lettere.
    private static bool IsSubtotale(string testo)
    {
        return Regex.IsMatch(
            testo.Trim(),
            @"^S\s*U\s*B\s*T\s*O\s*T\s*A\s*L\s*E\b",
            RegexOptions.IgnoreCase);
    }

    // Estrae l'importo presente a destra della riga.
    private static decimal LeggiImporto(string testo)
    {
        var m = Regex.Match(
            testo,
            @"(-?\d[\d.]*,\d{2})\s*€?\s*$");

        if (!m.Success)
        {
            throw new FormatException(
                "Importo non riconosciuto: " + testo);
        }

        return Math.Abs(decimal.Parse(
            m.Groups[1].Value,
            CultureInfo.GetCultureInfo("it-IT")));
    }

    // Verifica se una riga contiene un nominativo.
    private static bool IsNominativo(Riga riga)
    {
        string t = riga.Testo.Trim();

        if (!riga.Grassetto)
            return false;

        // Esclude le intestazioni interamente maiuscole.
        if (t.Equals(t.ToUpperInvariant()))
            return false;

        // Ammette nomi composti, apostrofi e trattini.
        if (!Regex.IsMatch(
            t,
            @"^[\p{L}]+(?:[ '\-’][\p{L}]+){1,7}$"))
        {
            return false;
        }

        // Esclude le intestazioni del documento.
        if (Regex.IsMatch(
            t,
            @"^(Documento di trasporto|Data ordine|Firma |Metodo di invio|Totale generale|Quantità|Descrizione|Subtotale)",
            RegexOptions.IgnoreCase))
        {
            return false;
        }

        return true;
    }

    // ==================================================
    // ANALISI DELLE RIGHE
    // ==================================================

    public static Ddt Analizza(List<Riga> righe)
    {
        // 1. Estrazione del riferimento spedizione.
        var riferimento = Regex.Match(
            string.Join("\n", righe.Select(r => r.Testo)),
            @"Rif\.?\s*spedizione\s*:\s*(DDT[\w/\-]+)",
            RegexOptions.IgnoreCase);

        if (!riferimento.Success)
        {
            throw new FormatException(
                "Riferimento spedizione non trovato. " +
                "Verificare il formato del PDF.");
        }

        // 2. Individuazione dell'inizio della tabella.
        int inizioTabella = righe.FindIndex(r =>
            r.Testo.Contains(
                "Descrizione",
                StringComparison.OrdinalIgnoreCase));

        if (inizioTabella < 0)
        {
            throw new FormatException(
                "Intestazione della tabella non trovata.");
        }

        // 3. Individuazione di TUTTI i subtotali.
        var indiciSubtotali = new List<int>();

        for (int i = inizioTabella + 1;
             i < righe.Count;
             i++)
        {
            if (IsSubtotale(righe[i].Testo))
            {
                indiciSubtotali.Add(i);
            }
        }

        if (indiciSubtotali.Count < 2)
        {
            throw new FormatException(
                "Numero di subtotali insufficiente.");
        }

        // ==============================================
        // MODIFICA PRINCIPALE
        //
        // L'ULTIMO SUBTOTALE DEL DOCUMENTO
        // È SEMPRE IL TOTALE GENERALE.
        //
        // Viene separato prima di cercare i nominativi.
        // ==============================================

        int indiceTotaleGenerale =
            indiciSubtotali.Last();

        decimal totaleGenerale = LeggiImporto(
            righe[indiceTotaleGenerale].Testo);

        // Rimuove l'ultimo subtotale dalla lista.
        // Non verrà associato ad alcun nominativo.
        indiciSubtotali.RemoveAt(
            indiciSubtotali.Count - 1);

        // 4. Elaborazione dei subtotali individuali.
        var voci = new List<Voce>();

        int inizioBlocco = inizioTabella + 1;

        foreach (int indiceSubtotale in indiciSubtotali)
        {
            var candidati = new List<string>();

            // Cerca il nominativo tra il subtotale
            // precedente e quello corrente.
            for (int i = inizioBlocco;
                 i < indiceSubtotale;
                 i++)
            {
                if (IsNominativo(righe[i]))
                {
                    candidati.Add(
                        righe[i].Testo.Trim());
                }
            }

            // Controllo nominativo mancante.
            if (candidati.Count == 0)
            {
                throw new FormatException(
                    $"Nominativo non riconosciuto per " +
                    $"il subtotale n. {voci.Count + 1}.\n\n" +
                    $"Riga: {righe[indiceSubtotale].Testo}");
            }

            // Controllo nominativi multipli.
            if (candidati.Count > 1)
            {
                throw new FormatException(
                    "Più nominativi trovati per lo stesso " +
                    "subtotale:\n\n" +
                    string.Join("\n", candidati));
            }

            string nome = candidati[0];

            decimal importo = LeggiImporto(
                righe[indiceSubtotale].Testo);

            // Il subtotale individuale è sempre negativo.
            voci.Add(new Voce(nome, -importo));

            // Passa al blocco successivo.
            inizioBlocco = indiceSubtotale + 1;
        }

        // 5. Controlli finali.
        if (voci.Count == 0)
        {
            throw new FormatException(
                "Nessun nominativo trovato.");
        }

        return new Ddt(
            riferimento.Groups[1].Value,
            voci,
            totaleGenerale);
    }
}

// ======================================================
// GENERAZIONE FILE EXCEL
// ======================================================

static class Excel
{
    public static void Salva(Ddt d, string path)
    {
        using var wb = new XLWorkbook();

        var ws = wb.AddWorksheet("Riepilogo DDT");

        // Riferimento spedizione.
        ws.Cell("A1").Value = "Rif. spedizione";
        ws.Cell("B1").Value = d.Riferimento;

        // Intestazioni.
        ws.Cell("A3").Value = "Nome e cognome";
        ws.Cell("B3").Value = "Subtotale";

        // Formattazione intestazioni.
        foreach (var range in new[]
        {
            ws.Range("A1:B1"),
            ws.Range("A3:B3")
        })
        {
            range.Style.Fill.BackgroundColor =
                XLColor.FromHtml("#183B56");

            range.Style.Font.FontColor =
                XLColor.White;

            range.Style.Font.Bold = true;
        }

        // Inserimento dei nominativi.
        int i = 4;

        foreach (var v in d.Voci)
        {
            ws.Cell(i, 1).Value = v.Nome;
            ws.Cell(i, 2).Value = v.Subtotale;

            // Colore alternato delle righe.
            if (i % 2 == 0)
            {
                ws.Range(i, 1, i, 2)
                    .Style.Fill.BackgroundColor =
                    XLColor.FromHtml("#EDF4FA");
            }

            i++;
        }

        // Riepilogo finale.
        int s = i + 1;

        // Somma automatica dei subtotali negativi.
        ws.Cell(s, 1).Value = "Somma subtotali";

        ws.Cell(s, 2).FormulaA1 =
            $"SUM(B4:B{i - 1})";

        // Totale generale positivo.
        ws.Cell(s + 1, 1).Value =
            "Totale generale DDT";

        ws.Cell(s + 1, 2).Value =
            d.Totale;

        // Controllo automatico.
        ws.Cell(s + 2, 1).Value = "Controllo";

        ws.Cell(s + 2, 2).FormulaA1 =
            $"IF(ROUND(B{s}+B{s + 1},2)=0,\"OK\",\"NON OK\")";

        // Formattazione riepilogo.
        ws.Range(s, 1, s + 2, 2)
            .Style.Font.Bold = true;

        ws.Range(4, 2, s + 1, 2)
            .Style.NumberFormat.Format =
            "#,##0.00;-#,##0.00;0.00";

        // Formattazione condizionale.
        var c = ws.Cell(s + 2, 2);

        c.AddConditionalFormat()
            .WhenEquals("OK")
            .Fill.SetBackgroundColor(
                XLColor.LightGreen);

        c.AddConditionalFormat()
            .WhenEquals("NON OK")
            .Fill.SetBackgroundColor(
                XLColor.LightPink);

        // Dimensioni delle colonne.
        ws.Column(1).Width = 38;
        ws.Column(2).Width = 25;

        // Blocca le intestazioni.
        ws.SheetView.FreezeRows(3);

        // Salvataggio.
        wb.SaveAs(path);
    }
}

// ======================================================
// INTERFACCIA GRAFICA WINDOWS
// ======================================================

class Finestra : Form
{
    readonly Button carica = new()
    {
        Text = "Seleziona PDF",
        AutoSize = true
    };

    readonly Button salva = new()
    {
        Text = "Salva Excel",
        AutoSize = true,
        Enabled = false
    };

    readonly Label stato = new()
    {
        Dock = DockStyle.Fill,
        Text = "Selezionare un documento PDF.",
        AutoEllipsis = true
    };

    readonly Label riepilogo = new()
    {
        Dock = DockStyle.Fill,
        Text = "Nessun documento",
        Font = new Font(
            "Segoe UI",
            12,
            FontStyle.Bold)
    };

    readonly DataGridView griglia = new()
    {
        Dock = DockStyle.Fill,
        ReadOnly = true,
        AllowUserToAddRows = false,
        AllowUserToDeleteRows = false,
        AutoSizeColumnsMode =
            DataGridViewAutoSizeColumnsMode.Fill,
        RowHeadersVisible = false,
        BackgroundColor = Color.White
    };

    Ddt? dati;
    string? percorso;

    // Formato numerico italiano.
    static string F(decimal v)
    {
        return v.ToString(
            "N2",
            CultureInfo.GetCultureInfo("it-IT"));
    }

    // ==================================================
    // COSTRUZIONE DELLA FINESTRA
    // ==================================================

    public Finestra()
    {
        Text = "DDT Excel — Portatile v2.0";

        Size = new Size(850, 650);

        MinimumSize = new Size(650, 450);

        Font = new Font("Segoe UI", 10);

        StartPosition =
            FormStartPosition.CenterScreen;

        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            Padding = new Padding(16),
            ColumnCount = 1,
            RowCount = 4
        };

        layout.RowStyles.Add(
            new RowStyle(SizeType.Absolute, 50));

        layout.RowStyles.Add(
            new RowStyle(SizeType.Absolute, 60));

        layout.RowStyles.Add(
            new RowStyle(SizeType.Percent, 100));

        layout.RowStyles.Add(
            new RowStyle(SizeType.Absolute, 40));

        // Barra dei pulsanti.
        var barra = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill
        };

        barra.Controls.Add(carica);
        barra.Controls.Add(salva);

        layout.Controls.Add(barra, 0, 0);
        layout.Controls.Add(riepilogo, 0, 1);
        layout.Controls.Add(griglia, 0, 2);
        layout.Controls.Add(stato, 0, 3);

        Controls.Add(layout);

        // Colonne della tabella.
        griglia.Columns.Add(
            "nome",
            "Nome e cognome");

        griglia.Columns.Add(
            "importo",
            "Subtotale (€)");

        griglia.Columns[1]
            .DefaultCellStyle.Alignment =
            DataGridViewContentAlignment.MiddleRight;

        griglia.AlternatingRowsDefaultCellStyle
            .BackColor = Color.AliceBlue;

        // Eventi dei pulsanti.
        carica.Click += async (_, _) =>
            await Carica();

        salva.Click += (_, _) =>
            Salva();
    }

    // ==================================================
    // CARICAMENTO PDF
    // ==================================================

    async Task Carica()
    {
        using var dialogo = new OpenFileDialog
        {
            Filter =
                "Documenti PDF (*.pdf)|*.pdf",

            Multiselect = false
        };

        if (dialogo.ShowDialog(this) !=
            DialogResult.OK)
        {
            return;
        }

        dati = null;

        salva.Enabled = false;
        carica.Enabled = false;

        griglia.Rows.Clear();

        riepilogo.Text = "Elaborazione...";
        riepilogo.ForeColor = Color.Black;

        stato.Text = "Lettura PDF in corso...";

        percorso = dialogo.FileName;

        try
        {
            // Elaborazione senza bloccare la finestra.
            var d = await Task.Run(() =>
                Estrazione.Leggi(dialogo.FileName));

            dati = d;

            // Visualizzazione dei nominativi.
            foreach (var v in d.Voci)
            {
                griglia.Rows.Add(
                    v.Nome,
                    F(v.Subtotale));
            }

            // Visualizzazione del riepilogo.
            riepilogo.Text =
                $"{d.Riferimento}  |  " +
                $"{d.Voci.Count} nominativi\n" +
                $"Somma: {F(d.Somma)} €   " +
                $"Totale: {F(d.Totale)} €   " +
                $"Controllo: {(d.Ok ? "OK" : "NON OK")}";

            riepilogo.ForeColor =
                d.Ok
                ? Color.DarkGreen
                : Color.DarkRed;

            stato.Text =
                "Elaborazione completata: " +
                Path.GetFileName(percorso);

            salva.Enabled = true;
        }
        catch (Exception ex)
        {
            riepilogo.Text =
                "Documento non elaborato";

            riepilogo.ForeColor = Color.DarkRed;

            stato.Text = "Errore di lettura";

            MessageBox.Show(
                this,
                ex.Message,
                "Errore di elaborazione",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
        finally
        {
            carica.Enabled = true;
        }
    }

    // ==================================================
    // SALVATAGGIO EXCEL
    // ==================================================

    void Salva()
    {
        if (dati == null)
            return;

        // Richiede conferma se la quadratura è errata.
        if (!dati.Ok)
        {
            var conferma = MessageBox.Show(
                this,
                "Quadratura NON OK.\n\n" +
                "Esportare comunque?",
                "Attenzione",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning);

            if (conferma != DialogResult.Yes)
                return;
        }

        // Propone il nome basato sul riferimento DDT.
        using var dialogo = new SaveFileDialog
        {
            Filter = "Excel (*.xlsx)|*.xlsx",

            DefaultExt = "xlsx",

            AddExtension = true,

            FileName = Regex.Replace(
                dati.Riferimento,
                @"[<>:""/\\|?*]",
                "_") + ".xlsx",

            InitialDirectory =
                Path.GetDirectoryName(percorso)
        };

        if (dialogo.ShowDialog(this) !=
            DialogResult.OK)
        {
            return;
        }

        try
        {
            Excel.Salva(
                dati,
                dialogo.FileName);

            stato.Text =
                "Salvato: " + dialogo.FileName;

            MessageBox.Show(
                this,
                "File Excel salvato correttamente.",
                "Completato",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            stato.Text =
                "Errore di salvataggio";

            MessageBox.Show(
                this,
                ex.Message,
                "Errore",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }
}

// ======================================================
// AVVIO DELL'APPLICAZIONE
// ======================================================

static class Program
{
    [STAThread]
    static void Main()
    {
        ApplicationConfiguration.Initialize();

        Application.Run(new Finestra());
    }
}
