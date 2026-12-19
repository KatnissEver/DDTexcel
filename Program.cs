    using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using UglyToad.PdfPig;
using UglyToad.PdfPig.DocumentLayoutAnalysis.WordExtractor;

// ======================================================
// STRUTTURE DATI
// ======================================================

record Voce(string Nome, decimal Subtotale);

record Ddt(
    string Riferimento,
    DateTime Data,
    List<Voce> Voci,
    List<Voce> AriaBuona,
    decimal Totale,
    List<string> Avvisi)
{
    public decimal Somma =>
        Voci.Sum(v => v.Subtotale) + AriaBuona.Sum(v => v.Subtotale);

    public bool Ok =>
        Somma + Totale == 0m &&
        Avvisi.Count == 0;
}

record Riga(string Testo, string QuantitaSpedita = "");

// ======================================================
// GESTIONE LISTA SOCI
// ======================================================

static class ListaSoci
{
    // Normalizza i nominativi per il confronto.
    public static string Normalizza(string testo)
    {
        testo = testo.Normalize(NormalizationForm.FormKC);

        testo = testo
            .Replace("’", "'")
            .Replace("‘", "'")
            .Replace("`", "'");

        testo = Regex.Replace(testo, @"\s+", " ");

        testo = Regex.Replace(
            testo,
            @"\s*'\s*",
            "'");

        return testo.Trim().ToUpperInvariant();
    }

    // Cerca il file nella cartella dell'eseguibile.
    public static string TrovaFile()
    {
        string cartella = AppContext.BaseDirectory;

        var file = Directory
            .EnumerateFiles(cartella)
            .Where(f =>
                Path.GetFileNameWithoutExtension(f)
                    .Equals(
                        "lista_soci",
                        StringComparison.OrdinalIgnoreCase))
            .Where(f =>
                new[] { ".txt", ".xlsx", ".csv", "" }
                    .Contains(
                        Path.GetExtension(f)
                            .ToLowerInvariant()))
            .ToList();

        if (file.Count == 0)
        {
            throw new FileNotFoundException(
                "File lista_soci non trovato.\n\n" +
                "Inserire lista_soci.txt, lista_soci.xlsx " +
                "oppure lista_soci.csv nella cartella:\n\n" +
                cartella);
        }

        if (file.Count > 1)
        {
            throw new FormatException(
                "Sono presenti più file lista_soci.\n\n" +
                "Lasciare nella cartella un solo file.");
        }

        return file[0];
    }

    // Legge l'elenco dei soci.
    public static List<string> Carica()
    {
        string percorso = TrovaFile();

        string estensione =
            Path.GetExtension(percorso)
                .ToLowerInvariant();

        var soci = new List<string>();

        if (estensione == ".xlsx")
        {
            using var wb = new XLWorkbook(percorso);

            var ws = wb.Worksheet(1);

            foreach (var riga in ws.RowsUsed())
            {
                string nome = riga
                    .Cell(1)
                    .GetString()
                    .Trim();

                AggiungiNome(soci, nome);
            }
        }
        else
        {
            foreach (string riga in File.ReadLines(percorso))
            {
                string nome = riga.Trim();

                if (estensione == ".csv")
                {
                    nome = nome.Split(';')[0];
                    nome = nome.Trim('"');
                }

                AggiungiNome(soci, nome);
            }
        }

        // Elimina eventuali duplicati.
        soci = soci
            .GroupBy(Normalizza)
            .Select(g => g.First())
            .ToList();

        if (soci.Count == 0)
        {
            throw new FormatException(
                "Il file lista_soci non contiene nominativi.");
        }

        return soci;
    }

    static void AggiungiNome(
        List<string> soci,
        string nome)
    {
        nome = nome.Trim();

        if (string.IsNullOrWhiteSpace(nome))
            return;

        string normalizzato = Normalizza(nome);

        // Ignora eventuali intestazioni.
        string[] intestazioni =
        {
            "NOME E COGNOME",
            "COGNOME E NOME",
            "NOMINATIVO",
            "NOMINATIVI",
            "SOCIO",
            "SOCI",
            "LISTA SOCI",
            "ELENCO SOCI"
        };

        if (intestazioni.Contains(normalizzato))
            return;

        soci.Add(nome);
    }
}

// ======================================================
// ESTRAZIONE DATI DAL PDF
// ======================================================

static class Estrazione
{
    // Ricostruisce le righe secondo la posizione
    // delle parole nelle pagine del PDF.
    public static Ddt Leggi(
        string path,
        List<string> soci)
    {
        using var pdf = PdfDocument.Open(path);

        var righe = new List<Riga>();

        foreach (var pagina in pdf.GetPages())
        {
            var parole = pagina
                .GetWords(
                    NearestNeighbourWordExtractor.Instance)
                .OrderByDescending(
                    w => w.BoundingBox.Bottom)
                .ToList();

            while (parole.Count > 0)
            {
                var y = parole[0]
                    .BoundingBox.Bottom;

                var gruppo = parole
                    .Where(w =>
                        Math.Abs(
                            w.BoundingBox.Bottom - y) <= 3)
                    .OrderBy(w =>
                        w.BoundingBox.Left)
                    .ToList();

                foreach (var w in gruppo)
                    parole.Remove(w);

                string testo = string.Join(
                    " ",
                    gruppo.Select(w => w.Text));

                // La colonna spedita occupa la parte destra della pagina.
                string spedita = string.Join(" ", gruppo
                    .Where(w => w.BoundingBox.Left >= pagina.Width * 0.80)
                    .Select(w => w.Text));
                righe.Add(new Riga(testo, spedita));
            }
        }

        return Analizza(righe, soci);
    }

    // Riconosce la parola Subtotale.
    static bool IsSubtotale(string testo)
    {
        return Regex.IsMatch(
            testo.Trim(),
            @"^S\s*U\s*B\s*T\s*O\s*T\s*A\s*L\s*E\b",
            RegexOptions.IgnoreCase);
    }

    // Estrae l'importo a destra della riga.
    static decimal LeggiImporto(string testo)
    {
        var m = Regex.Match(
            testo,
            @"(-?\d[\d.]*,\d{2})\s*€?\s*$");

        if (!m.Success)
        {
            throw new FormatException(
                "Importo non riconosciuto:\n" +
                testo);
        }

        return Math.Abs(decimal.Parse(
            m.Groups[1].Value,
            CultureInfo.GetCultureInfo("it-IT")));
    }

    // ==================================================
    // ANALISI DEL DOCUMENTO
    // ==================================================

    public static Ddt Analizza(
        List<Riga> righe,
        List<string> soci)
    {
        var avvisi = new List<string>();

        // Estrazione del riferimento spedizione.
        string testoCompleto = string.Join(
            "\n",
            righe.Select(r => r.Testo));

        var riferimento = Regex.Match(
            testoCompleto,
            @"Rif\.?\s*spedizione\s*:\s*(DDT[\w/\-]+)",
            RegexOptions.IgnoreCase);

        if (!riferimento.Success)
        {
            throw new FormatException(
                "Riferimento spedizione non trovato.");
        }

        var dataMatch = Regex.Match(testoCompleto.Substring(riferimento.Index + riferimento.Length),
            @"\bData\s*:\s*(\d{1,2}\s+[\p{L}]+\s+\d{4}|\d{1,2}/\d{1,2}/\d{4})",
            RegexOptions.IgnoreCase);
        if (!dataMatch.Success || !DateTime.TryParseExact(dataMatch.Groups[1].Value,
            new[] { "d MMMM yyyy", "dd MMMM yyyy", "d/M/yyyy", "dd/MM/yyyy" },
            CultureInfo.GetCultureInfo("it-IT"), DateTimeStyles.AllowWhiteSpaces, out var data))
            throw new FormatException("Data di consegna non riconosciuta.");

        // Individua l'inizio della tabella.
        int inizioTabella = righe.FindIndex(r =>
            r.Testo.Contains(
                "Descrizione",
                StringComparison.OrdinalIgnoreCase));

        if (inizioTabella < 0)
        {
            throw new FormatException(
                "Intestazione della tabella non trovata.");
        }

        // Individua tutte le righe Subtotale.
        var indiciSubtotali = new List<int>();

        for (int i = inizioTabella + 1;
             i < righe.Count;
             i++)
        {
            if (IsSubtotale(righe[i].Testo))
                indiciSubtotali.Add(i);
        }

        if (indiciSubtotali.Count < 2)
        {
            throw new FormatException(
                "Subtotali insufficienti nel documento.");
        }

        // L'ultimo subtotale è il totale generale.
        int indiceTotale =
            indiciSubtotali.Last();

        decimal totaleGenerale =
            LeggiImporto(
                righe[indiceTotale].Testo);

        // Esclude l'ultimo subtotale
        // dall'associazione ai soci.
        indiciSubtotali.RemoveAt(
            indiciSubtotali.Count - 1);

        // Prepara un dizionario dei nominativi.
        var dizionarioSoci = soci
            .ToDictionary(
                s => ListaSoci.Normalizza(s),
                s => s);

        var voci = new List<Voce>();
        var aria = new List<Voce>();

        int inizioBlocco = inizioTabella + 1;
        int numeroBlocco = 0;

        // Analizza ogni subtotale individuale.
        foreach (int indiceSubtotale
                 in indiciSubtotali)
        {
            numeroBlocco++;

            decimal importo = LeggiImporto(
                righe[indiceSubtotale].Testo);

            var candidati = new HashSet<string>();

            // Cerca i soci nelle righe comprese
            // tra il subtotale precedente
            // e quello corrente.
            for (int i = inizioBlocco;
                 i < indiceSubtotale;
                 i++)
            {
                string testo =
                    ListaSoci.Normalizza(
                        righe[i].Testo);

                // Confronto dell'intera riga
                // con il nominativo del socio.
                if (dizionarioSoci.TryGetValue(
                    testo,
                    out string? socio))
                {
                    candidati.Add(socio);
                }
            }

            // Un solo socio riconosciuto.
            if (candidati.Count == 1)
            {
                string nome = candidati.First();

                decimal donazione = 0m;
                for (int j = inizioBlocco; j < indiceSubtotale; j++)
                {
                    if (!Regex.IsMatch(righe[j].Testo, @"\bARIA\s+BUONA\b", RegexOptions.IgnoreCase))
                        continue;
                    string q = righe[j].QuantitaSpedita.Trim().Replace(',', '.');
                    if (!Regex.IsMatch(q, @"^\d+(?:\.\d+)?$") ||
                        !decimal.TryParse(q, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out var quantita))
                    {
                        avvisi.Add($"{nome}: quantità spedita ARIA BUONA non riconosciuta.");
                        continue;
                    }
                    donazione += quantita * 2m;
                }
                donazione = Math.Round(donazione, 2, MidpointRounding.AwayFromZero);
                if (donazione > importo) avvisi.Add($"{nome}: ARIA BUONA supera il subtotale.");
                voci.Add(new Voce(nome, -importo + donazione));
                if (donazione != 0m) aria.Add(new Voce(nome, -donazione));
            }

            // Nessun socio riconosciuto.
            else if (candidati.Count == 0)
            {
                avvisi.Add(
                    $"Blocco {numeroBlocco}: " +
                    $"socio non riconosciuto. " +
                    $"Importo {importo:N2} €.");
            }

            // Più soci nello stesso blocco.
            else
            {
                avvisi.Add(
                    $"Blocco {numeroBlocco}: " +
                    $"più soci riconosciuti: " +
                    string.Join(", ", candidati) +
                    $". Importo {importo:N2} €.");
            }

            inizioBlocco =
                indiceSubtotale + 1;
        }

        if (voci.Count == 0)
        {
            throw new FormatException(
                "Nessun socio della lista è stato " +
                "riconosciuto nel PDF.\n\n" +
                "Verificare la corrispondenza " +
                "dei nominativi.");
        }

        return new Ddt(
            riferimento.Groups[1].Value,
            data,
            voci,
            aria,
            totaleGenerale,
            avvisi);
    }
}

// ======================================================
// GENERAZIONE FILE EXCEL
// ======================================================

static class Excel
{
    public static void Salva(
        Ddt d,
        string path)
    {
        using var wb = new XLWorkbook();

        var ws = wb.AddWorksheet(
            "Riepilogo DDT");

        ws.Cell(1, 1).Value = "Rif. spedizione";
        ws.Cell(1, 2).Value = d.Riferimento;
        ws.Cell(2, 1).Value = "Data consegna";
        ws.Cell(2, 2).Value = d.Data;
        ws.Cell(2, 2).Style.DateFormat.Format = "dd/MM/yyyy";
        int i = 4;
        string Tabella(string titolo, List<Voce> elenco)
        {
            ws.Cell(i, 1).Value = titolo;
            var t = ws.Range(i, 1, i, 2);
            t.Style.Fill.BackgroundColor = XLColor.FromHtml("#183B56");
            t.Style.Font.FontColor = XLColor.White;
            t.Style.Font.Bold = true;
            i++;
            ws.Cell(i, 1).Value = "Nome e cognome";
            ws.Cell(i, 2).Value = "Importo (€)";
            var h = ws.Range(i, 1, i, 2);
            h.Style.Fill.BackgroundColor = XLColor.FromHtml("#D9E7F0");
            h.Style.Font.Bold = true;
            i++;
            int primo = i;
            foreach (var v in elenco)
            {
                ws.Cell(i, 1).Value = v.Nome;
                ws.Cell(i, 2).Value = v.Subtotale;
                ws.Cell(i, 2).Style.NumberFormat.Format = "#,##0.00;-#,##0.00;0.00";
                if ((i - primo) % 2 == 0)
                    ws.Range(i, 1, i, 2).Style.Fill.BackgroundColor = XLColor.FromHtml("#EDF4FA");
                i++;
            }
            return $"B{primo}:B{i - 1}";
        }
        string intervalli = Tabella("RIEPILOGO DDT", d.Voci);
        if (d.AriaBuona.Count > 0)
        {
            i += 2;
            intervalli += "," + Tabella("ARIA BUONA", d.AriaBuona);
        }
        int s = i + 1;
        ws.Cell(s, 1).Value = "Somma complessiva";
        ws.Cell(s, 2).FormulaA1 = $"SUM({intervalli})";
        ws.Cell(s + 1, 1).Value = "Subtotale finale PDF";
        ws.Cell(s + 1, 2).Value = d.Totale;
        ws.Cell(s + 2, 1).Value = "Controllo";
        ws.Cell(s + 2, 2).FormulaA1 = $"IF(AND(ROUND(B{s}+B{s+1},2)=0,{d.Avvisi.Count}=0),\"OK\",\"NON OK\")";
        ws.Range(s, 2, s + 1, 2).Style.NumberFormat.Format = "#,##0.00;-#,##0.00;0.00";
        ws.Range(s, 1, s + 2, 2).Style.Font.Bold = true;
        var c = ws.Cell(s + 2, 2);
        c.AddConditionalFormat().WhenEquals("OK").Fill.SetBackgroundColor(XLColor.LightGreen);
        c.AddConditionalFormat().WhenEquals("NON OK").Fill.SetBackgroundColor(XLColor.LightPink);
        ws.Column(1).Width = 38;
        ws.Column(2).Width = 25;
        ws.SheetView.FreezeRows(5);

        // Foglio aggiuntivo per eventuali anomalie.
        if (d.Avvisi.Count > 0)
        {
            var anomalie = wb.AddWorksheet(
                "Anomalie");

            anomalie.Cell(1, 1).Value =
                "Problemi riscontrati";

            anomalie.Cell(1, 1)
                .Style.Font.Bold = true;

            int riga = 2;

            foreach (string avviso in d.Avvisi)
            {
                anomalie.Cell(riga, 1).Value =
                    avviso;

                riga++;
            }

            anomalie.Column(1).Width = 100;
            anomalie.Column(1)
                .Style.Alignment.WrapText = true;
        }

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

    readonly Button verificaSoci = new()
    {
        Text = "Verifica lista soci",
        AutoSize = true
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

    static string F(decimal v)
    {
        return v.ToString(
            "N2",
            CultureInfo.GetCultureInfo("it-IT"));
    }

    // ==================================================
    // COSTRUZIONE FINESTRA
    // ==================================================

    public Finestra()
    {
        Text = "DDT Excel — Portatile v4.0";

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
            new RowStyle(
                SizeType.Absolute, 50));

        layout.RowStyles.Add(
            new RowStyle(
                SizeType.Absolute, 85));

        layout.RowStyles.Add(
            new RowStyle(
                SizeType.Percent, 100));

        layout.RowStyles.Add(
            new RowStyle(
                SizeType.Absolute, 40));

        var barra = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill
        };

        barra.Controls.Add(carica);
        barra.Controls.Add(salva);
        barra.Controls.Add(verificaSoci);

        layout.Controls.Add(barra, 0, 0);
        layout.Controls.Add(riepilogo, 0, 1);
        layout.Controls.Add(griglia, 0, 2);
        layout.Controls.Add(stato, 0, 3);

        Controls.Add(layout);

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

        carica.Click += async (_, _) =>
            await Carica();

        salva.Click += (_, _) =>
            Salva();

        verificaSoci.Click += (_, _) =>
            VerificaListaSoci();
    }

    // ==================================================
    // VERIFICA LISTA SOCI
    // ==================================================

    void VerificaListaSoci()
    {
        try
        {
            string file =
                ListaSoci.TrovaFile();

            var soci =
                ListaSoci.Carica();

            MessageBox.Show(
                this,
                $"File: {Path.GetFileName(file)}\n\n" +
                $"Soci caricati: {soci.Count}\n\n" +
                $"Cartella:\n{AppContext.BaseDirectory}",
                "Lista soci",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                this,
                ex.Message,
                "Errore lista soci",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    // ==================================================
    // CARICAMENTO PDF
    // ==================================================

    async Task Carica()
    {
        List<string> soci;

        // Carica la lista soci ad ogni elaborazione.
        try
        {
            soci = ListaSoci.Carica();
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                this,
                ex.Message,
                "Errore lista soci",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);

            return;
        }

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

        stato.Text =
            $"Lista soci caricata: {soci.Count} soci. " +
            "Lettura PDF in corso...";

        percorso = dialogo.FileName;

        try
        {
            var d = await Task.Run(() =>
                Estrazione.Leggi(
                    dialogo.FileName,
                    soci));

            dati = d;

            foreach (var v in d.Voci)
            {
                griglia.Rows.Add(
                    v.Nome,
                    F(v.Subtotale));
            }

            if (d.AriaBuona.Count > 0)
            {
                griglia.Rows.Add("ARIA BUONA", "");
                foreach (var v in d.AriaBuona) griglia.Rows.Add(v.Nome, F(v.Subtotale));
            }
            riepilogo.Text =
                $"{d.Riferimento} | {d.Data:dd/MM/yyyy} | " +
                $"{d.Voci.Count} ordini riconosciuti\n" +
                $"Somma: {F(d.Somma)} €   " +
                $"Totale: {F(d.Totale)} €\n" +
                $"Controllo: {(d.Ok ? "OK" : "NON OK")}";

            riepilogo.ForeColor =
                d.Ok
                ? Color.DarkGreen
                : Color.DarkRed;

            stato.Text =
                $"Elaborazione completata. " +
                $"Anomalie: {d.Avvisi.Count}.";

            salva.Enabled = true;

            if (d.Avvisi.Count > 0)
            {
                MessageBox.Show(
                    this,
                    string.Join(
                        "\n\n",
                        d.Avvisi),
                    "Anomalie rilevate",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
            }
        }
        catch (Exception ex)
        {
            riepilogo.Text =
                "Documento non elaborato";

            riepilogo.ForeColor =
                Color.DarkRed;

            stato.Text =
                "Errore di lettura";

            MessageBox.Show(
                this,
                ex.Message,
                "Errore",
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

        if (!dati.Ok)
        {
            var conferma = MessageBox.Show(
                this,
                "Controllo NON OK.\n\n" +
                "Esportare comunque?",
                "Attenzione",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning);

            if (conferma != DialogResult.Yes)
                return;
        }

        using var dialogo = new SaveFileDialog
        {
            Filter =
                "Excel (*.xlsx)|*.xlsx",

            DefaultExt = "xlsx",

            AddExtension = true,

            FileName = Regex.Replace(dati.Riferimento.Split('/')[0],
                @"[<>:""/\\|?*]", "_") + $"_{dati.Data:yyyyMMdd}.xlsx",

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
// AVVIO APPLICAZIONE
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
