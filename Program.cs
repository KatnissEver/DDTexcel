static class Estrazione
{
    // Ricostruzione delle righe del PDF.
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

                // Riconoscimento meno rigido del grassetto.
                int lettereGrassetto = lettere.Count(l =>
                    Regex.IsMatch(
                        l.FontName ?? "",
                        "bold|black|demi|heavy",
                        RegexOptions.IgnoreCase));

                bool grassetto = lettere.Count > 0 &&
                    lettereGrassetto >= lettere.Count * 0.8;

                righe.Add(new Riga(testo, grassetto));
            }
        }

        return Analizza(righe);
    }

    // Riconoscimento della parola Subtotale.
    private static bool IsSubtotale(string testo)
    {
        return Regex.IsMatch(
            testo.Trim(),
            @"^S\s*U\s*B\s*T\s*O\s*T\s*A\s*L\s*E\b",
            RegexOptions.IgnoreCase);
    }

    // Estrazione dell'importo presente nella riga.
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

    // Riconoscimento dei nominativi.
    private static bool IsNominativo(Riga riga)
    {
        string t = riga.Testo.Trim();

        if (!riga.Grassetto)
            return false;

        if (t.Equals(t.ToUpperInvariant()))
            return false;

        if (!Regex.IsMatch(
            t,
            @"^[\p{L}]+(?:[ '\-’][\p{L}]+){1,7}$"))
            return false;

        if (Regex.IsMatch(
            t,
            @"^(Documento di trasporto|Data ordine|Firma |Metodo di invio|Totale generale|Quantità|Descrizione|Subtotale)",
            RegexOptions.IgnoreCase))
            return false;

        return true;
    }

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
                "Riferimento spedizione non trovato.");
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

        // 3. Individuazione di tutti i subtotali.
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

        // 4. L'ULTIMO SUBTOTALE È IL TOTALE GENERALE.
        // Viene estratto prima di elaborare i nominativi.

        int indiceTotaleGenerale =
            indiciSubtotali.Last();

        decimal totaleGenerale = LeggiImporto(
            righe[indiceTotaleGenerale].Testo);

        // Rimuove l'ultimo subtotale dalla lista.
        indiciSubtotali.RemoveAt(
            indiciSubtotali.Count - 1);

        // 5. Associazione dei soli subtotali individuali.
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

            if (candidati.Count == 0)
            {
                throw new FormatException(
                    $"Nominativo non riconosciuto per " +
                    $"il subtotale n. {voci.Count + 1}.\n" +
                    $"Riga: {righe[indiceSubtotale].Testo}");
            }

            if (candidati.Count > 1)
            {
                throw new FormatException(
                    "Più nominativi trovati per lo stesso " +
                    "subtotale:\n" +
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

        // 6. Verifica finale.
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
