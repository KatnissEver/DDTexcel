using System.Globalization;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using UglyToad.PdfPig;
using UglyToad.PdfPig.DocumentLayoutAnalysis.WordExtractor;

record Voce(string Nome, decimal Subtotale);
record Ddt(string Riferimento, List<Voce> Voci, decimal Totale) {
    public decimal Somma => Voci.Sum(v => v.Subtotale);
    public bool Ok => Somma + Totale == 0m;
}
record Riga(string Testo, bool Grassetto);
static class Estrazione {
    // Ricostruisce le righe per posizione, conservando il carattere grassetto.
    public static Ddt Leggi(string path) {
        using var pdf = PdfDocument.Open(path);
        var righe = new List<Riga>();
        foreach (var pagina in pdf.GetPages()) {
            var parole = pagina.GetWords(NearestNeighbourWordExtractor.Instance)
                .OrderByDescending(w => w.BoundingBox.Bottom).ToList();
            while (parole.Count > 0) {
                var y = parole[0].BoundingBox.Bottom;
                var gruppo = parole.Where(w => Math.Abs(w.BoundingBox.Bottom-y)<=3).OrderBy(w=>w.BoundingBox.Left).ToList();
                foreach(var w in gruppo) parole.Remove(w);
                righe.Add(new Riga(string.Join(" ", gruppo.Select(w=>w.Text)), gruppo.All(w=>w.Letters.All(l=>Regex.IsMatch(l.FontName ?? "", "bold|black|demi", RegexOptions.IgnoreCase)))));
            }
        }
        return Analizza(righe);
    }
    public static Ddt Analizza(List<Riga> righe) {
        var riferimento = Regex.Match(string.Join("\n",righe.Select(r=>r.Testo)), @"Rif\.?\s*spedizione\s*:\s*(DDT[\w/\-]+)", RegexOptions.IgnoreCase);
        if(!riferimento.Success) throw new FormatException("Riferimento spedizione non trovato. Verificare che il PDF sia testuale e del formato previsto.");
        bool tabella=false, finale=false; string? nome=null; decimal? totale=null; var voci=new List<Voce>();
        for(int indice=0; indice<righe.Count; indice++) {
            var r=righe[indice];
            string t=r.Testo.Trim();
            if(!tabella) { if(t.Contains("Descrizione",StringComparison.OrdinalIgnoreCase) && t.Contains("Quantità",StringComparison.OrdinalIgnoreCase)) tabella=true; continue; }
            if(Regex.IsMatch(t, @"^T\s*O\s*T\s*A\s*L\s*E\s*G\s*E\s*N\s*E\s*R\s*A\s*L\s*E\b", RegexOptions.IgnoreCase)) { if(nome!=null) throw new FormatException("Subtotale mancante: "+nome); finale=true; continue; }
            if(t.StartsWith("Subtotale",StringComparison.OrdinalIgnoreCase)) {
                var m=Regex.Match(t,@"(-?\d[\d.]*,\d{2})\s*(?:€)?\s*$");
                if(!m.Success) throw new FormatException("Importo non riconosciuto: "+t);
                var valore=Math.Abs(decimal.Parse(m.Groups[1].Value,CultureInfo.GetCultureInfo("it-IT")));
                if(finale) { totale=valore; break; }
                // Se il titolo finale non è stato riconosciuto, accetta soltanto
                // l'ultimo subtotale senza nome, dopo tutti i nominativi.
                if(nome==null) {
                    bool altriSubtotali = righe.Skip(indice+1).Any(x => x.Testo.TrimStart().StartsWith("Subtotale", StringComparison.OrdinalIgnoreCase));
                    if(voci.Count>0 && !altriSubtotali) { totale=valore; break; }
                    throw new FormatException("Subtotale senza nominativo prima della fine del documento.");
                }
                voci.Add(new Voce(nome,-valore)); nome=null; continue;
            }
            if(finale) continue;
            // Esclude intestazioni e piè di pagina; mantiene il nome tra pagine.
            if(r.Grassetto && !t.Equals(t.ToUpperInvariant()) && Regex.IsMatch(t,@"^[\p{L}]+(?:[ '\-’][\p{L}]+){1,7}$") && !Regex.IsMatch(t,@"^(Documento di trasporto|Data ordine|Firma |Metodo di invio|Totale generale)",RegexOptions.IgnoreCase)) {
                if(nome!=null) throw new FormatException("Subtotale mancante: "+nome);
                nome=t;
            }
        }
        if(!tabella || voci.Count==0 || totale==null || nome!=null) throw new FormatException("Struttura incompleta: nominativi o totale generale mancanti.");
        return new Ddt(riferimento.Groups[1].Value,voci,totale.Value);
    }
}
static class Excel {
    public static void Salva(Ddt d,string path) {
        using var wb=new XLWorkbook(); var ws=wb.AddWorksheet("Riepilogo DDT");
        ws.Cell("A1").Value="Rif. spedizione"; ws.Cell("B1").Value=d.Riferimento;
        ws.Cell("A3").Value="Nome e cognome"; ws.Cell("B3").Value="Subtotale";
        foreach(var range in new[]{ws.Range("A1:B1"),ws.Range("A3:B3")}) { range.Style.Fill.BackgroundColor=XLColor.FromHtml("#183B56"); range.Style.Font.FontColor=XLColor.White; range.Style.Font.Bold=true; }
        int i=4; foreach(var v in d.Voci) { ws.Cell(i,1).Value=v.Nome; ws.Cell(i,2).Value=v.Subtotale; if(i%2==0) ws.Range(i,1,i,2).Style.Fill.BackgroundColor=XLColor.FromHtml("#EDF4FA"); i++; }
        int s=i+1; ws.Cell(s,1).Value="Somma subtotali"; ws.Cell(s,2).FormulaA1=$"SUM(B4:B{i-1})";
        ws.Cell(s+1,1).Value="Totale generale DDT"; ws.Cell(s+1,2).Value=d.Totale;
        ws.Cell(s+2,1).Value="Controllo"; ws.Cell(s+2,2).FormulaA1=$"IF(ROUND(B{s}+B{s+1},2)=0,\"OK\",\"NON OK\")";
        ws.Range(s,1,s+2,2).Style.Font.Bold=true; ws.Range(4,2,s+1,2).Style.NumberFormat.Format="#,##0.00;-#,##0.00;0.00";
        var c=ws.Cell(s+2,2); c.AddConditionalFormat().WhenEquals("OK").Fill.SetBackgroundColor(XLColor.LightGreen); c.AddConditionalFormat().WhenEquals("NON OK").Fill.SetBackgroundColor(XLColor.LightPink);
        ws.Column(1).Width=38; ws.Column(2).Width=25; ws.SheetView.FreezeRows(3); wb.SaveAs(path);
    }
}
class Finestra : Form {
    readonly Button carica=new(){Text="Seleziona PDF",AutoSize=true}; readonly Button salva=new(){Text="Salva Excel",AutoSize=true,Enabled=false};
    readonly Label stato=new(){Dock=DockStyle.Fill,Text="Selezionare un documento PDF.",AutoEllipsis=true}; readonly Label riepilogo=new(){Dock=DockStyle.Fill,Text="Nessun documento",Font=new Font("Segoe UI",12,FontStyle.Bold)};
    readonly DataGridView griglia=new(){Dock=DockStyle.Fill,ReadOnly=true,AllowUserToAddRows=false,AllowUserToDeleteRows=false,AutoSizeColumnsMode=DataGridViewAutoSizeColumnsMode.Fill,RowHeadersVisible=false,BackgroundColor=Color.White};
    Ddt? dati; string? percorso;
    static string F(decimal v)=>v.ToString("N2",CultureInfo.GetCultureInfo("it-IT"));
    public Finestra(){
        Text="DDT Excel — Portatile"; Size=new Size(850,650); MinimumSize=new Size(650,450); Font=new Font("Segoe UI",10); StartPosition=FormStartPosition.CenterScreen;
        var layout=new TableLayoutPanel{Dock=DockStyle.Fill,Padding=new Padding(16),ColumnCount=1,RowCount=4};
        layout.RowStyles.Add(new RowStyle(SizeType.Absolute,50)); layout.RowStyles.Add(new RowStyle(SizeType.Absolute,60)); layout.RowStyles.Add(new RowStyle(SizeType.Percent,100)); layout.RowStyles.Add(new RowStyle(SizeType.Absolute,40));
        var barra=new FlowLayoutPanel{Dock=DockStyle.Fill}; barra.Controls.Add(carica); barra.Controls.Add(salva); layout.Controls.Add(barra,0,0); layout.Controls.Add(riepilogo,0,1); layout.Controls.Add(griglia,0,2); layout.Controls.Add(stato,0,3); Controls.Add(layout);
        griglia.Columns.Add("nome","Nome e cognome"); griglia.Columns.Add("importo","Subtotale (€)"); griglia.Columns[1].DefaultCellStyle.Alignment=DataGridViewContentAlignment.MiddleRight; griglia.AlternatingRowsDefaultCellStyle.BackColor=Color.AliceBlue;
        carica.Click+=async (_,_)=>await Carica(); salva.Click+=(_,_)=>Salva();
    }
    async Task Carica(){
        using var dialogo=new OpenFileDialog{Filter="Documenti PDF (*.pdf)|*.pdf",Multiselect=false}; if(dialogo.ShowDialog(this)!=DialogResult.OK)return;
        dati=null; salva.Enabled=false; carica.Enabled=false; griglia.Rows.Clear(); riepilogo.Text="Elaborazione..."; stato.Text="Lettura PDF in corso..."; percorso=dialogo.FileName;
        try { var d=await Task.Run(()=>Estrazione.Leggi(dialogo.FileName)); dati=d; foreach(var v in d.Voci)griglia.Rows.Add(v.Nome,F(v.Subtotale)); riepilogo.Text=$"{d.Riferimento}  |  {d.Voci.Count} nominativi\nSomma: {F(d.Somma)} €   Totale: {F(d.Totale)} €   Controllo: {(d.Ok?"OK":"NON OK")}"; riepilogo.ForeColor=d.Ok?Color.DarkGreen:Color.DarkRed; stato.Text="Elaborazione completata: "+Path.GetFileName(percorso); salva.Enabled=true; }
        catch(Exception ex){riepilogo.Text="Documento non elaborato"; stato.Text="Errore di lettura"; MessageBox.Show(this,ex.Message,"Errore",MessageBoxButtons.OK,MessageBoxIcon.Error);} finally{carica.Enabled=true;}
    }
    void Salva(){ if(dati==null)return; if(!dati.Ok && MessageBox.Show(this,"Quadratura NON OK. Esportare comunque?","Attenzione",MessageBoxButtons.YesNo,MessageBoxIcon.Warning)!=DialogResult.Yes)return;
        using var dialogo=new SaveFileDialog{Filter="Excel (*.xlsx)|*.xlsx",DefaultExt="xlsx",AddExtension=true,FileName=Regex.Replace(dati.Riferimento,@"[<>:""/\\|?*]","_")+".xlsx",InitialDirectory=Path.GetDirectoryName(percorso)}; if(dialogo.ShowDialog(this)!=DialogResult.OK)return;
        try{Excel.Salva(dati,dialogo.FileName);stato.Text="Salvato: "+dialogo.FileName;MessageBox.Show(this,"File Excel salvato.","Completato");}catch(Exception ex){stato.Text="Errore di salvataggio";MessageBox.Show(this,ex.Message,"Errore",MessageBoxButtons.OK,MessageBoxIcon.Error);}
    }
}
static class Program { [STAThread] static void Main(){ApplicationConfiguration.Initialize();Application.Run(new Finestra());} }
