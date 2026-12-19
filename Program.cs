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

