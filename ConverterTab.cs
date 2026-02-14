using ClosedXML.Excel;
using Converter.Helpers;
using Converter.Model;
using System.Drawing;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace Converter
{
    public sealed class ConverterTab : UserControl
    {
        // EVENTO >>> para la grilla/cotizador
        public event Action<List<CardRecord>>? RecordsConverted;

        public IButtonControl AcceptButtonReference => btnConvert;

        private readonly TextBox txtInput = new() { ReadOnly = true };
        private readonly Button btnBrowseIn = new() { Text = "Elegir .txt..." };
        private readonly TextBox txtOutput = new() { ReadOnly = true };
        private readonly Button btnBrowseOut = new() { Text = "Guardar .xlsx..." };
        private readonly Button btnConvert = new() { Text = "Convertir" };
        private readonly CheckBox chkOpenWhenDone = new() { Text = "Abrir al finalizar" };
        private readonly RichTextBox rtbLog = new() { ReadOnly = true, BorderStyle = BorderStyle.FixedSingle };

        public ConverterTab()
        {
            Dock = DockStyle.Fill;
            BuildLayout();

            btnBrowseIn.Click += (_, __) => ChooseInput();
            btnBrowseOut.Click += (_, __) => ChooseOutput();
            btnConvert.Click += async (_, __) => await ConvertFileAsync();
        }

        private void BuildLayout()
        {
            var lblTitle = new Label
            {
                Text = "Conversor de TXT a Excel",
                AutoSize = true,
                Font = new Font(Font, FontStyle.Bold)
            };

            var table = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 3,
                RowCount = 5,
                Padding = new Padding(16),
            };
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 180));
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 180));
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            table.Controls.Add(lblTitle, 0, 0);
            table.SetColumnSpan(lblTitle, 3);
            lblTitle.Margin = new Padding(0, 0, 0, 12);

            var lblIn = new Label { Text = "Archivo de entrada (.txt):", AutoSize = true };
            txtInput.Dock = DockStyle.Fill;
            btnBrowseIn.AutoSize = true; btnBrowseIn.MinimumSize = new Size(160, 38);
            table.Controls.Add(lblIn, 0, 1);
            table.Controls.Add(txtInput, 1, 1);
            table.Controls.Add(btnBrowseIn, 2, 1);

            var lblOut = new Label { Text = "Archivo de salida (.xlsx):", AutoSize = true };
            txtOutput.Dock = DockStyle.Fill;
            btnBrowseOut.AutoSize = true; btnBrowseOut.MinimumSize = new Size(160, 38);
            table.Controls.Add(lblOut, 0, 2);
            table.Controls.Add(txtOutput, 1, 2);
            table.Controls.Add(btnBrowseOut, 2, 2);

            rtbLog.Dock = DockStyle.Fill;
            rtbLog.Font = new Font("Cascadia Code, Consolas, Courier New", 9.5f);
            rtbLog.BackColor = Color.White;
            rtbLog.Margin = new Padding(0, 12, 0, 12);
            table.Controls.Add(rtbLog, 0, 3);
            table.SetColumnSpan(rtbLog, 3);

            var panelActions = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3 };
            panelActions.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            panelActions.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            panelActions.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            chkOpenWhenDone.AutoSize = true;
            btnConvert.AutoSize = true; btnConvert.MinimumSize = new Size(180, 44);
            panelActions.Controls.Add(chkOpenWhenDone, 0, 0);
            panelActions.Controls.Add(btnConvert, 2, 0);
            table.Controls.Add(panelActions, 0, 4);
            table.SetColumnSpan(panelActions, 3);

            Controls.Add(table);
        }

        private void ChooseInput()
        {
            using var ofd = new OpenFileDialog
            {
                Filter = "Texto|*.txt;*.log;*.lst|Todos|*.*",
                Title = "Elegí el archivo de entrada"
            };
            if (ofd.ShowDialog(FindForm()) == DialogResult.OK)
            {
                txtInput.Text = ofd.FileName;
                if (string.IsNullOrWhiteSpace(txtOutput.Text))
                    txtOutput.Text = Path.ChangeExtension(ofd.FileName, ".xlsx");
                AppendLog($"[IN ] {ofd.FileName}");
            }
        }

        private void ChooseOutput()
        {
            using var sfd = new SaveFileDialog
            {
                Filter = "Excel Workbook|*.xlsx",
                Title = "Elegí dónde guardar el Excel",
                FileName = string.IsNullOrWhiteSpace(txtOutput.Text) ? "salida.xlsx" : Path.GetFileName(txtOutput.Text),
                AddExtension = true,
                DefaultExt = "xlsx"
            };
            if (sfd.ShowDialog(FindForm()) == DialogResult.OK)
            {
                txtOutput.Text = sfd.FileName;
                AppendLog($"[OUT] {sfd.FileName}");
            }
        }

        private async Task ConvertFileAsync()
        {
            rtbLog.Clear();
            if (!File.Exists(txtInput.Text))
            {
                AppendLog("⚠ Elegí un archivo de entrada válido.");
                MessageBox.Show(FindForm(), "Elegí un archivo de entrada válido.", "Falta archivo",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (string.IsNullOrWhiteSpace(txtOutput.Text))
            {
                AppendLog("⚠ Elegí un archivo de salida.");
                MessageBox.Show(FindForm(), "Elegí un archivo de salida.", "Falta destino",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                var lines = await File.ReadAllLinesAsync(txtInput.Text, Encoding.UTF8);
                var parsed = TxtParser.ParseLines(lines);
                AppendLog($"Procesando {parsed.Total} línea(s)… Omitidas: {parsed.Skipped}");

                // Guardar Excel como hasta ahora
                ExcelWriter.WriteCardsToExcel(txtOutput.Text, parsed.Records);
                AppendLog($"✔ Archivo generado: {txtOutput.Text}");

                // 👉 notificar a la grilla
                RecordsConverted?.Invoke(parsed.Records.ToList());

                if (chkOpenWhenDone.Checked)
                {
                    try { System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo { FileName = txtOutput.Text, UseShellExecute = true }); }
                    catch { /* ignore */ }
                }

                MessageBox.Show(FindForm(),
                    $"Listo.\nFilas convertidas: {parsed.Converted}\nFilas omitidas: {parsed.Skipped}\nArchivo: {txtOutput.Text}",
                    "Conversión completa", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                AppendLog($"✖ Error: {ex.Message}");
                MessageBox.Show(FindForm(), $"Error:\n{ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void AppendLog(string message) => rtbLog.AppendText(message + Environment.NewLine);
    }
}
