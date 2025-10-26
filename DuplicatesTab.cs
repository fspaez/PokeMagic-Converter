using Converter.Helpers;

namespace Converter
{
    // ==========================================
    // TAB 2: DETECTAR DUPLICADOS ENTRE EXCELS
    // ==========================================
    public sealed class DuplicatesTab : UserControl
    {
        private readonly ListBox lstFiles = new() { HorizontalScrollbar = true, SelectionMode = SelectionMode.MultiExtended, Dock = DockStyle.Fill };
        private readonly Button btnAddFiles = new() { Text = "Agregar .xlsx..." };
        private readonly Button btnRemoveFiles = new() { Text = "Quitar seleccionados" };
        private readonly TextBox txtDupOut = new() { ReadOnly = true };
        private readonly Button btnBrowseDupOut = new() { Text = "Guardar resultado..." };
        private readonly Button btnAnalyze = new() { Text = "Analizar duplicados" };
        private readonly CheckBox chkOpenDupWhenDone = new() { Text = "Abrir al finalizar" };
        private readonly RichTextBox rtbDupLog = new() { ReadOnly = true, BorderStyle = BorderStyle.FixedSingle, Dock = DockStyle.Fill };

        public IButtonControl AcceptButtonReference => btnAnalyze;

        public DuplicatesTab()
        {
            Dock = DockStyle.Fill;

            var lblTitle = new Label
            {
                Text = "Detectar cartas duplicadas entre múltiples Excel",
                AutoSize = true,
                Font = new Font(Font, FontStyle.Bold)
            };

            var table = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 3,
                RowCount = 6,
                Padding = new Padding(16),
            };
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 180));
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 220));

            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.RowStyles.Add(new RowStyle(SizeType.Percent, 60));
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            table.RowStyles.Add(new RowStyle(SizeType.Percent, 40));

            table.Controls.Add(lblTitle, 0, 0);
            table.SetColumnSpan(lblTitle, 3);
            lblTitle.Margin = new Padding(0, 0, 0, 12);

            var lblFiles = new Label { Text = "Archivos (.xlsx) a analizar:", AutoSize = true };
            table.Controls.Add(lblFiles, 0, 1);
            table.SetColumnSpan(lblFiles, 3);

            var panelFileButtons = new FlowLayoutPanel()
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.LeftToRight,
                AutoSize = true
            };
            btnAddFiles.AutoSize = true; btnAddFiles.MinimumSize = new Size(160, 38);
            btnRemoveFiles.AutoSize = true; btnRemoveFiles.MinimumSize = new Size(160, 38);
            panelFileButtons.Controls.AddRange(new Control[] { btnAddFiles, btnRemoveFiles });

            table.Controls.Add(lstFiles, 0, 2);
            table.SetColumnSpan(lstFiles, 2);
            table.Controls.Add(panelFileButtons, 2, 2);

            var lblOut = new Label { Text = "Archivo de salida (duplicados):", AutoSize = true };
            table.Controls.Add(lblOut, 0, 3);
            table.SetColumnSpan(lblOut, 3);

            var panelOut = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2 };
            panelOut.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            panelOut.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 220));
            txtDupOut.Dock = DockStyle.Fill;
            btnBrowseDupOut.AutoSize = true; btnBrowseDupOut.MinimumSize = new Size(180, 38);
            panelOut.Controls.Add(txtDupOut, 0, 0);
            panelOut.Controls.Add(btnBrowseDupOut, 1, 0);
            table.Controls.Add(panelOut, 0, 4);
            table.SetColumnSpan(panelOut, 3);

            var panelBottom = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3 };
            panelBottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            panelBottom.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            panelBottom.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            rtbDupLog.Font = new Font("Cascadia Code, Consolas, Courier New", 9.5f);
            rtbDupLog.BackColor = Color.White;
            rtbDupLog.Margin = new Padding(0, 12, 12, 0);
            chkOpenDupWhenDone.AutoSize = true;
            btnAnalyze.AutoSize = true; btnAnalyze.MinimumSize = new Size(200, 44);

            panelBottom.Controls.Add(rtbDupLog, 0, 0);
            panelBottom.Controls.Add(chkOpenDupWhenDone, 1, 0);
            panelBottom.Controls.Add(btnAnalyze, 2, 0);

            table.Controls.Add(panelBottom, 0, 5);
            table.SetColumnSpan(panelBottom, 3);

            Controls.Add(table);

            btnAddFiles.Click += (_, __) => AddExcelFiles();
            btnRemoveFiles.Click += (_, __) => RemoveSelectedFiles();
            btnBrowseDupOut.Click += (_, __) => ChooseDupOutput();
            btnAnalyze.Click += async (_, __) => await AnalyzeAsync();
        }

        private void AddExcelFiles()
        {
            using var ofd = new OpenFileDialog
            {
                Filter = "Excel Workbook|*.xlsx",
                Title = "Seleccioná uno o varios Excel",
                Multiselect = true
            };
            if (ofd.ShowDialog(FindForm()) == DialogResult.OK)
            {
                foreach (var f in ofd.FileNames)
                    if (!lstFiles.Items.Contains(f)) lstFiles.Items.Add(f);
                Log($"Agregados {ofd.FileNames.Length} archivo(s). Total: {lstFiles.Items.Count}");
                if (string.IsNullOrWhiteSpace(txtDupOut.Text))
                    txtDupOut.Text = Path.Combine(Path.GetDirectoryName(ofd.FileNames.First()) ?? "", "duplicados.xlsx");
            }
        }

        private void RemoveSelectedFiles()
        {
            var selected = lstFiles.SelectedItems.Cast<object>().ToList();
            foreach (var s in selected) lstFiles.Items.Remove(s);
            Log($"Quitados {selected.Count} archivo(s). Total: {lstFiles.Items.Count}");
        }

        private void ChooseDupOutput()
        {
            using var sfd = new SaveFileDialog
            {
                Filter = "Excel Workbook|*.xlsx",
                Title = "Elegí dónde guardar el resultado",
                FileName = string.IsNullOrWhiteSpace(txtDupOut.Text) ? "duplicados.xlsx" : Path.GetFileName(txtDupOut.Text),
                AddExtension = true,
                DefaultExt = "xlsx"
            };
            if (sfd.ShowDialog(FindForm()) == DialogResult.OK)
                txtDupOut.Text = sfd.FileName;
        }

        private async Task AnalyzeAsync()
        {
            rtbDupLog.Clear();
            if (lstFiles.Items.Count < 2)
            {
                Log("⚠ Agregá al menos dos archivos para comparar.");
                MessageBox.Show(FindForm(), "Agregá al menos dos archivos para comparar.", "Faltan archivos",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (string.IsNullOrWhiteSpace(txtDupOut.Text))
            {
                Log("⚠ Elegí un archivo de salida.");
                MessageBox.Show(FindForm(), "Elegí un archivo de salida.", "Falta destino",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                var files = lstFiles.Items.Cast<string>().ToList();
                var result = await Task.Run(() => ExcelDuplicateAnalyzer.Analyze(files));

                if (result.Repeated.Count == 0)
                {
                    Log("No se encontraron cartas repetidas entre archivos.");
                    MessageBox.Show(FindForm(), "No se encontraron cartas repetidas entre archivos.", "Resultado",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                ExcelDuplicateAnalyzer.WriteResult(txtDupOut.Text, result);

                Log($"✔ Resultado guardado: {txtDupOut.Text}");
                Log($"Cartas repetidas: {result.Repeated.Count}");
                Log($"Archivos analizados: {result.FilesProcessed}");

                if (chkOpenDupWhenDone.Checked)
                {
                    try { System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo { FileName = txtDupOut.Text, UseShellExecute = true }); }
                    catch { /* ignore */ }
                }

                MessageBox.Show(FindForm(),
                    $"Listo.\nCartas repetidas: {result.Repeated.Count}\nArchivos analizados: {result.FilesProcessed}\nArchivo: {txtDupOut.Text}",
                    "Análisis completado", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                Log($"✖ Error: {ex.Message}");
                MessageBox.Show(FindForm(), $"Error:\n{ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void Log(string message) => rtbDupLog.AppendText(message + Environment.NewLine);
    }
}
