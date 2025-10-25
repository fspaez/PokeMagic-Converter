using DocumentFormat.OpenXml.Spreadsheet;
using System.Text;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using Control = System.Windows.Forms.Control;
using System.Drawing;
using Font = System.Drawing.Font;

namespace Converter
{
    internal static class Program
    {
        /// <summary>
        ///  The main entry point for the application.
        /// </summary>
        [STAThread]
        static void Main()
        {
            // To customize application configuration such as set high DPI settings or default font,
            // see https://aka.ms/applicationconfiguration.
            ApplicationConfiguration.Initialize();
            Application.Run(new ConverterForm());
        }

        public class ConverterForm : Form
        {
            private TextBox txtInput = new TextBox() { ReadOnly = true };
            private Button btnBrowseIn = new Button() { Text = "Elegir .txt..." };
            private TextBox txtOutput = new TextBox() { ReadOnly = true };
            private Button btnBrowseOut = new Button() { Text = "Guardar .xlsx..." };
            private Button btnConvert = new Button() { Text = "Convertir" };
            private CheckBox chkOpenWhenDone = new CheckBox() { Text = "Abrir al finalizar" };
            private RichTextBox rtbLog = new RichTextBox() { ReadOnly = true, BorderStyle = BorderStyle.FixedSingle };

            public ConverterForm()
            {
                Text = "TXT → Excel (MTG)";
                StartPosition = FormStartPosition.CenterScreen;

                // Tamaño y escalado
                AutoScaleMode = AutoScaleMode.Dpi;
                Font = new Font("Segoe UI", 10f, FontStyle.Regular, GraphicsUnit.Point);
                ClientSize = new Size(840, 520);
                MinimumSize = new Size(720, 460);

                // Título
                var lblTitle = new Label
                {
                    Text = "Conversor de listado a Excel",
                    AutoSize = true,
                    Font = new Font(Font, FontStyle.Bold)
                };

                // Layout principal (dos filas arriba para entradas y una grande para el log)
                var table = new TableLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    ColumnCount = 3,
                    RowCount = 5,
                    Padding = new Padding(16),
                };
                table.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 160));  // etiqueta
                table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));   // textbox
                table.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 160));  // botón

                table.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // título
                table.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // input
                table.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // output
                table.RowStyles.Add(new RowStyle(SizeType.Percent, 100)); // log
                table.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // acciones

                // Fila 0: título (ocupa las 3 columnas)
                table.Controls.Add(lblTitle, 0, 0);
                table.SetColumnSpan(lblTitle, 3);
                lblTitle.Margin = new Padding(0, 0, 0, 12);

                // Fila 1: input
                var lblIn = new Label { Text = "Archivo de entrada (.txt):", AutoSize = true, TextAlign = ContentAlignment.MiddleLeft };
                txtInput.Dock = DockStyle.Fill;
                btnBrowseIn.AutoSize = true; btnBrowseIn.MinimumSize = new Size(140, 38);

                table.Controls.Add(lblIn, 0, 1);
                table.Controls.Add(txtInput, 1, 1);
                table.Controls.Add(btnBrowseIn, 2, 1);

                // Fila 2: output
                var lblOut = new Label { Text = "Archivo de salida (.xlsx):", AutoSize = true, TextAlign = ContentAlignment.MiddleLeft };
                txtOutput.Dock = DockStyle.Fill;
                btnBrowseOut.AutoSize = true; btnBrowseOut.MinimumSize = new Size(140, 38);

                table.Controls.Add(lblOut, 0, 2);
                table.Controls.Add(txtOutput, 1, 2);
                table.Controls.Add(btnBrowseOut, 2, 2);

                // Fila 3: log (ocupa las 3 columnas)
                rtbLog.Dock = DockStyle.Fill;
                rtbLog.Font = new Font("Cascadia Code, Consolas, Courier New", 9.5f);
                rtbLog.BackColor = System.Drawing.Color.White;
                rtbLog.Margin = new Padding(0, 12, 0, 12);
                table.Controls.Add(rtbLog, 0, 3);
                table.SetColumnSpan(rtbLog, 3);

                // Fila 4: acciones (checkbox + botón Convertir a la derecha)
                var panelActions = new TableLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    ColumnCount = 3,
                };
                panelActions.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
                panelActions.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
                panelActions.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

                chkOpenWhenDone.AutoSize = true;
                btnConvert.AutoSize = true; btnConvert.MinimumSize = new Size(160, 44);

                panelActions.Controls.Add(chkOpenWhenDone, 0, 0);
                panelActions.Controls.Add(btnConvert, 2, 0);
                table.Controls.Add(panelActions, 0, 4);
                table.SetColumnSpan(panelActions, 3);

                Controls.Add(table);

                // Comportamiento
                AcceptButton = btnConvert;
                btnBrowseIn.Click += (s, e) => ChooseInput();
                btnBrowseOut.Click += (s, e) => ChooseOutput();
                btnConvert.Click += (s, e) => ConvertFile();
            }

            void ChooseInput()
            {
                using var ofd = new OpenFileDialog
                {
                    Filter = "Texto|*.txt;*.log;*.lst|Todos|*.*",
                    Title = "Elegí el archivo de entrada"
                };
                if (ofd.ShowDialog(this) == DialogResult.OK)
                {
                    txtInput.Text = ofd.FileName;
                    if (string.IsNullOrWhiteSpace(txtOutput.Text))
                        txtOutput.Text = System.IO.Path.ChangeExtension(ofd.FileName, ".xlsx");
                    AppendLog($"[IN ] {ofd.FileName}");
                }
            }

            void ChooseOutput()
            {
                using var sfd = new SaveFileDialog
                {
                    Filter = "Excel Workbook|*.xlsx",
                    Title = "Elegí dónde guardar el Excel",
                    FileName = string.IsNullOrWhiteSpace(txtOutput.Text) ? "salida.xlsx" : System.IO.Path.GetFileName(txtOutput.Text),
                    AddExtension = true,
                    DefaultExt = "xlsx"
                };
                if (sfd.ShowDialog(this) == DialogResult.OK)
                {
                    txtOutput.Text = sfd.FileName;
                    AppendLog($"[OUT] {sfd.FileName}");
                }
            }

            void ConvertFile()
            {
                rtbLog.Clear();
                if (!System.IO.File.Exists(txtInput.Text))
                {
                    AppendLog("⚠ Elegí un archivo de entrada válido.");
                    MessageBox.Show(this, "Elegí un archivo de entrada válido.", "Falta archivo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                if (string.IsNullOrWhiteSpace(txtOutput.Text))
                {
                    AppendLog("⚠ Elegí un archivo de salida.");
                    MessageBox.Show(this, "Elegí un archivo de salida.", "Falta destino", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                var lines = System.IO.File.ReadAllLines(txtInput.Text, Encoding.UTF8)
                                          .Where(l => !string.IsNullOrWhiteSpace(l))
                                          .ToList();

                var regex = new Regex(@"^\s*(\d+)\s+(.+?)\s+\(([^)]+)\)\s+([^\s]+)(?:\s+(\*F\*))?\s*$",
                                      RegexOptions.Compiled);

                int ok = 0, bad = 0;
                AppendLog($"Procesando {lines.Count} línea(s)…");

                // --- ClosedXML: crear Excel y llenar ---
                using var wb = new XLWorkbook();
                var ws = wb.Worksheets.Add("Cartas");

                // Encabezados
                ws.Cell(1, 1).Value = "Cantidad";
                ws.Cell(1, 2).Value = "Nombre";
                ws.Cell(1, 3).Value = "Expansion";
                ws.Cell(1, 4).Value = "Codigo";
                ws.Cell(1, 5).Value = "Foil";
                ws.Row(1).Style.Font.Bold = true;
                ws.Row(1).Style.Fill.BackgroundColor = XLColor.FromHtml("#F0F0F0");

                int row = 2;
                foreach (var raw in lines)
                {
                    var line = raw.Trim();
                    if (line.StartsWith("#")) continue;

                    var m = regex.Match(line);
                    if (!m.Success)
                    {
                        var fallback = regex.Match(CompressSpaces(line));
                        if (!fallback.Success) { bad++; AppendLog($"  - Omitida: {line}"); continue; }
                        else m = fallback;
                    }

                    var cantidadTxt = m.Groups[1].Value.Trim();
                    var nombre = m.Groups[2].Value.Trim();
                    var expansion = m.Groups[3].Value.Trim();
                    var codigoRaw = m.Groups[4].Value.Trim();
                    var foil = (m.Groups[5].Success && m.Groups[5].Value.Contains("*F*")) ? "*F*" : "";

                    var sóloNros = new string(codigoRaw.Where(char.IsDigit).ToArray());
                    var codigo = string.IsNullOrEmpty(sóloNros) ? codigoRaw : sóloNros;

                    if (int.TryParse(cantidadTxt, out var cantidad))
                        ws.Cell(row, 1).Value = cantidad;
                    else
                        ws.Cell(row, 1).Value = cantidadTxt;

                    ws.Cell(row, 2).Value = nombre;
                    ws.Cell(row, 3).Value = expansion;
                    ws.Cell(row, 4).Value = codigo;
                    ws.Cell(row, 5).Value = foil;

                    row++; ok++;
                }

                // Estética
                var used = ws.RangeUsed();
                if (used != null)
                {
                    used.Style.Font.FontName = "Segoe UI";
                    used.Style.Alignment.Vertical = ClosedXML.Excel.XLAlignmentVerticalValues.Center;
                    ws.Columns().AdjustToContents();
                    ws.SheetView.FreezeRows(1);
                    used.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                    used.Style.Border.InsideBorder = XLBorderStyleValues.Hair;
                }

                wb.SaveAs(txtOutput.Text);

                AppendLog($"✔ Listo. Filas convertidas: {ok}. Filas saltadas: {bad}.");
                AppendLog($"Archivo: {txtOutput.Text}");

                if (chkOpenWhenDone.Checked)
                {
                    try { System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo { FileName = txtOutput.Text, UseShellExecute = true }); }
                    catch { /* ignore */ }
                }

                MessageBox.Show(this, $"Listo.\nFilas convertidas: {ok}\nFilas omitidas: {bad}\nArchivo: {txtOutput.Text}",
                    "Conversión completa", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }

            void AppendLog(string message)
            {
                rtbLog.AppendText(message + Environment.NewLine);
            }

            static string CompressSpaces(string s)
            {
                var sb = new StringBuilder(s.Length);
                bool prevSpace = false;
                foreach (var ch in s)
                {
                    if (char.IsWhiteSpace(ch))
                    {
                        if (!prevSpace) sb.Append(' ');
                        prevSpace = true;
                    }
                    else
                    {
                        sb.Append(ch);
                        prevSpace = false;
                    }
                }
                return sb.ToString().Trim();
            }
        }
    }
}