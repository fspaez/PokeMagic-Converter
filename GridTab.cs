using Converter.Model;
using System.Data;
using System.Globalization;
using System.Text;

namespace Converter
{
    public sealed class GridTab : UserControl
    {
        private readonly NumericUpDown numPromo = new() { DecimalPlaces = 2, Increment = 1, Minimum = 0, Maximum = 100, Width = 100 };
        private readonly NumericUpDown numDolar = new() { DecimalPlaces = 2, Increment = 1, Minimum = 0, Maximum = 1000000, Width = 120 };
        private readonly Button btnCalcular = new() { Text = "Calcular", AutoSize = true, MinimumSize = new Size(120, 36) };
        private readonly Button btnExportCsv = new() { Text = "Exportar CSV", AutoSize = true, MinimumSize = new Size(140, 36) };
        private readonly Button btnImportExcel = new() { Text = "Importar Excel", AutoSize = true, MinimumSize = new Size(140, 36) };
        private readonly Button btnTemplate = new() { Text = "Descargar template", AutoSize = true, MinimumSize = new Size(160, 36) };
        private readonly Button btnExportExcel = new() { Text = "Exportar Excel", AutoSize = true, MinimumSize = new Size(140, 36) };
        private readonly Button btnClear = new() { Text = "Limpiar grilla", AutoSize = true, MinimumSize = new Size(140, 36) };

        private readonly TextBox txtFiltroCarta = new() { PlaceholderText = "Filtrar por carta..." };
        private readonly TextBox txtFiltroComprador = new() { PlaceholderText = "Filtrar por comprador..." };
        private readonly Button btnLimpiarFiltros = new() { Text = "Limpiar", AutoSize = true, MinimumSize = new Size(100, 32) };

        private readonly DataGridView grid = new() { Dock = DockStyle.Fill, AllowUserToAddRows = true, AllowUserToDeleteRows = true };
        private readonly ContextMenuStrip ctxMenu = new();

        private readonly DataTable _dt = new();
        private readonly BindingSource _bs = new();

        public IButtonControl AcceptButtonReference => btnCalcular;

        public GridTab()
        {
            Dock = DockStyle.Fill;
            BuildLayout();
        }

        private void BuildLayout()
        {
            var top = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = 72,
                ColumnCount = 12,
                Padding = new Padding(8)
            };
            top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            var lblPromo = new Label { Text = "Promo %", AutoSize = true, Margin = new Padding(8, 8, 8, 0) };
            var lblDolar = new Label { Text = "Dólar MP", AutoSize = true, Margin = new Padding(8, 8, 8, 0) };
            txtFiltroCarta.Width = 220;
            txtFiltroComprador.Width = 220;

            top.Controls.Add(lblPromo, 0, 0);
            top.Controls.Add(numPromo, 1, 0);
            top.Controls.Add(new Label { Text = "   " }, 2, 0);
            top.Controls.Add(lblDolar, 3, 0);
            top.Controls.Add(numDolar, 4, 0);
            top.Controls.Add(btnCalcular, 5, 0);
            top.Controls.Add(btnTemplate, 6, 0);
            top.Controls.Add(btnImportExcel, 7, 0);
            top.Controls.Add(new Label(), 8, 0);
            top.Controls.Add(txtFiltroCarta, 9, 0);
            top.Controls.Add(txtFiltroComprador, 10, 0);
            top.Controls.Add(btnLimpiarFiltros, 11, 0);

            // DataTable schema
            _dt.Columns.Add("Nombre carta", typeof(string));
            _dt.Columns.Add("Cantidad", typeof(int));
            _dt.Columns.Add("Precio CK", typeof(decimal));
            _dt.Columns.Add("Precio unitario USD", typeof(decimal));
            _dt.Columns.Add("Precio unitario ARS", typeof(decimal));
            _dt.Columns.Add("Precio USD", typeof(decimal));
            _dt.Columns.Add("Precio ARS", typeof(decimal));
            _dt.Columns.Add("Comprador", typeof(string));
            _dt.Columns.Add("Pagado", typeof(bool));
            _dt.Columns.Add("Notas", typeof(string));

            _bs.DataSource = _dt.DefaultView;
            grid.DataSource = _bs;

            foreach (DataGridViewColumn col in grid.Columns)
                col.SortMode = DataGridViewColumnSortMode.Automatic;

            grid.AutoGenerateColumns = false;
            grid.Columns.Clear();

            grid.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.EnableResizing;
            grid.ColumnHeadersHeight = 60; // probá 48–56 si querés aún más alto
            grid.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.True;
            grid.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            // opcional: un toque más de presencia
            grid.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 10f, FontStyle.Bold);

            grid.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "Nombre carta",
                HeaderText = "Nombre carta",
                DataPropertyName = "Nombre carta",
                Width = 320,
                SortMode = DataGridViewColumnSortMode.Automatic
            });
            grid.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "Cantidad",
                HeaderText = "Cantidad",
                DataPropertyName = "Cantidad",
                Width = 90,
                SortMode = DataGridViewColumnSortMode.Automatic
            });
            grid.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "Precio CK",
                HeaderText = "Precio CK",
                DataPropertyName = "Precio CK",
                Width = 110,
                DefaultCellStyle = { Format = "N2" },
                SortMode = DataGridViewColumnSortMode.Automatic
            });
            grid.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "Precio unitario USD",
                HeaderText = "Precio unitario USD",
                DataPropertyName = "Precio unitario USD",
                Width = 140,
                ReadOnly = true,
                DefaultCellStyle = { Format = "N2" },
                SortMode = DataGridViewColumnSortMode.Automatic
            });

            grid.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "Precio unitario ARS",
                HeaderText = "Precio unitario ARS",
                DataPropertyName = "Precio unitario ARS",
                Width = 140,
                ReadOnly = true,
                DefaultCellStyle = { Format = "N2" },
                SortMode = DataGridViewColumnSortMode.Automatic
            });

            grid.Columns.Add(new DataGridViewTextBoxColumn
            { // NUEVA
                Name = "Precio USD",
                HeaderText = "Precio USD",
                DataPropertyName = "Precio USD",
                Width = 110,
                ReadOnly = true,
                DefaultCellStyle = { Format = "N2" },
                SortMode = DataGridViewColumnSortMode.Automatic
            });
            grid.Columns.Add(new DataGridViewTextBoxColumn
            { // RENOMBRADA
                Name = "Precio ARS",
                HeaderText = "Precio ARS",
                DataPropertyName = "Precio ARS",
                Width = 110,
                ReadOnly = true,
                DefaultCellStyle = { Format = "N2" },
                SortMode = DataGridViewColumnSortMode.Automatic
            });
            grid.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "Comprador",
                HeaderText = "Comprador",
                DataPropertyName = "Comprador",
                Width = 200,
                SortMode = DataGridViewColumnSortMode.Automatic
            });
            grid.Columns.Add(new DataGridViewCheckBoxColumn
            {
                Name = "Pagado",
                HeaderText = "Pagado",
                DataPropertyName = "Pagado",
                Width = 80,
                SortMode = DataGridViewColumnSortMode.Automatic
            });
            grid.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "Notas",
                HeaderText = "Notas",
                DataPropertyName = "Notas",
                Width = 240,
                SortMode = DataGridViewColumnSortMode.Automatic
            });


            grid.RowPrePaint += (s, e) =>
            {
                if (e.RowIndex < 0) return;
                var row = grid.Rows[e.RowIndex];
                if (row.IsNewRow) return;

                bool pagado = row.Cells["Pagado"].Value is bool b && b;
                var comprador = row.Cells["Comprador"].Value?.ToString() ?? "";

                if (pagado) row.DefaultCellStyle.BackColor = Color.FromArgb(210, 245, 210);
                else if (!string.IsNullOrWhiteSpace(comprador)) row.DefaultCellStyle.BackColor = Color.FromArgb(255, 250, 205);
                else row.DefaultCellStyle.BackColor = Color.White;
            };

            var mnuDuplicar = new ToolStripMenuItem("Duplicar fila", null, (_, __) => DuplicateSelectedRow());
            ctxMenu.Items.Add(mnuDuplicar);
            grid.ContextMenuStrip = ctxMenu;
            grid.MouseDown += (s, e) =>
            {
                if (e.Button == MouseButtons.Right)
                {
                    var hit = grid.HitTest(e.X, e.Y);
                    if (hit.RowIndex >= 0)
                    {
                        grid.ClearSelection();
                        grid.Rows[hit.RowIndex].Selected = true;
                        grid.CurrentCell = grid.Rows[hit.RowIndex].Cells[0];
                    }
                }
            };

            // eventos
            btnCalcular.Click += (_, __) => RecalculateAll();
            btnExportCsv.Click += (_, __) => ExportCsv();
            btnImportExcel.Click += (_, __) => ImportExcel();
            btnTemplate.Click += (_, __) => DownloadTemplate();
            btnExportExcel.Click += (_, __) => ExportExcel();
            btnClear.Click += (_, __) => ClearGrid();

            txtFiltroCarta.TextChanged += (_, __) => ApplyFilters();
            txtFiltroComprador.TextChanged += (_, __) => ApplyFilters();
            btnLimpiarFiltros.Click += (_, __) =>
            {
                txtFiltroCarta.Clear();
                txtFiltroComprador.Clear();
                ApplyFilters();
            };

            // Recalcular fila cuando cambia Precio CK / Cantidad
            grid.CellEndEdit += (_, e) => RecalculateRowIfNeeded(e.RowIndex, e.ColumnIndex);

            // Para cambios en checkbox Pagado (se confirma con commit)
            grid.CurrentCellDirtyStateChanged += (_, __) =>
            {
                if (grid.IsCurrentCellDirty)
                    grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
            };

            // Si cambia Promo% o Dólar, recalcular todo (opcional pero recomendable)
            numPromo.ValueChanged += (_, __) => RecalculateAll();
            numDolar.ValueChanged += (_, __) => RecalculateAll();

            var root = new TableLayoutPanel { Dock = DockStyle.Fill, RowCount = 3 };
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.Controls.Add(top, 0, 0);
            root.Controls.Add(grid, 0, 1);

            var bottom = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, Dock = DockStyle.Fill, Padding = new Padding(8) };
            bottom.Controls.Add(btnExportExcel);
            bottom.Controls.Add(btnExportCsv);
            bottom.Controls.Add(btnClear);
            root.Controls.Add(bottom, 0, 2);

            Controls.Add(root);
        }

        public void LoadFromRecords(IReadOnlyList<CardRecord> records)
        {
            _dt.Clear();
            foreach (var r in records)
            {
                var row = _dt.NewRow();
                row["Nombre carta"] = r.Nombre;
                row["Cantidad"] = r.Cantidad;
                row["Precio CK"] = 0m;
                row["Precio unitario USD"] = 0m;
                row["Precio unitario ARS"] = 0m;
                row["Precio USD"] = 0m;
                row["Precio ARS"] = 0m;
                row["Comprador"] = string.Empty;
                row["Pagado"] = false;
                row["Notas"] = r.Notas ?? "";
                _dt.Rows.Add(row);
            }
            numPromo.Value = 0;
            numDolar.Value = 0;
            txtFiltroCarta.Clear();
            txtFiltroComprador.Clear();
            ApplyFilters();
        }

        private void RecalculateAll()
        {
            foreach (DataRow dr in _dt.Rows)
            {
                if (dr.RowState == DataRowState.Deleted) continue;
                RecalculateRow(dr);
            }
        }

        private void RecalculateRowIfNeeded(int rowIndex, int columnIndex)
        {
            if (rowIndex < 0 || columnIndex < 0) return;
            if (rowIndex >= grid.Rows.Count) return;

            var row = grid.Rows[rowIndex];
            if (row.IsNewRow) return;

            var colName = grid.Columns[columnIndex]?.Name ?? "";

            // Solo recalcular si tocó Precio CK o Cantidad
            if (!colName.Equals("Precio CK", StringComparison.OrdinalIgnoreCase) &&
                !colName.Equals("Cantidad", StringComparison.OrdinalIgnoreCase))
                return;

            if (row.DataBoundItem is not DataRowView drv) return;

            RecalculateRow(drv.Row);
        }

        private void RecalculateRow(DataRow dr)
        {
            var promo = (decimal)numPromo.Value;
            var dolar = (decimal)numDolar.Value;

            decimal ck = dr["Precio CK"] != DBNull.Value
                ? Convert.ToDecimal(dr["Precio CK"], CultureInfo.InvariantCulture)
                : 0m;

            int cant = dr["Cantidad"] != DBNull.Value
                ? Convert.ToInt32(dr["Cantidad"])
                : 1;

            if (cant <= 0) cant = 1;

            var unitUsd = ck * (1 - (promo / 100m));
            var unitArs = unitUsd * dolar;

            var totalUsd = unitUsd * cant;
            var totalArs = unitArs * cant;

            dr["Precio unitario USD"] = Math.Round(unitUsd, 2, MidpointRounding.AwayFromZero);
            dr["Precio unitario ARS"] = Math.Round(unitArs, 2, MidpointRounding.AwayFromZero);
            dr["Precio USD"] = Math.Round(totalUsd, 2, MidpointRounding.AwayFromZero);
            dr["Precio ARS"] = Math.Round(totalArs, 2, MidpointRounding.AwayFromZero);
        }


        private void DuplicateSelectedRow()
        {
            if (grid.SelectedRows.Count == 0) return;

            var selectedGridRow = grid.SelectedRows[0];
            if (selectedGridRow.IsNewRow) return;

            if (selectedGridRow.DataBoundItem is not DataRowView drv) return;

            var src = drv.Row;

            // índice en el DataTable (base). Insertamos justo después.
            int tableIndex = _dt.Rows.IndexOf(src);
            int insertIndex = Math.Min(tableIndex + 1, _dt.Rows.Count);

            var dst = _dt.NewRow();
            dst["Nombre carta"] = src["Nombre carta"];
            dst["Cantidad"] = src["Cantidad"];
            dst["Precio CK"] = src["Precio CK"];

            // columnas nuevas (ver sección 2)
            dst["Precio unitario USD"] = src.Table.Columns.Contains("Precio unitario USD") ? src["Precio unitario USD"] : 0m;
            dst["Precio unitario ARS"] = src.Table.Columns.Contains("Precio unitario ARS") ? src["Precio unitario ARS"] : 0m;

            dst["Precio USD"] = src.Table.Columns.Contains("Precio USD") ? src["Precio USD"] : 0m;
            dst["Precio ARS"] = src.Table.Columns.Contains("Precio ARS") ? src["Precio ARS"] : 0m;

            dst["Comprador"] = src["Comprador"];
            dst["Pagado"] = src["Pagado"];
            dst["Notas"] = src["Notas"];

            _dt.Rows.InsertAt(dst, insertIndex);

            // dejar seleccionada la nueva fila (si no hay sort activo)
            try
            {
                // en grid, la fila insertada puede moverse si hay sorting,
                // pero si no hay sort, esto la marca bien.
                grid.ClearSelection();
                var dv = (DataView)_bs.DataSource;
                int viewIndex = dv.Find(dst["Nombre carta"]); // no siempre funciona si no hay Sort/Find
            }
            catch { /* ignore */ }
        }


        private void ApplyFilters()
        {
            string fCarta = txtFiltroCarta.Text?.Trim() ?? "";
            string fCompr = txtFiltroComprador.Text?.Trim() ?? "";
            string esc(string s) => s.Replace("'", "''");

            var filters = new List<string>();
            if (fCarta.Length > 0) filters.Add($"[Nombre carta] LIKE '%{esc(fCarta)}%'");
            if (fCompr.Length > 0) filters.Add($"[Comprador] LIKE '%{esc(fCompr)}%'");

            ((DataView)_bs.DataSource).RowFilter = filters.Count == 0 ? "" : string.Join(" AND ", filters);
        }

        private void ExportCsv()
        {
            using var sfd = new SaveFileDialog
            {
                Filter = "CSV (separado por ;)|*.csv",
                Title = "Guardar CSV",
                FileName = "cotizador.csv",
                AddExtension = true,
                DefaultExt = "csv"
            };
            if (sfd.ShowDialog(FindForm()) != DialogResult.OK) return;

            var sb = new StringBuilder();
            sb.AppendLine("Nombre carta;Cantidad;Precio CK;Precio unitario USD;Precio unitario ARS;Precio USD;Precio ARS;Comprador;Pagado;Notas");

            foreach (DataRow dr in _dt.Rows)
            {
                if (dr.RowState == DataRowState.Deleted) continue;

                string nombre = CsvEscape(dr["Nombre carta"]?.ToString());
                string cant = Convert.ToInt32(dr["Cantidad"]).ToString(CultureInfo.InvariantCulture);
                string ck = Convert.ToDecimal(dr["Precio CK"]).ToString(CultureInfo.InvariantCulture);
                string unitUsd = Convert.ToDecimal(dr["Precio unitario USD"]).ToString(CultureInfo.InvariantCulture);
                string unitArs = Convert.ToDecimal(dr["Precio unitario ARS"]).ToString(CultureInfo.InvariantCulture);
                string usd = Convert.ToDecimal(dr["Precio USD"]).ToString(CultureInfo.InvariantCulture);
                string ars = Convert.ToDecimal(dr["Precio ARS"]).ToString(CultureInfo.InvariantCulture);
                string comp = CsvEscape(dr["Comprador"]?.ToString());
                string pagado = (dr["Pagado"] is bool b && b) ? "SI" : "NO";
                string notas = CsvEscape(dr["Notas"]?.ToString());

                sb.AppendLine($"{nombre};{cant};{ck};{unitUsd};{unitArs};{usd};{ars};{comp};{pagado};{notas}");
            }


            File.WriteAllText(sfd.FileName, sb.ToString(), new UTF8Encoding(encoderShouldEmitUTF8Identifier: true));
            try { System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo { FileName = sfd.FileName, UseShellExecute = true }); }
            catch { /* ignore */ }
        }
        private static string CsvEscape(string? value)
        {
            if (string.IsNullOrEmpty(value))
                return "";

            bool mustQuote =
                value.Contains(';') ||
                value.Contains(',') ||
                value.Contains('"') ||
                value.Contains('\n') ||
                value.Contains('\r');

            if (value.Contains('"'))
                value = value.Replace("\"", "\"\""); // escapar comillas

            return mustQuote ? $"\"{value}\"" : value;
        }
        private void ImportExcel()
        {
            using var ofd = new OpenFileDialog
            {
                Filter = "Excel Workbook|*.xlsx",
                Title = "Seleccioná el Excel de la grilla (template)"
            };
            if (ofd.ShowDialog(FindForm()) != DialogResult.OK) return;

            try
            {
                var rows = GridExcelIO.ImportGridFromExcel(ofd.FileName);
                foreach (var r in rows)
                {
                    var dr = _dt.NewRow();
                    dr["Nombre carta"] = r.Nombre;
                    dr["Cantidad"] = r.Cantidad <= 0 ? 1 : r.Cantidad;
                    dr["Precio CK"] = r.PrecioCK;
                    dr["Precio unitario USD"] = r.PrecioUnitarioUSD;
                    dr["Precio unitario ARS"] = r.PrecioUnitarioARS;
                    dr["Precio USD"] = r.PrecioUSD;
                    dr["Precio ARS"] = r.PrecioARS;
                    dr["Comprador"] = r.Comprador ?? "";
                    dr["Pagado"] = r.Pagado;
                    dr["Notas"] = r.Notas ?? "";
                    _dt.Rows.Add(dr);
                }
                MessageBox.Show(FindForm(), $"Importadas {rows.Count} filas.", "Importación completada",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(FindForm(), $"Error importando Excel:\n{ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void DownloadTemplate()
        {
            using var sfd = new SaveFileDialog
            {
                Filter = "Excel Workbook|*.xlsx",
                Title = "Guardar template",
                FileName = "GrillaTemplate.xlsx",
                AddExtension = true,
                DefaultExt = "xlsx"
            };
            if (sfd.ShowDialog(FindForm()) != DialogResult.OK) return;

            try
            {
                GridExcelIO.GenerateGridTemplate(sfd.FileName);
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                {
                    FileName = sfd.FileName,
                    UseShellExecute = true
                });
            }
            catch (Exception ex)
            {
                MessageBox.Show(FindForm(), $"Error generando template:\n{ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void ExportExcel()
        {
            using var sfd = new SaveFileDialog
            {
                Filter = "Excel Workbook|*.xlsx",
                Title = "Guardar Excel",
                FileName = "cotizador.xlsx",
                AddExtension = true,
                DefaultExt = "xlsx"
            };
            if (sfd.ShowDialog(FindForm()) != DialogResult.OK) return;

            try
            {
                // Exporta exactamente lo que se ve en la grilla (DataTable base)
                GridExcelIO.ExportGridToExcel(sfd.FileName, ((DataView)_bs.DataSource).ToTable());
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo { FileName = sfd.FileName, UseShellExecute = true });
            }
            catch (Exception ex)
            {
                MessageBox.Show(FindForm(), $"Error exportando Excel:\n{ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void ClearGrid()
        {
            var confirm = MessageBox.Show(FindForm(),
                "Esto vaciará la grilla actual. ¿Querés continuar?",
                "Limpiar grilla", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (confirm != DialogResult.Yes) return;

            // Limpiar datos
            _dt.Clear();

            // Resetear filtros/valores
            ((DataView)_bs.DataSource).RowFilter = string.Empty;
            txtFiltroCarta.Clear();
            txtFiltroComprador.Clear();

            numPromo.Value = 0;
            numDolar.Value = 0;

            // Quitar selección y refrescar
            grid.ClearSelection();
            grid.Refresh();
        }
    }
}
