using System.Globalization;
using ClosedXML.Excel;

namespace Converter
{
    public static class GridExcelIO
    {
        public static void GenerateGridTemplate(string path)
        {
            using var wb = new XLWorkbook();
            var ws = wb.Worksheets.Add("Grilla");

            string[] headers = new[]
            {
                "Nombre carta","Cantidad","Precio CK","Precio USD","Precio ARS","Comprador","Pagado","Notas"
            };
            for (int i = 0; i < headers.Length; i++) ws.Cell(1, i + 1).Value = headers[i];
            ws.Row(1).Style.Font.Bold = true;
            ws.Row(1).Style.Fill.BackgroundColor = XLColor.FromHtml("#F0F0F0");
            ws.Columns().AdjustToContents();
            ws.SheetView.FreezeRows(1);
            wb.SaveAs(path);
        }

        public sealed class GridRow
        {
            public string Nombre { get; set; } = "";
            public int Cantidad { get; set; } = 1;
            public decimal PrecioCK { get; set; } = 0m;
            public decimal PrecioUnitarioUSD { get; set; } = 0m;
            public decimal PrecioUnitarioARS { get; set; } = 0m;
            public decimal PrecioUSD { get; set; } = 0m;
            public decimal PrecioARS { get; set; } = 0m;
            public string Comprador { get; set; } = "";
            public bool Pagado { get; set; } = false;
            public string Notas { get; set; } = "";
        }

        public static List<GridRow> ImportGridFromExcel(string path)
        {
            using var wb = new XLWorkbook(path);
            var ws = wb.Worksheets.First();

            var used = ws.RangeUsed();
            if (used == null) return new();

            var headerRow = ws.FirstRowUsed().RowNumber();
            var headers = ws.Row(headerRow).Cells().ToDictionary(
                c => (c.GetString() ?? "").Trim(),
                c => c.Address.ColumnNumber,
                StringComparer.OrdinalIgnoreCase);

            int colNombre = GetCol(headers, "Nombre carta");
            int colCant = GetCol(headers, "Cantidad");
            int colPrecioCK = GetCol(headers, "Precio CK");
            int colUnitUSD = GetCol(headers, "Precio unitario USD", required: false);
            int colUnitARS = GetCol(headers, "Precio unitario ARS", required: false);
            int colPrecioUSD = GetCol(headers, "Precio USD", required: false);
            int colPrecioARS = GetCol(headers, "Precio ARS", required: false);
            int colCompr = GetCol(headers, "Comprador", required: false);
            int colPagado = GetCol(headers, "Pagado", required: false);
            int colNotas = GetCol(headers, "Notas", required: false);

            if (colNombre < 1 || colCant < 1 || colPrecioCK < 1)
                throw new InvalidOperationException("El template debe contener al menos: 'Nombre carta', 'Cantidad', 'Precio CK'.");

            var rows = new List<GridRow>();
            int first = headerRow + 1;
            int last = ws.LastRowUsed().RowNumber();

            for (int r = first; r <= last; r++)
            {
                string nombre = ws.Cell(r, colNombre).GetString().Trim();
                if (string.IsNullOrWhiteSpace(nombre)) continue;

                int cant = ReadInt(ws.Cell(r, colCant).Value);
                decimal ck = ReadDecimal(ws.Cell(r, colPrecioCK).Value);
                decimal unitUsd = (colUnitUSD > 0) ? ReadDecimal(ws.Cell(r, colUnitUSD).Value) : 0m;
                decimal unitArs = (colUnitARS > 0) ? ReadDecimal(ws.Cell(r, colUnitARS).Value) : 0m;
                decimal usd = (colPrecioUSD > 0) ? ReadDecimal(ws.Cell(r, colPrecioUSD).Value) : 0m;
                decimal ars = (colPrecioARS > 0) ? ReadDecimal(ws.Cell(r, colPrecioARS).Value) : 0m;
                string comp = (colCompr > 0) ? ws.Cell(r, colCompr).GetString() : "";
                bool pag = (colPagado > 0) ? ReadBool(ws.Cell(r, colPagado).Value) : false;
                string notas = (colNotas > 0) ? ws.Cell(r, colNotas).GetString() : "";

                rows.Add(new GridRow
                {
                    Nombre = nombre,
                    Cantidad = cant <= 0 ? 1 : cant,
                    PrecioCK = ck < 0 ? 0 : ck,
                    PrecioUnitarioUSD = unitUsd,
                    PrecioUnitarioARS = unitArs,
                    PrecioUSD = usd < 0 ? 0 : usd,
                    PrecioARS = ars < 0 ? 0 : ars,
                    Comprador = comp?.Trim() ?? "",
                    Pagado = pag,
                    Notas = notas ?? ""
                });
            }

            return rows;

            static int GetCol(Dictionary<string, int> map, string name, bool required = true)
                => map.TryGetValue(name, out var c) ? c : (required ? -1 : 0);

            static int ReadInt(object v)
            {
                if (v is double d) return (int)d;
                if (v is string s && int.TryParse(s, out var i)) return i;
                return 0;
            }
            static decimal ReadDecimal(object v)
            {
                if (v is double d) return Convert.ToDecimal(d, CultureInfo.InvariantCulture);
                if (v is string s && decimal.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out var dec))
                    return dec;
                return 0m;
            }
            static bool ReadBool(object v)
            {
                if (v is bool b) return b;
                if (v is double d) return Math.Abs(d) > 0.5;
                if (v is string s)
                {
                    s = s.Trim().ToLowerInvariant();
                    return s is "true" or "1" or "si" or "sí" or "yes";
                }
                return false;
            }
        }

        // al final de la clase GridExcelIO
        public static void ExportGridToExcel(string path, System.Data.DataTable dt)
        {
            using var wb = new XLWorkbook();
            var ws = wb.Worksheets.Add("Grilla");

            // Encabezados
            for (int c = 0; c < dt.Columns.Count; c++)
                ws.Cell(1, c + 1).Value = dt.Columns[c].ColumnName;

            ws.Row(1).Style.Font.Bold = true;
            ws.Row(1).Style.Fill.BackgroundColor = XLColor.FromHtml("#F0F0F0");

            // Filas
            int row = 2;
            foreach (System.Data.DataRow dr in dt.Rows)
            {
                if (dr.RowState == System.Data.DataRowState.Deleted) continue;

                for (int c = 0; c < dt.Columns.Count; c++)
                {
                    var colName = dt.Columns[c].ColumnName;
                    object? val = dr[c];

                    // convertir bool a "SI"/"NO" para mantener consistencia con CSV
                    if (val is bool b) val = b ? "SI" : "NO";

                    ws.Cell(row, c + 1).Value = (XLCellValue)val;
                }
                row++;
            }

            // Formatos
            // Intentamos formatear precio con 2 decimales si existen esas columnas
            var headers = dt.Columns.Cast<System.Data.DataColumn>()
                            .Select((col, idx) => new { col.ColumnName, Index = idx + 1 })
                            .ToDictionary(x => x.ColumnName, x => x.Index, StringComparer.OrdinalIgnoreCase);

            void FormatCurrency(string header)
            {
                if (headers.TryGetValue(header, out int col))
                    ws.Column(col).Style.NumberFormat.Format = "#,##0.00";
            }

            FormatCurrency("Precio CK");
            FormatCurrency("Precio unitario USD");
            FormatCurrency("Precio unitario ARS");
            FormatCurrency("Precio USD");
            FormatCurrency("Precio ARS");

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

            wb.SaveAs(path);
        }

    }
}
