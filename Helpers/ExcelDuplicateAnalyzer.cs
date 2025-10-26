using ClosedXML.Excel;
using System.Text.RegularExpressions;

namespace Converter.Helpers
{
    public static class ExcelDuplicateAnalyzer
    {
        /// <summary>
        /// Analiza múltiples Excel (formato de salida del conversor) y detecta cartas presentes en 2+ archivos.
        /// Agrupa por Nombre normalizado. Si querés ajustar la clave de agrupación, cambiá GetKey().
        /// </summary>
        public static DuplicateAnalysisResult Analyze(IReadOnlyList<string> filePaths)
        {
            var map = new Dictionary<string, (string Name, Dictionary<string, int> PerFile)>(StringComparer.OrdinalIgnoreCase);
            int filesProcessed = 0;

            foreach (var path in filePaths)
            {
                if (!File.Exists(path)) continue;

                using var wb = new XLWorkbook(path);
                var ws = wb.Worksheets.FirstOrDefault();
                var used = ws?.RangeUsed();
                if (ws == null || used == null) continue;

                // Detectar columnas por encabezado
                var headerRow = ws.FirstRowUsed().RowNumber();
                var headers = ws.Row(headerRow).Cells().ToDictionary(
                    c => (c.GetString() ?? "").Trim(), c => c.Address.ColumnNumber, StringComparer.OrdinalIgnoreCase);

                int colCantidad = headers.TryGetValue("Cantidad", out var c1) ? c1 : -1;
                int colNombre = headers.TryGetValue("Nombre", out var c2) ? c2 : -1;

                if (colCantidad < 1 || colNombre < 1)
                    continue;

                int firstDataRow = headerRow + 1;
                int lastDataRow = ws.LastRowUsed().RowNumber();

                var fileName = Path.GetFileName(path);
                for (int r = firstDataRow; r <= lastDataRow; r++)
                {
                    var nombre = (ws.Cell(r, colNombre).GetString() ?? "").Trim();
                    if (string.IsNullOrEmpty(nombre)) continue;

                    int cantidad = 0;
                    var cellCantidad = ws.Cell(r, colCantidad);
                    if (cellCantidad.DataType == XLDataType.Number)
                        cantidad = (int)cellCantidad.GetDouble();
                    else
                        int.TryParse(cellCantidad.GetString(), out cantidad);
                    if (cantidad <= 0) cantidad = 1;

                    var key = GetKey(nombre); // <- si querés: Nombre+Expansion, ajustalo acá

                    if (!map.TryGetValue(key, out var entry))
                    {
                        entry = (Name: nombre, PerFile: new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase));
                        map[key] = entry;
                    }

                    entry.PerFile[fileName] = entry.PerFile.TryGetValue(fileName, out var prev) ? prev + cantidad : cantidad;
                    map[key] = entry; // re-asignar tupla
                }

                filesProcessed++;
            }

            // Filtrar solo los que están en 2+ archivos
            var result = new DuplicateAnalysisResult { FilesProcessed = filesProcessed };
            foreach (var kv in map)
            {
                if (kv.Value.PerFile.Keys.Count >= 2)
                    result.Repeated[kv.Key] = kv.Value;
            }
            return result;
        }

        /// <summary>
        /// Escribe dos hojas: Repetidas (detalle por archivo) y Resumen.
        /// </summary>
        public static void WriteResult(string outputPath, DuplicateAnalysisResult result)
        {
            using var outWb = new XLWorkbook();

            var wsDet = outWb.Worksheets.Add("Repetidas");
            wsDet.Cell(1, 1).Value = "Nombre";
            wsDet.Cell(1, 2).Value = "Archivo";
            wsDet.Cell(1, 3).Value = "Cantidad";
            wsDet.Row(1).Style.Font.Bold = true;
            wsDet.Row(1).Style.Fill.BackgroundColor = XLColor.FromHtml("#F0F0F0");

            int row = 2;
            foreach (var kv in result.Repeated.OrderBy(k => k.Value.Name))
            {
                foreach (var perFile in kv.Value.PerFile.OrderBy(p => p.Key))
                {
                    wsDet.Cell(row, 1).Value = kv.Value.Name;
                    wsDet.Cell(row, 2).Value = perFile.Key;
                    wsDet.Cell(row, 3).Value = perFile.Value;
                    row++;
                }
            }

            var wsRes = outWb.Worksheets.Add("Resumen");
            wsRes.Cell(1, 1).Value = "Nombre";
            wsRes.Cell(1, 2).Value = "Archivos (N)";
            wsRes.Cell(1, 3).Value = "Cantidad total";
            wsRes.Cell(1, 4).Value = "Archivos";
            wsRes.Row(1).Style.Font.Bold = true;
            wsRes.Row(1).Style.Fill.BackgroundColor = XLColor.FromHtml("#F0F0F0");

            int r2 = 2;
            foreach (var kv in result.Repeated.OrderBy(k => k.Value.Name))
            {
                var files = kv.Value.PerFile.Keys.OrderBy(s => s).ToList();
                var total = kv.Value.PerFile.Values.Sum();

                wsRes.Cell(r2, 1).Value = kv.Value.Name;
                wsRes.Cell(r2, 2).Value = files.Count;
                wsRes.Cell(r2, 3).Value = total;
                wsRes.Cell(r2, 4).Value = string.Join(", ", files);
                r2++;
            }

            foreach (var ws in new[] { wsDet, wsRes })
            {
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
            }

            outWb.SaveAs(outputPath);
        }

        // ---------- Ajustá la "clave" de comparación acá ----------
        // Por defecto agrupa SOLO por Nombre normalizado (trim + espacios comprimidos, case-insensitive).
        // Si querés: Nombre+Expansion => return Normalize(nombre) + "||" + Normalize(expansion);
        private static string GetKey(string nombre) => Normalize(nombre);

        private static string Normalize(string s)
        {
            s = s.Trim();
            s = Regex.Replace(s, @"\s+", " ");
            return s;
        }
    }
}
