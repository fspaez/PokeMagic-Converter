using ClosedXML.Excel;
using Converter.Model;

namespace Converter.Helpers
{
    public static class ExcelWriter
    {
        public static void WriteCardsToExcel(string path, IReadOnlyList<CardRecord> records)
        {
            using var wb = new XLWorkbook();
            var ws = wb.Worksheets.Add("Cartas");

            ws.Cell(1, 1).Value = "Cantidad";
            ws.Cell(1, 2).Value = "Nombre";
            ws.Cell(1, 3).Value = "Expansion";
            ws.Cell(1, 4).Value = "Codigo";
            ws.Cell(1, 5).Value = "Foil";
            ws.Row(1).Style.Font.Bold = true;
            ws.Row(1).Style.Fill.BackgroundColor = XLColor.FromHtml("#F0F0F0");

            int row = 2;
            foreach (var r in records)
            {
                ws.Cell(row, 1).Value = r.Cantidad;
                ws.Cell(row, 2).Value = r.Nombre;
                ws.Cell(row, 3).Value = r.Expansion;
                ws.Cell(row, 4).Value = r.Codigo;
                ws.Cell(row, 5).Value = r.Foil;
                row++;
            }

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
