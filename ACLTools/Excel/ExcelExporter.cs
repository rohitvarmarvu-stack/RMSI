
using ACLTools.AutoCAD;
using ACLTools.Helpers;

using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Collections.Generic;
using System.Reflection;

using ExcelInterop = Microsoft.Office.Interop.Excel;

namespace ACLTools.Excel
{
    public static class ExcelExporter
    {
        // Creates MTEXT_OUTPUT and returns the OPEN workbook.
        // The caller is responsible for closing the workbook and Excel application.
        public static ExcelInterop.Workbook ExportMText(
            List<MTextRecord> records,
            string dwgPath)
        {
            if (records == null)
                throw new ArgumentNullException(nameof(records));

            if (string.IsNullOrWhiteSpace(dwgPath))
                throw new ArgumentException(
                    "DWG path is empty.", nameof(dwgPath));

            string folder = Path.GetDirectoryName(
                Assembly.GetExecutingAssembly().Location) ?? "";

            string template = Path.Combine(
                folder,
                "DIA EXCEL SAMPLE.xlsx");

            if (!File.Exists(template))
                throw new FileNotFoundException(
                    "DIA EXCEL SAMPLE.xlsx not found.",
                    template);

            // Save beside the selected DWG.
            string output = Path.Combine(
                Path.GetDirectoryName(dwgPath) ?? "",
                Path.GetFileNameWithoutExtension(dwgPath) +
                "_ACLTools.xlsx");

            try
            {
                File.Copy(template, output, true);
            }
            catch (IOException)
            {
                throw new IOException(
                    "Cannot create the Excel output file.\n\n" +
                    "Please close the existing ACLTools Excel report and try again.\n\n" +
                    output);
            }

            ExcelInterop.Application app = null;
            ExcelInterop.Workbook wb = null;
            ExcelInterop.Worksheet ws = null;

            ExcelInterop.Range header = null;
            ExcelInterop.Range all = null;
            ExcelInterop.Range columns = null;
            ExcelInterop.Range columnC = null;
            ExcelInterop.Range dataRange = null;
            ExcelInterop.Range numericRange = null;

            try
            {
                app = new ExcelInterop.Application
                {
                    Visible = false,
                    DisplayAlerts = false
                };

                wb = app.Workbooks.Open(output);

                // Get or create MTEXT_OUTPUT.
                try
                {
                    ws = (ExcelInterop.Worksheet)wb.Worksheets[
                        "MTEXT_OUTPUT"];
                }
                catch (COMException)
                {
                    ws = (ExcelInterop.Worksheet)wb.Worksheets.Add();
                    ws.Name = "MTEXT_OUTPUT";
                }

                // Clear existing worksheet data.
                ws.Cells.Clear();

                object[,] data = new object[
                    records.Count + 1, 18];

                string[] headers =
                {
                    "Layout", "Layer", "MTEXT Content",
                    "Length", "12W", "24W",
                    "1.25\" Conduit", "2W", "1W",
                    "12F", "48F", "96F", "144F",
                    "288F", "TYPE", "EX. PIT",
                    "EX. TOBY", "EX. DAP"
                };

                for (int c = 0; c < 18; c++)
                    data[0, c] = headers[c];

                int row = 1;

                foreach (var item in records)
                {
                    string txt = item.Text ?? "";

                    if (!RegexExportCheck(txt))
                        continue;

                    data[row, 0] = item.Layout;
                    data[row, 1] = item.Layer;
                    data[row, 2] = txt;

                    data[row, 3] =
                        TextExtractor.GetBracketLength(txt);

                    int count12 = TextExtractor.CountText(
                        txt, @"(?<!\d)12\s*-\s*WAY\b");

                    int count24 = TextExtractor.CountText(
                        txt, @"(?<!\d)24\s*-\s*WAY\b");

                    int count2 = TextExtractor.CountText(
                        txt, @"(?<!\d)2\s*-\s*WAY\b");

                    int count1 = TextExtractor.CountText(
                        txt, @"(?<!\d)1\s*-\s*WAY\b");

                    int count12F = TextExtractor.CountText(txt, "12F");
                    int count48F = TextExtractor.CountText(txt, "48F");
                    int count96F = TextExtractor.CountText(txt, "96F");
                    int count144F = TextExtractor.CountText(txt, "144F");
                    int count288F = TextExtractor.CountText(txt, "288F");

                    data[row, 4] = count12 == 0 ? "" : count12;
                    data[row, 5] = count24 == 0 ? "" : count24;

                    int conduit = TextExtractor.GetCountBeforeSize(
                        txt, "1.25");

                    data[row, 6] = conduit == 0 ? "" : conduit;
                    data[row, 7] = count2 == 0 ? "" : count2;
                    data[row, 8] = count1 == 0 ? "" : count1;
                    data[row, 9] = count12F == 0 ? "" : count12F;
                    data[row, 10] = count48F == 0 ? "" : count48F;
                    data[row, 11] = count96F == 0 ? "" : count96F;
                    data[row, 12] = count144F == 0 ? "" : count144F;
                    data[row, 13] = count288F == 0 ? "" : count288F;

                    data[row, 14] = GetWorkType(txt);

                    if (txt.Contains(
                            "EX. 4'X4'",
                            StringComparison.OrdinalIgnoreCase) ||
                        txt.Contains(
                            "EXISTING 4'X4'",
                            StringComparison.OrdinalIgnoreCase))
                    {
                        data[row, 15] = "1";
                    }

                    if (txt.Contains(
                            "EX. TOBY",
                            StringComparison.OrdinalIgnoreCase) ||
                        txt.Contains(
                            "EXISTING TOBY",
                            StringComparison.OrdinalIgnoreCase))
                    {
                        data[row, 16] = "1";
                    }

                    if (Regex.IsMatch(
                            txt,
                            @"EX\. 4'X4'.*DAP|EXISTING 4'X4'.*DAP",
                            RegexOptions.IgnoreCase) ||
                        txt.Contains(
                            "EX. DAP",
                            StringComparison.OrdinalIgnoreCase) ||
                        txt.Contains(
                            "EXISTING DAP",
                            StringComparison.OrdinalIgnoreCase))
                    {
                        data[row, 17] = "1";
                    }

                    row++;
                }

                // Write only rows actually exported.
                object[,] finalData = new object[row, 18];

                for (int r = 0; r < row; r++)
                {
                    for (int c = 0; c < 18; c++)
                        finalData[r, c] = data[r, c];
                }

                dataRange = (ExcelInterop.Range)ws.Range[
                    "A1:R" + row];

                dataRange.Value2 = finalData;

                header = (ExcelInterop.Range)ws.Range["A1:R1"];

                header.Font.Bold = true;
                header.Font.Color = 16777215;
                header.Interior.Color = 7949855;

                header.HorizontalAlignment =
                    ExcelInterop.XlHAlign.xlHAlignCenter;

                // Explicitly cast Columns to Range.
                columns = (ExcelInterop.Range)ws.Columns["A:R"];
                columns.AutoFit();

                columnC = (ExcelInterop.Range)ws.Columns["C"];
                columnC.ColumnWidth = 65;

                numericRange = (ExcelInterop.Range)ws.Range["D:R"];

                numericRange.HorizontalAlignment =
                    ExcelInterop.XlHAlign.xlHAlignCenter;

                all = (ExcelInterop.Range)ws.Range[
                    "A1:R" + row];

                all.Borders.LineStyle =
                    ExcelInterop.XlLineStyle.xlContinuous;

                header.AutoFilter();

                wb.Save();

                // Release temporary Range objects.
                ReleaseComObject(numericRange);
                numericRange = null;

                ReleaseComObject(columnC);
                columnC = null;

                ReleaseComObject(columns);
                columns = null;

                ReleaseComObject(dataRange);
                dataRange = null;

                ReleaseComObject(all);
                all = null;

                ReleaseComObject(header);
                header = null;

                // Release worksheet reference only.
                ReleaseComObject(ws);
                ws = null;

                // Workbook remains open and is returned to caller.
                return wb;
            }
            catch
            {
                ReleaseComObject(numericRange);
                ReleaseComObject(columnC);
                ReleaseComObject(columns);
                ReleaseComObject(dataRange);
                ReleaseComObject(all);
                ReleaseComObject(header);
                ReleaseComObject(ws);

                if (wb != null)
                {
                    try { wb.Close(false); }
                    catch { }

                    ReleaseComObject(wb);
                    wb = null;
                }

                if (app != null)
                {
                    try { app.Quit(); }
                    catch { }

                    ReleaseComObject(app);
                    app = null;
                }

                throw;
            }
        }

        private static void ReleaseComObject(object obj)
        {
            if (obj != null && Marshal.IsComObject(obj))
            {
                try
                {
                    Marshal.ReleaseComObject(obj);
                }
                catch
                {
                    // Ignore COM cleanup errors.
                }
            }
        }

        private static bool RegexExportCheck(string txt)
        {
            return Regex.IsMatch(
                    txt ?? "",
                    @"\([^)]*'[^)]*\)") ||
                (txt.Contains(
                        "STA.",
                        StringComparison.OrdinalIgnoreCase) &&
                    (txt.Contains(
                        "EX.",
                        StringComparison.OrdinalIgnoreCase) ||
                     txt.Contains(
                        "EXISTING",
                        StringComparison.OrdinalIgnoreCase)));
        }

        private static string GetWorkType(string txt)
        {
            if (txt.Contains("ROUTE COVERED",
                StringComparison.OrdinalIgnoreCase))
                return "ROUTE COVERED";

            if (txt.Contains("ROUTE PLACED",
                StringComparison.OrdinalIgnoreCase))
                return "ROUTE PLACED";

            if (txt.Contains("EX.",
                StringComparison.OrdinalIgnoreCase))
                return "EX.";

            if (txt.Contains("EXISTING",
                StringComparison.OrdinalIgnoreCase))
                return "EXISTING";

            if (txt.Contains("COVERED",
                StringComparison.OrdinalIgnoreCase))
                return "ROUTE COVERED";

            if (txt.Contains("HAND",
                StringComparison.OrdinalIgnoreCase))
                return "HAND DIG";

            if (txt.Contains("BORE",
                StringComparison.OrdinalIgnoreCase))
                return "BORE";

            if (txt.Contains("STINGRAY",
                StringComparison.OrdinalIgnoreCase))
                return "STINGRAY";

            if (txt.Contains("LOOSE",
                StringComparison.OrdinalIgnoreCase))
                return "LOOSE TUBE";

            return "";
        }
    }
}
