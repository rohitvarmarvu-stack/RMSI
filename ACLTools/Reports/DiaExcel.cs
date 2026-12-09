
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using Microsoft.VisualBasic;
using ExcelInterop = Microsoft.Office.Interop.Excel;

namespace ACLTools.Reports
{
    public static class DiaExcel
    {
        private const string TemplateFileName = "DIA EXCEL SAMPLE.xlsx";
        private const string TemplateSheetName = "Dia Excel Sample";
        private const string MTextSheetName = "MTEXT_OUTPUT";
        private const string GridSheetName = "Grid Quantity Report";
        private const string DiaSheetName = "Dia Excel";

        // Main entry point.
        // sourceWorkbook must contain MTEXT_OUTPUT and Grid Quantity Report.
        public static void Create(ExcelInterop.Workbook sourceWorkbook, string dwgPath)
        {
            if (sourceWorkbook == null)
                throw new ArgumentNullException(nameof(sourceWorkbook));

            if (string.IsNullOrWhiteSpace(dwgPath))
                throw new ArgumentException(
                    "DWG path is empty.", nameof(dwgPath));

            ExcelInterop.Application excelApp = sourceWorkbook.Application;

            ExcelInterop.Workbook templateWb = null;
            ExcelInterop.Workbook diaWb = null;

            try
            {
                string dllFolder = AppContext.BaseDirectory;

                string templatePath = Path.Combine(
                    dllFolder ?? "",
                    TemplateFileName);

                if (!File.Exists(templatePath))
                    throw new FileNotFoundException(
                        "DIA Excel template was not found.",
                        templatePath);

                if (!File.Exists(dwgPath))
                    throw new FileNotFoundException(
                        "Selected DWG file was not found.",
                        dwgPath);

                ExcelInterop.Worksheet sourceMText =
                    (ExcelInterop.Worksheet)sourceWorkbook.Worksheets[MTextSheetName];

                ExcelInterop.Worksheet sourceGrid =
                    (ExcelInterop.Worksheet)sourceWorkbook.Worksheets[GridSheetName];

                // Ask whether existing bore lengths should be included.
                bool includeExisting = AskIncludeExisting();

                // Open the template.
                templateWb = excelApp.Workbooks.Open(
                    templatePath,
                    ReadOnly: true);

                ExcelInterop.Worksheet templateSheet =
                    (ExcelInterop.Worksheet)templateWb.Worksheets[TemplateSheetName];

                // Copy the template sheet into a new workbook.
                templateSheet.Copy(Type.Missing, Type.Missing);

                diaWb = excelApp.ActiveWorkbook;

                ExcelInterop.Worksheet diaWs =
                    (ExcelInterop.Worksheet)diaWb.Worksheets[1];

                diaWs.Name = DiaSheetName;

                // Copy the original data sheets.
                sourceMText.Copy(
                    Type.Missing,
                    diaWb.Sheets[diaWb.Sheets.Count]);

                sourceGrid.Copy(
                    Type.Missing,
                    diaWb.Sheets[diaWb.Sheets.Count]);

                ExcelInterop.Worksheet copiedMText =
                    (ExcelInterop.Worksheet)diaWb.Worksheets[MTextSheetName];

                ExcelInterop.Worksheet copiedGrid =
                    (ExcelInterop.Worksheet)diaWb.Worksheets[GridSheetName];

                // Populate the DIA template.
                PopulateDiaSheet(
                    copiedMText,
                    diaWs,
                    includeExisting);

                // Remove unused grid rows and sort the grid report.
                CleanAndSortGridSheet(copiedGrid);

                // Update DIA values from the Grid Quantity Report.
                UpdateDiaFromGrid(copiedGrid, diaWs);

                // Apply the fixed location sweep multiplier.
                ApplySweepLength(diaWs);

                // Save beside the selected DWG.
                string outputPath = GetOutputPath(dwgPath);

                if (File.Exists(outputPath))
                {
                    DialogResultChoice overwrite =
                        AskOverwrite(outputPath);

                    if (overwrite != DialogResultChoice.Yes)
                    {
                        diaWb.Close(false);
                        diaWb = null;
                        return;
                    }

                }

                diaWb.SaveAs(
                    outputPath,
                    ExcelInterop.XlFileFormat.xlOpenXMLWorkbook);

                diaWb.Close(true);
                diaWb = null;

                System.Windows.Forms.MessageBox.Show(
                    "DIA Excel file created successfully:\n\n" +
                    outputPath,
                    "ACL Tools",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Information);
            }
            catch
            {
                if (diaWb != null)
                {
                    try { diaWb.Close(false); }
                    catch { }
                }

                throw;
            }
            finally
            {
                if (templateWb != null)
                {
                    try { templateWb.Close(false); }
                    catch { }
                }
            }
        }

        private static bool AskIncludeExisting()
        {
            var result = System.Windows.Forms.MessageBox.Show(
                "Do you want to calculate the Existing Bore Length?",
                "DIA Excel",
                System.Windows.Forms.MessageBoxButtons.YesNo,
                System.Windows.Forms.MessageBoxIcon.Question);

            return result == System.Windows.Forms.DialogResult.Yes;
        }

        private enum DialogResultChoice
        {
            No,
            Yes
        }

        private static DialogResultChoice AskOverwrite(string path)
        {
            var result = System.Windows.Forms.MessageBox.Show(
                "The following file already exists:\n\n" +
                path +
                "\n\nDo you want to overwrite it?",
                "DIA Excel",
                System.Windows.Forms.MessageBoxButtons.YesNo,
                System.Windows.Forms.MessageBoxIcon.Question);

            return result == System.Windows.Forms.DialogResult.Yes
                ? DialogResultChoice.Yes
                : DialogResultChoice.No;
        }

        private static void PopulateDiaSheet(
            ExcelInterop.Worksheet sourceWs,
            ExcelInterop.Worksheet diaWs,
            bool includeExisting)
        {
            int lastRow = GetLastRow(sourceWs, 1);

            if (lastRow < 2)
                throw new InvalidOperationException(
                    "MTEXT_OUTPUT contains no records.");

            // Group records by layout/print name in column A.
            var groups = new SortedDictionary<string, List<int>>(
                StringComparer.OrdinalIgnoreCase);

            for (int r = 2; r <= lastRow; r++)
            {
                string groupKey = GetCellText(sourceWs, r, 1);
                string type = GetCellText(sourceWs, r, 15)
                    .Trim()
                    .ToUpperInvariant();

                if (string.IsNullOrWhiteSpace(groupKey))
                    continue;

                if (!ShouldIncludeType(type, includeExisting))
                    continue;

                if (!groups.ContainsKey(groupKey))
                    groups[groupKey] = new List<int>();

                groups[groupKey].Add(r);
            }

            if (groups.Count == 0)
                throw new InvalidOperationException(
                    "No eligible BORE, HAND DIG, or route records were found.");

            int headerRow = 4;

            foreach (var group in groups)
            {
                List<int> rows = group.Value;

                // Each section uses 24 rows:
                // 1 header row + 1 blank row + maximum 22 records.
                for (int start = 0; start < rows.Count; start += 22)
                {
                    int currentHeader = headerRow;
                    int outputRow = currentHeader + 2;

                    diaWs.Cells[currentHeader, 2].Value2 = group.Key;

                    int end = Math.Min(start + 22, rows.Count);

                    for (int i = start; i < end; i++)
                    {
                        int sourceRow = rows[i];

                        // MTEXT_OUTPUT -> DIA template mappings.
                        diaWs.Cells[outputRow, 2].Value2 =
                            sourceWs.Cells[sourceRow, 4].Value2; // D -> B

                        diaWs.Cells[outputRow, 3].Value2 =
                            sourceWs.Cells[sourceRow, 5].Value2; // E -> C

                        diaWs.Cells[outputRow, 6].Value2 =
                            sourceWs.Cells[sourceRow, 6].Value2; // F -> F

                        diaWs.Cells[outputRow, 9].Value2 =
                            sourceWs.Cells[sourceRow, 7].Value2; // G -> I

                        diaWs.Cells[outputRow, 12].Value2 =
                            sourceWs.Cells[sourceRow, 8].Value2; // H -> L

                        diaWs.Cells[outputRow, 15].Value2 =
                            sourceWs.Cells[sourceRow, 9].Value2; // I -> O

                        // Preserve the type in column A for these categories.
                        if (TypeForOutput(sourceWs, sourceRow))
                        {
                            diaWs.Cells[outputRow, 1].Value2 =
                                sourceWs.Cells[sourceRow, 15].Value2;
                        }

                        outputRow++;
                    }

                    headerRow += 24;
                }
            }
        }

        
        private static bool ShouldIncludeType(
            string type,
            bool includeExisting)
        {
            // Always include these.
            if (type == "BORE" || type == "HAND DIG")
                return true;

            // Include route records only when user selects YES.
            if (includeExisting &&
                (type == "ROUTE COVERED" ||
                type == "ROUTE PLACED"))
                return true;

            // EX. and EXISTING are not written as separate DIA records.
            return false;
        }


        private static bool TypeForOutput(
            ExcelInterop.Worksheet ws,
            int row)
        {
            string type = GetCellText(ws, row, 15)
                .Trim()
                .ToUpperInvariant();

            return type == "HAND DIG" ||
                   type == "ROUTE COVERED" ||
                   type == "ROUTE PLACED";
        }

        private static void CleanAndSortGridSheet(
            ExcelInterop.Worksheet gridWs)
        {
            int lastRow = GetLastRow(gridWs, 2);

            // Delete rows where C:F, H and K:M are all zero/empty.
            for (int r = lastRow; r >= 5; r--)
            {
                string label = GetCellText(gridWs, r, 2);

                // Never delete the TOTAL row.
                if (label.Equals("TOTAL",
                    StringComparison.OrdinalIgnoreCase))
                    continue;

                bool empty = true;

                // Check C:F.
                for (int c = 3; c <= 6; c++)
                {
                    if (ToDouble(gridWs.Cells[r, c].Value2) != 0)
                    {
                        empty = false;
                        break;
                    }
                }

                // Check H.
                if (empty && ToDouble(gridWs.Cells[r, 8].Value2) != 0)
                    empty = false;

                // Check K:M (existing quantities).
                if (empty)
                {
                    for (int c = 11; c <= 13; c++)
                    {
                        if (ToDouble(gridWs.Cells[r, c].Value2) != 0)
                        {
                            empty = false;
                            break;
                        }
                    }
                }

                if (empty)
                    ((ExcelInterop.Range)gridWs.Rows[r]).Delete();
            }
            lastRow = GetLastRow(gridWs, 2);

            // Locate TOTAL row so it is excluded from sorting.
            int totalRow = 0;

            for (int r = 5; r <= lastRow; r++)
            {
                string value = GetCellText(gridWs, r, 2);

                if (value.Equals("TOTAL", StringComparison.OrdinalIgnoreCase))
                {
                    totalRow = r;
                    break;
                }
            }

            int sortLastRow = totalRow > 0
                ? totalRow - 1
                : lastRow;

            if (sortLastRow >= 5)
            {
                ExcelInterop.Range sortRange =
                    gridWs.Range["A4:M" + sortLastRow];

                sortRange.Sort(
                    gridWs.Range["B5"],
                    ExcelInterop.XlSortOrder.xlAscending,
                    Type.Missing,
                    Type.Missing,
                    Type.Missing,
                    Type.Missing,
                    Type.Missing,
                    ExcelInterop.XlYesNoGuess.xlYes,
                    Type.Missing,
                    Type.Missing,
                    ExcelInterop.XlSortOrientation.xlSortRows,
                    ExcelInterop.XlSortMethod.xlPinYin,
                    ExcelInterop.XlSortDataOption.xlSortNormal,
                    ExcelInterop.XlSortDataOption.xlSortNormal,
                    ExcelInterop.XlSortDataOption.xlSortNormal);
            }
        }

        private static void UpdateDiaFromGrid(
            ExcelInterop.Worksheet gridWs,
            ExcelInterop.Worksheet diaWs)
        {
            string answer = Interaction.InputBox(
                "Select the BORE PIT count basis:\n\n" +
                "1 = Physically Present (Column C)\n" +
                "2 = PIT/STRUCTURE (Column F)",
                "BORE PIT Count",
                "1");

            if (string.IsNullOrWhiteSpace(answer))
                throw new OperationCanceledException(
                    "BORE PIT count selection was cancelled.");

            int borePitColumn;

            if (answer.Trim() == "1" ||
                answer.Trim().Equals(
                    "PHYSICALLY PRESENT",
                    StringComparison.OrdinalIgnoreCase))
            {
                borePitColumn = 3;
            }
            else if (answer.Trim() == "2" ||
                     answer.Trim().Equals(
                         "PIT/STRUCTURE",
                         StringComparison.OrdinalIgnoreCase))
            {
                borePitColumn = 6;
            }
            else
            {
                throw new InvalidOperationException(
                    "Invalid BORE PIT count selection.");
            }

            int lastGridRow = GetLastRow(gridWs, 2);
            int lastDiaRow = GetLastRow(diaWs, 2);

            // DIA section headers are at rows 4, 28, 52, 76, ...
            for (int headerRow = 4;
                 headerRow <= lastDiaRow;
                 headerRow += 24)
            {
                string diaKey = NormalizeKey(
                    GetCellText(diaWs, headerRow, 2));

                if (string.IsNullOrEmpty(diaKey))
                    continue;

                for (int gridRow = 5;
                     gridRow <= lastGridRow;
                     gridRow++)
                {
                    string gridKey = NormalizeKey(
                        GetCellText(gridWs, gridRow, 2));

                    if (gridKey != diaKey)
                        continue;

                    // X = selected bore pit count minus existing PIT.
                    diaWs.Cells[headerRow + 18, 24].Value2 =
                        ToDouble(gridWs.Cells[gridRow, borePitColumn].Value2) -
                        ToDouble(gridWs.Cells[gridRow, 11].Value2);

                    // X = TOBY count minus existing TOBY.
                    diaWs.Cells[headerRow + 12, 24].Value2 =
                        ToDouble(gridWs.Cells[gridRow, 4].Value2) -
                        ToDouble(gridWs.Cells[gridRow, 12].Value2);

                    // X = DAP count minus existing DAP.
                    diaWs.Cells[headerRow + 17, 24].Value2 =
                        ToDouble(gridWs.Cells[gridRow, 5].Value2) -
                        ToDouble(gridWs.Cells[gridRow, 13].Value2);

                    // X = MarkerBall count.
                    diaWs.Cells[headerRow + 19, 24].Value2 =
                        ToDouble(gridWs.Cells[gridRow, 8].Value2);

                    break;
                }
            }
        }

        private static void ApplySweepLength(
            ExcelInterop.Worksheet diaWs)
        {
            string location = Interaction.InputBox(
                "Select the project location:\n\n" +
                "1 = Sarasota City (3)\n" +
                "2 = Sarasota County (4)\n" +
                "3 = Dade (0)\n" +
                "4 = Palm Beach (3)",
                "Sweep Length Location",
                "1");

            if (string.IsNullOrWhiteSpace(location))
                throw new OperationCanceledException(
                    "Sweep Length location selection was cancelled.");

            double multiplier;

            switch (location.Trim())
            {
                case "1":
                    multiplier = 3;
                    break;

                case "2":
                    multiplier = 4;
                    break;

                case "3":
                    multiplier = 0;
                    break;

                case "4":
                    multiplier = 3;
                    break;

                default:
                    throw new InvalidOperationException(
                        "Invalid location selection.");
            }

            // V16 -> T6, V40 -> T30, V64 -> T54, ...
            // Continue in steps of 24, stopping before row 250.
            for (int sourceRow = 16;
                 sourceRow <= 250;
                 sourceRow += 24)
            {
                int destinationRow = sourceRow - 10;

                double sourceValue =
                    ToDouble(diaWs.Cells[sourceRow, 22].Value2);

                diaWs.Cells[destinationRow, 20].Value2 =
                    sourceValue * multiplier;
            }
        }

        private static string GetOutputPath(string dwgPath)
        {
            string folder = Path.GetDirectoryName(dwgPath) ?? "";
            string fileName = Path.GetFileNameWithoutExtension(dwgPath);

            string[] parts = fileName.Split('_');

            string outputName;

            if (parts.Length >= 4)
                outputName = parts[2] + " Dia ExcelInterop.xlsx";
            else
                outputName = "Dia ExcelInterop.xlsx";

            return Path.Combine(folder, outputName);
        }

        private static int GetLastRow(
            ExcelInterop.Worksheet ws,
            int column)
        {
            return ws.Cells[
                ws.Rows.Count,
                column].End[ExcelInterop.XlDirection.xlUp].Row;
        }

        private static string GetCellText(
            ExcelInterop.Worksheet ws,
            int row,
            int column)
        {
            object value = ws.Cells[row, column].Value2;

            return value == null
                ? ""
                : Convert.ToString(
                    value,
                    CultureInfo.InvariantCulture)?.Trim() ?? "";
        }

        private static double ToDouble(object value)
        {
            if (value == null)
                return 0;

            if (double.TryParse(
                Convert.ToString(value, CultureInfo.InvariantCulture),
                NumberStyles.Any,
                CultureInfo.InvariantCulture,
                out double result))
            {
                return result;
            }

            return 0;
        }

        private static string NormalizeKey(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
                return "";

            string digits = new string(
                value.Where(char.IsDigit).ToArray());

            if (digits.Length == 0)
                return "";

            // Match the last-two-digit rule used by GridQuantityReport.
            string lastTwo = digits.Length > 2
                ? digits.Substring(digits.Length - 2)
                : digits;

            if (long.TryParse(
                lastTwo,
                NumberStyles.Integer,
                CultureInfo.InvariantCulture,
                out long number))
            {
                return number.ToString(CultureInfo.InvariantCulture);
            }

            return lastTwo;
        }
    }
}
