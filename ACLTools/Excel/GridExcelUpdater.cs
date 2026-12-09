
using ExcelInterop = Microsoft.Office.Interop.Excel;

using System;
using System.Globalization;
using Microsoft.VisualBasic;
using System.Windows.Forms;

namespace ACLTools.Excel
{
    public static class GridExcelUpdater
    {
        private static ExcelInterop.Range GetCell(
            ExcelInterop.Worksheet ws,
            int row,
            object column)
        {
            return (ExcelInterop.Range)ws.Cells[row, column];
        }

        private static object GetCellValue(
            ExcelInterop.Worksheet ws,
            int row,
            object column)
        {
            return GetCell(ws, row, column).Value2;
        }

        private static void SetCellValue(
            ExcelInterop.Worksheet ws,
            int row,
            object column,
            object value)
        {
            GetCell(ws, row, column).Value2 = value;
        }

        private static int GetLastRow(
            ExcelInterop.Worksheet ws,
            object column)
        {
            ExcelInterop.Range lastCell =
                (ExcelInterop.Range)ws.Cells[ws.Rows.Count, column];

            ExcelInterop.Range lastUsed =
                lastCell.End[ExcelInterop.XlDirection.xlUp];

            return lastUsed.Row;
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

        public static void UpdateDiaFromGrid(
            ExcelInterop.Worksheet grdWs,
            ExcelInterop.Worksheet diaWs)
        {
            if (grdWs == null)
                throw new ArgumentNullException(nameof(grdWs));

            if (diaWs == null)
                throw new ArgumentNullException(nameof(diaWs));

            string selection = Interaction.InputBox(
                "On Which Bases do you want the Count of BORE PIT?\n\n" +
                "1 - Physically Present\n" +
                "2 - Pit/Structure",
                "BORE PIT Count Basis",
                "1");

            if (string.IsNullOrWhiteSpace(selection))
                return;

            string borePitColumn;

            switch (selection.Trim().ToUpperInvariant())
            {
                case "1":
                case "PHYSICALLY PRESENT":
                    borePitColumn = "C";
                    break;

                case "2":
                case "PIT/STRUCTURE":
                    borePitColumn = "F";
                    break;

                default:
                    MessageBox.Show(
                        "Invalid selection. Please enter 1 or 2.",
                        "DIA Excel",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);

                    return;
            }

            int lastGrdRow = GetLastRow(grdWs, "B") - 1;
            int lastDiaRow = GetLastRow(diaWs, "B");

            int updatedCount = 0;

            for (int r = 5; r <= lastGrdRow; r++)
            {
                string gridNumber =
                    Helpers.TextExtractor.GetGridNumberKey(
                        GetCellValue(grdWs, r, "B"));

                if (string.IsNullOrEmpty(gridNumber))
                    continue;

                for (int destRow = 4;
                     destRow <= lastDiaRow;
                     destRow += 24)
                {
                    string diaGridNumber =
                        Helpers.TextExtractor.GetGridNumberKey(
                            GetCellValue(diaWs, destRow, "B"));

                    if (gridNumber != diaGridNumber)
                        continue;

                    double pitCount =
                        ToDouble(GetCellValue(
                            grdWs, r, borePitColumn));

                    double boreCount =
                        ToDouble(GetCellValue(grdWs, r, "K"));

                    double tobyCount =
                        ToDouble(GetCellValue(grdWs, r, "D"));

                    double existingToby =
                        ToDouble(GetCellValue(grdWs, r, "L"));

                    double dapCount =
                        ToDouble(GetCellValue(grdWs, r, "E"));

                    double existingDap =
                        ToDouble(GetCellValue(grdWs, r, "M"));

                    // BORE PIT
                    SetCellValue(
                        diaWs,
                        destRow + 18,
                        "X",
                        pitCount - boreCount);

                    // TOBY BOX
                    SetCellValue(
                        diaWs,
                        destRow + 12,
                        "X",
                        tobyCount - existingToby);

                    // DAP
                    SetCellValue(
                        diaWs,
                        destRow + 17,
                        "X",
                        dapCount - existingDap);

                    // MARKER
                    SetCellValue(
                        diaWs,
                        destRow + 19,
                        "X",
                        GetCellValue(grdWs, r, "H"));

                    updatedCount++;

                    break;
                }
            }

            MessageBox.Show(
                "DIA Grid values updated successfully.\n\n" +
                "Updated grid sections: " + updatedCount,
                "DIA Excel",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
        }
    }
}
