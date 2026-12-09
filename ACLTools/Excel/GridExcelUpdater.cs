
using ExcelInterop = Microsoft.Office.Interop.Excel;
using System;
using Microsoft.VisualBasic;
using System.Windows.Forms;

namespace ACLTools.Excel
{
    public static class GridExcelUpdater
    {
        public static void UpdateDiaFromGrid(
            ExcelInterop.Worksheet grdWs,
            ExcelInterop.Worksheet diaWs)
        {
            string selection =
                Interaction.InputBox(
                    "On Which Bases do you want the Count of BORE PIT?\n\n" +
                    "1 - Physically Present\n" +
                    "2 - Pit/Structure",
                    "BORE PIT Count Basis");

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

            int lastGrdRow =
                grdWs.Cells[grdWs.Rows.Count, "B"]
                    .End[ExcelInterop.XlDirection.xlUp].Row - 1;

            int lastDiaRow =
                diaWs.Cells[diaWs.Rows.Count, "B"]
                    .End[ExcelInterop.XlDirection.xlUp].Row;

            int updatedCount = 0;

            for (int r = 5; r <= lastGrdRow; r++)
            {
                string gridNumber =
                    Helpers.TextExtractor.GetGridNumberKey(
                        grdWs.Cells[r, "B"].Value2);

                if (string.IsNullOrEmpty(gridNumber))
                    continue;

                for (int destRow = 4;
                     destRow <= lastDiaRow;
                     destRow += 24)
                {
                    string diaGridNumber =
                        Helpers.TextExtractor.GetGridNumberKey(
                            diaWs.Cells[destRow, "B"].Value2);

                    if (gridNumber != diaGridNumber)
                        continue;

                    double pitCount =
                        Convert.ToDouble(
                            grdWs.Cells[r, borePitColumn].Value2 ?? 0);

                    double boreCount =
                        Convert.ToDouble(
                            grdWs.Cells[r, "K"].Value2 ?? 0);

                    double tobyCount =
                        Convert.ToDouble(
                            grdWs.Cells[r, "D"].Value2 ?? 0);

                    double existingToby =
                        Convert.ToDouble(
                            grdWs.Cells[r, "L"].Value2 ?? 0);

                    double dapCount =
                        Convert.ToDouble(
                            grdWs.Cells[r, "E"].Value2 ?? 0);

                    double existingDap =
                        Convert.ToDouble(
                            grdWs.Cells[r, "M"].Value2 ?? 0);

                    // BORE PIT
                    diaWs.Cells[destRow + 18, "X"].Value2 =
                        pitCount - boreCount;

                    // TOBY BOX
                    diaWs.Cells[destRow + 12, "X"].Value2 =
                        tobyCount - existingToby;

                    // DAP
                    diaWs.Cells[destRow + 17, "X"].Value2 =
                        dapCount - existingDap;

                    // MARKER
                    diaWs.Cells[destRow + 19, "X"].Value2 =
                        grdWs.Cells[r, "H"].Value2;

                    updatedCount++;

                    break;
                }
            }
        }
    }
}
