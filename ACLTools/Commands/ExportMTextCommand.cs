
using Autodesk.AutoCAD.Runtime;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;

using ACLTools.AutoCAD;
using ACLTools.Validation;
using ACLTools.Excel;
using ACLTools.Reports;

using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;

using ExcelInterop = Microsoft.Office.Interop.Excel;

namespace ACLTools.Commands
{
    public class ExportMTextCommand
    {
        [CommandMethod("ACL_EXPORT_MTEXT")]
        public void ExportAllMText()
        {
            ExcelInterop.Workbook workbook = null;
            ExcelInterop.Application excelApp = null;
            Editor ed = null;

            try
            {
                // STEP 1: Get active AutoCAD document
                Document activeDoc =
                    Autodesk.AutoCAD.ApplicationServices.Application.DocumentManager.MdiActiveDocument;

                if (activeDoc == null)
                {
                    MessageBox.Show(
                        "No active AutoCAD drawing found.",
                        "ACLTools",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);

                    return;
                }

                ed = activeDoc.Editor;

                // STEP 2: Check tool expiry
                if (!CheckToolExpiry.IsValid())
                    return;

                // STEP 3: Select DWG file
                string dwgPath = "";

                using (OpenFileDialog dialog = new OpenFileDialog())
                {
                    dialog.Title = "Select AutoCAD Drawing";
                    dialog.Filter = "AutoCAD Drawing (*.dwg)|*.dwg";
                    dialog.Multiselect = false;

                    if (dialog.ShowDialog() != DialogResult.OK)
                        return;

                    dwgPath = dialog.FileName;
                }

                ed.WriteMessage("\nOpening drawing: " + dwgPath);

                // STEP 4: Read DWG using a separate database
                using (Database db = new Database(false, true))
                {
                    db.ReadDwgFile(
                        dwgPath,
                        FileOpenMode.OpenForReadAndReadShare,
                        true,
                        "");

                    // STEP 5: Duplicate block validation
                    if (!DuplicateBlockChecker.Check(db))
                    {
                        ed.WriteMessage(
                            "\nExport stopped: Duplicate blocks found.");

                        return;
                    }

                    // STEP 6: Read all MTEXT
                    var records = DrawingReader.ReadAllMText(db);

                    ed.WriteMessage(
                        "\nMTEXT found: " + records.Count);

                    // STEP 7: Validate MTEXT
                    var errors = MTextValidator.Validate(records);

                    if (errors.Count > 0)
                    {
                        string errorMessage =
                            "WARNING! Incorrect MTEXT Format Found.\n\n" +
                            "Please add the apostrophe (') after " +
                            "the measurement.\n\n" +
                            string.Join(
                                "\n-----------------------------\n",
                                errors) +
                            "\n\nDo you want to PROCEED anyway?";

                        DialogResult result = MessageBox.Show(
                            errorMessage,
                            "MTEXT Format Validation",
                            MessageBoxButtons.YesNo,
                            MessageBoxIcon.Warning);

                        if (result == DialogResult.No)
                        {
                            ed.WriteMessage(
                                "\nExport cancelled by user.");

                            return;
                        }
                    }

                    // STEP 8: Export MTEXT to Excel
                    workbook = ExcelExporter.ExportMText(
                        records,
                        dwgPath);

                    if (workbook == null)
                        throw new System.Exception(
                            "Excel workbook could not be created.");

                    excelApp = workbook.Application;

                    ed.WriteMessage(
                        "\nMTEXT export completed.");

                    // STEP 9: Create Grid Quantity Report
                    GridQuantityReport.Create(
                        db,
                        workbook,
                        dwgPath);

                    workbook.Save();

                    ed.WriteMessage(
                        "\nGrid Quantity Report completed.");

                    // STEP 10: Create DIA Excel
                    DiaExcel.Create(
                        workbook,
                        dwgPath);

                    ed.WriteMessage(
                        "\nDIA Excel process completed.");
                }

                ed.WriteMessage(
                    "\nACLTools processing completed successfully.");
            }
            catch (System.Exception ex)
            {
                MessageBox.Show(
                    "Export Error:\n\n" + ex.Message,
                    "ACLTools",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);

                if (ed != null)
                {
                    ed.WriteMessage(
                        "\nACLTools Error: " + ex.Message);
                }
            }
            finally
            {
                // STEP 11: Close source workbook
                try
                {
                    if (workbook != null)
                        workbook.Close(false);
                }
                catch { }

                // STEP 12: Quit Excel
                try
                {
                    if (excelApp != null)
                        excelApp.Quit();
                }
                catch { }

                // STEP 13: Release COM objects
                try
                {
                    if (workbook != null)
                        Marshal.FinalReleaseComObject(workbook);
                }
                catch { }

                try
                {
                    if (excelApp != null)
                        Marshal.FinalReleaseComObject(excelApp);
                }
                catch { }

                workbook = null;
                excelApp = null;

                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }
    }
}
