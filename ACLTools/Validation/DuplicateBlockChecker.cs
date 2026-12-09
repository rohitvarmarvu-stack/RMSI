
using Autodesk.AutoCAD.DatabaseServices;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Windows.Forms;

namespace ACLTools.Validation
{
    public class BlockPoint
    {
        public double X { get; set; }
        public double Y { get; set; }
        public string ClassCode { get; set; }
        public string Handle { get; set; }
        public string BlockName { get; set; }
    }

    public static class DuplicateBlockChecker
    {
        private const double DuplicateDistance = 3.0;

        // Identify duplicate block type
        public static string GetDuplicateBlockType(BlockPoint p)
        {
            string blockName =
                (p?.BlockName ?? "").ToUpperInvariant();

            if (blockName.Contains("TOBY"))
                return "TOBY";

            if (blockName.Contains("DAP"))
                return "DAP";

            if (blockName.Contains("BORE PIT"))
                return "PIT";

            return "UNKNOWN";
        }

        // Collect relevant blocks from ModelSpace
        public static List<BlockPoint> CollectBlocks(Database db)
        {
            var points = new List<BlockPoint>();

            using (Transaction tr =
                db.TransactionManager.StartTransaction())
            {
                BlockTable bt =
                    (BlockTable)tr.GetObject(
                        db.BlockTableId,
                        OpenMode.ForRead);

                BlockTableRecord modelSpace =
                    (BlockTableRecord)tr.GetObject(
                        bt[BlockTableRecord.ModelSpace],
                        OpenMode.ForRead);

                foreach (ObjectId id in modelSpace)
                {
                    if (!id.IsValid || id.IsErased)
                        continue;

                    Entity ent =
                        tr.GetObject(
                            id,
                            OpenMode.ForRead,
                            false) as Entity;

                    if (!(ent is BlockReference br))
                        continue;

                    string blockName;

                    if (br.IsDynamicBlock)
                    {
                        BlockTableRecord dynamicRecord =
                            (BlockTableRecord)tr.GetObject(
                                br.DynamicBlockTableRecord,
                                OpenMode.ForRead);

                        blockName = dynamicRecord.Name;
                    }
                    else
                    {
                        BlockTableRecord blockRecord =
                            (BlockTableRecord)tr.GetObject(
                                br.BlockTableRecord,
                                OpenMode.ForRead);

                        blockName = blockRecord.Name;
                    }

                    // Use original definition name for dynamic blocks
                    if (br.IsDynamicBlock)
                    {
                        BlockTableRecord dynamicRecord =
                            (BlockTableRecord)tr.GetObject(
                                br.DynamicBlockTableRecord,
                                OpenMode.ForRead);

                        blockName = dynamicRecord.Name;
                    }

                    string upperName =
                        blockName.ToUpperInvariant();

                    if (!upperName.Contains("TOBY") &&
                        !upperName.Contains("DAP") &&
                        !upperName.Contains("PIT"))
                        continue;

                    points.Add(new BlockPoint
                    {
                        X = br.Position.X,
                        Y = br.Position.Y,
                        ClassCode = "",
                        Handle = br.Handle.ToString(),
                        BlockName = blockName
                    });
                }

                tr.Commit();
            }

            return points;
        }

        // Find duplicate pairs within the specified distance
        public static string FindDuplicateBlocks(
            IList<BlockPoint> points,
            double maxDist = DuplicateDistance)
        {
            if (points == null || points.Count < 2)
                return "Not enough blocks to check.";

            int duplicateCount = 0;

            StringBuilder report = new StringBuilder();

            for (int i = 0; i < points.Count - 1; i++)
            {
                BlockPoint p1 = points[i];

                string type1 = GetDuplicateBlockType(p1);

                if (type1 == "UNKNOWN")
                    continue;

                for (int j = i + 1; j < points.Count; j++)
                {
                    BlockPoint p2 = points[j];

                    string type2 = GetDuplicateBlockType(p2);

                    // Compare only blocks of the same type
                    if (type1 != type2)
                        continue;

                    double dx = p2.X - p1.X;
                    double dy = p2.Y - p1.Y;

                    double distanceSquared = dx * dx + dy * dy;

                    if (distanceSquared > maxDist * maxDist)
                        continue;

                    double distance = Math.Sqrt(distanceSquared);

                    duplicateCount++;

                    report.AppendLine();
                    report.AppendLine(
                        $"DUPLICATE #{duplicateCount}");

                    report.AppendLine($"TYPE: {type1}");

                    report.AppendLine(
                        $"DISTANCE: {Format(distance)} drawing units");

                    report.AppendLine(
                        $"BLOCK 1 NAME: {p1.BlockName}");

                    report.AppendLine(
                        $"BLOCK 1 HANDLE: {p1.Handle}");

                    report.AppendLine(
                        $"BLOCK 1 COORDINATE: " +
                        $"{Format(p1.X)}, {Format(p1.Y)}");

                    report.AppendLine(
                        $"BLOCK 2 NAME: {p2.BlockName}");

                    report.AppendLine(
                        $"BLOCK 2 HANDLE: {p2.Handle}");

                    report.AppendLine(
                        $"BLOCK 2 COORDINATE: " +
                        $"{Format(p2.X)}, {Format(p2.Y)}");

                    report.AppendLine(
                        $"NAVIGATE: _.ZOOM _C " +
                        $"{Format(p1.X)},{Format(p1.Y)} 20");

                    report.AppendLine(
                        new string('-', 35));
                }
            }

            if (duplicateCount == 0)
            {
                return
                    "DUPLICATE CHECK COMPLETED\n\n" +
                    $"Total blocks checked: {points.Count}\n" +
                    $"Comparison distance: {maxDist} drawing units\n" +
                    "Duplicate pairs found: 0";
            }

            return
                $"{duplicateCount} duplicate pairs found " +
                $"within {maxDist} drawing units.\n" +
                report.ToString();
        }

        // Run complete duplicate check
        public static bool Check(Database db)
        {
            try
            {
                List<BlockPoint> points = CollectBlocks(db);

                if (points.Count < 2)
                    return true;

                string result =
                    FindDuplicateBlocks(points, DuplicateDistance);

                if (result.Contains(
                    "DUPLICATE #",
                    StringComparison.OrdinalIgnoreCase))
                {
                    // Clipboard copy is optional
                    bool copied = false;

                    try
                    {
                        Clipboard.SetText(result);
                        copied = true;
                    }
                    catch
                    {
                        // Clipboard failure must not affect duplicate detection
                    }

                    string message = result +
                        "\n\nPlease correct the duplicate blocks.";

                    message += copied
                        ? "\n\nReport copied to clipboard."
                        : "\n\nClipboard copy failed. You can still review the report above.";

                    MessageBox.Show(
                        message,
                        "Duplicate Blocks Found",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);

                    return false;
                }

                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Duplicate check error:\n\n" + ex.Message,
                    "Duplicate Check",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);

                return false;
            }
        }

        private static string Format(double value)
        {
            return value.ToString(
                "0.000",
                CultureInfo.InvariantCulture);
        }
    }
}
