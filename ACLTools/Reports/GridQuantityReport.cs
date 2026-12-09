
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.Geometry;
using Autodesk.AutoCAD.ApplicationServices;
using ExcelInterop = Microsoft.Office.Interop.Excel;
using System.Text.RegularExpressions;

namespace ACLTools.Reports
{
    internal static class GridQuantityReport
    {
        private const string ReportSheetName = "Grid Quantity Report";
        private const double ClusterDistance = 3.2;
        private const double BoundaryTolerance = 0.000001;

        private sealed class GridInfo
        {
            public ObjectId EntityId { get; set; }
            public string Handle { get; set; } = "";
            public string GridNumber { get; set; } = "";
            public double TextHeight { get; set; } = -1;

            public double MinX { get; set; }
            public double MinY { get; set; }
            public double MaxX { get; set; }
            public double MaxY { get; set; }

            public int BorePit { get; set; }
            public int TobyBox { get; set; }
            public int Dap { get; set; }
            public int PointCount { get; set; }
            public int Markerball { get; set; }

            public List<BlockPoint> BlockPoints { get; } = new();
            public List<Point2d> Vertices { get; } = new();
        }

        private sealed class BlockPoint
        {
            public double X { get; set; }
            public double Y { get; set; }
            public string ClassCode { get; set; } = "";
        }

        private sealed class GridVertexData
        {
            public List<Point2d> Vertices { get; } = new();
            public double MinX { get; set; }
            public double MinY { get; set; }
            public double MaxX { get; set; }
            public double MaxY { get; set; }
        }

        public static void Create(
            Database db,
            ExcelInterop.Workbook workbook,
            string dwgPath)
        {
            if (db == null)
                throw new ArgumentNullException(nameof(db));

            if (workbook == null)
                throw new ArgumentNullException(nameof(workbook));

            if (string.IsNullOrWhiteSpace(dwgPath))
                throw new ArgumentException("DWG path is empty.", nameof(dwgPath));

            ExcelInterop.Worksheet ws = GetOrCreateReportSheet(
                workbook,
                ReportSheetName);

            PrepareReportSheet(ws, dwgPath);

            List<GridInfo> grids = ReadGridInformation(db);

            if (grids.Count == 0)
            {
                System.Windows.Forms.MessageBox.Show(
                    "No closed polylines were found on layers 'Grid' or 'Defpoints' in Model Space.",
                    "Grid Quantity Report",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Warning);

                return;
            }

            ReadGridLabels(db, grids);
            ReadGridBlocks(db, grids);
            CalculateGridCounts(grids);

            int totalBore = 0;
            int totalToby = 0;
            int totalDap = 0;

            int rowOut = 5;

            foreach (GridInfo grid in grids)
            {
                ws.Cells[rowOut, 1].Value2 = rowOut - 4;

                ws.Cells[rowOut, 2].Value2 =
                    string.IsNullOrWhiteSpace(grid.GridNumber)
                        ? "(NO TEXT FOUND)"
                        : grid.GridNumber;

                ws.Cells[rowOut, 3].Value2 = grid.BorePit;
                ws.Cells[rowOut, 4].Value2 = grid.TobyBox;
                ws.Cells[rowOut, 5].Value2 = grid.Dap;
                ws.Cells[rowOut, 6].Value2 = grid.PointCount;

                ExcelInterop.Range handleCell = (ExcelInterop.Range)ws.Cells[rowOut, 7];
                handleCell.NumberFormat = "@";
                handleCell.Value2 = grid.Handle;

                ws.Cells[rowOut, 8].Value2 = grid.Markerball;

                totalBore += grid.BorePit;
                totalToby += grid.TobyBox;
                totalDap += grid.Dap;

                rowOut++;
            }

            // Totals row
            ws.Cells[rowOut, 2].Value2 = "TOTAL";
            ws.Cells[rowOut, 3].Value2 = totalBore;
            ws.Cells[rowOut, 4].Value2 = totalToby;
            ws.Cells[rowOut, 5].Value2 = totalDap;

            ws.Cells[rowOut, 6].Formula =
                $"=SUM(F5:F{rowOut - 1})";

            ws.Cells[rowOut, 8].Formula =
                $"=SUM(H5:H{rowOut - 1})";

            UpdateExistingCounts(workbook, ws);
            FormatReportSheet(ws, rowOut);
        }

        private static List<GridInfo> ReadGridInformation(Database db)
        {
            var grids = new List<GridInfo>();

            using (Transaction tr =
                   db.TransactionManager.StartTransaction())
            {
                var bt = (BlockTable)tr.GetObject(
                    db.BlockTableId,
                    OpenMode.ForRead);

                var modelSpace = (BlockTableRecord)tr.GetObject(
                    bt[BlockTableRecord.ModelSpace],
                    OpenMode.ForRead);

                foreach (ObjectId id in modelSpace)
                {
                    if (tr.GetObject(id, OpenMode.ForRead) is not Entity ent)
                        continue;

                    string layer = ent.Layer?.Trim() ?? "";

                    if (!layer.Equals("Grid",
                            StringComparison.OrdinalIgnoreCase) &&
                        !layer.Equals("Defpoints",
                            StringComparison.OrdinalIgnoreCase))
                        continue;

                    if (!TryGetPolylineVertices(ent, tr, out GridVertexData data))
                        continue;

                    if (data.Vertices.Count < 3)
                        continue;

                    if (!IsClosedPolyline(ent))
                        continue;

                    var grid = new GridInfo
                    {
                        EntityId = id,
                        Handle = ent.Handle.ToString(),
                        MinX = data.MinX,
                        MinY = data.MinY,
                        MaxX = data.MaxX,
                        MaxY = data.MaxY
                    };

                    grid.Vertices.AddRange(data.Vertices);
                    grids.Add(grid);
                }

                tr.Commit();
            }

            return grids;
        }

        private static bool IsClosedPolyline(Entity ent)
        {
            return ent switch
            {
                Polyline p => p.Closed,
                Polyline2d p => p.Closed,
                Polyline3d p => p.Closed,
                _ => false
            };
        }

        
        private static bool TryGetPolylineVertices(
            Entity ent,
            Transaction tr,
            out GridVertexData data)
        {
            data = new GridVertexData();

            try
            {
                switch (ent)
                {
                    case Polyline pl:
                        for (int i = 0; i < pl.NumberOfVertices; i++)
                        {
                            Point3d pt = pl.GetPoint3dAt(i);

                            data.Vertices.Add(
                                new Point2d(pt.X, pt.Y));
                        }
                        break;

                    case Polyline2d pl2d:
                        foreach (ObjectId vertexId in pl2d)
                        {
                            Vertex2d vertex =
                                tr.GetObject(
                                    vertexId,
                                    OpenMode.ForRead) as Vertex2d;

                            if (vertex == null)
                                continue;

                            Point3d pt = vertex.Position;

                            data.Vertices.Add(
                                new Point2d(pt.X, pt.Y));
                        }
                        break;

                    case Polyline3d pl3d:
                        foreach (ObjectId vertexId in pl3d)
                        {
                            PolylineVertex3d vertex =
                                tr.GetObject(
                                    vertexId,
                                    OpenMode.ForRead) as PolylineVertex3d;

                            if (vertex == null)
                                continue;

                            Point3d pt = vertex.Position;

                            data.Vertices.Add(
                                new Point2d(pt.X, pt.Y));
                        }
                        break;

                    default:
                        return false;
                }

                if (data.Vertices.Count < 3)
                    return false;

                data.MinX = data.Vertices.Min(p => p.X);
                data.MinY = data.Vertices.Min(p => p.Y);
                data.MaxX = data.Vertices.Max(p => p.X);
                data.MaxY = data.Vertices.Max(p => p.Y);

                return true;
            }
            catch
            {
                return false;
            }
        }


        private static void ReadGridLabels(
            Database db,
            List<GridInfo> grids)
        {
            using (Transaction tr =
                   db.TransactionManager.StartTransaction())
            {
                var bt = (BlockTable)tr.GetObject(
                    db.BlockTableId,
                    OpenMode.ForRead);

                var modelSpace = (BlockTableRecord)tr.GetObject(
                    bt[BlockTableRecord.ModelSpace],
                    OpenMode.ForRead);

                foreach (ObjectId id in modelSpace)
                {
                    if (tr.GetObject(id, OpenMode.ForRead) is not Entity ent)
                        continue;

                    string text = "";
                    double height = 0;
                    Point3d insertionPoint;

                    if (ent is DBText dbText)
                    {
                        text = dbText.TextString?.Trim() ?? "";
                        height = dbText.Height;

                        insertionPoint =
                            dbText.IsDefaultAlignment
                                ? dbText.Position
                                : dbText.AlignmentPoint;
                    }
                    else if (ent is MText mText)
                    {
                        text = CleanMText(mText.Contents);
                        height = mText.TextHeight;
                        insertionPoint = mText.Location;
                    }
                    else
                    {
                        continue;
                    }

                    // Exactly two numeric digits.
                    if (text.Length != 2 ||
                        !text.All(char.IsDigit))
                        continue;

                    foreach (GridInfo grid in grids)
                    {
                        if (!PointInsideGrid(
                                insertionPoint.X,
                                insertionPoint.Y,
                                grid))
                            continue;

                        if (height > grid.TextHeight)
                        {
                            grid.TextHeight = height;
                            grid.GridNumber = text;
                        }
                    }
                }

                tr.Commit();
            }
        }

        private static string CleanMText(string value)
        {
            if (string.IsNullOrEmpty(value))
                return "";

            string text = value;

            // Remove AutoCAD paragraph and formatting controls.
            text = Regex.Replace(text, @"\\[A-Za-z][^;]*;", "");
            text = Regex.Replace(text, @"\\[A-Za-z]", "");

            // Remove formatting braces and line breaks.
            text = text
                .Replace("{", "")
                .Replace("}", "")
                .Replace("\r", "")
                .Replace("\n", "")
                .Trim();

            return text;
        }

        private static void ReadGridBlocks(
            Database db,
            List<GridInfo> grids)
        {
            using (Transaction tr =
                   db.TransactionManager.StartTransaction())
            {
                var bt = (BlockTable)tr.GetObject(
                    db.BlockTableId,
                    OpenMode.ForRead);

                var modelSpace = (BlockTableRecord)tr.GetObject(
                    bt[BlockTableRecord.ModelSpace],
                    OpenMode.ForRead);

                foreach (ObjectId id in modelSpace)
                {
                    if (tr.GetObject(id, OpenMode.ForRead)
                        is not BlockReference block)
                        continue;

                    string blockName = GetBlockName(block, tr);
                    string classCode = ClassifyBlockName(blockName);

                    if (string.IsNullOrEmpty(classCode))
                        continue;

                    Point3d pt = block.Position;

                    foreach (GridInfo grid in grids)
                    {
                        if (!PointInsideGrid(pt.X, pt.Y, grid))
                            continue;

                        grid.BlockPoints.Add(new BlockPoint
                        {
                            X = pt.X,
                            Y = pt.Y,
                            ClassCode = classCode
                        });

                        switch (classCode)
                        {
                            case "BORE PIT":
                                grid.BorePit++;
                                break;

                            case "TOBY BOX":
                                grid.TobyBox++;
                                break;

                            case "DAP":
                                grid.Dap++;
                                break;
                        }
                    }
                }

                tr.Commit();
            }
        }

        private static string GetBlockName(
            BlockReference block,
            Transaction tr)
        {
            ObjectId definitionId = block.IsDynamicBlock
                ? block.DynamicBlockTableRecord
                : block.BlockTableRecord;

            var definition = (BlockTableRecord)tr.GetObject(
                definitionId,
                OpenMode.ForRead);

            return definition.Name?.Trim().ToUpperInvariant() ?? "";
        }

        private static string ClassifyBlockName(string blockName)
        {
            string name = (blockName ?? "")
                .ToUpperInvariant()
                .Replace("_", " ")
                .Replace("-", " ")
                .Replace(".", " ")
                .Trim();

            if (name.Contains("BORE PIT") || name.Contains("BOREPIT"))
                return "BORE PIT";

            if (name.Contains("TOBY BOX") ||
                name.Contains("TOBYBOX") ||
                name.Contains("TOBY"))
                return "TOBY BOX";

            if (name.Contains("DAP") ||
                name.Contains("DUCT ACCESS POINT"))
                return "DAP";

            return "";
        }

        private static void CalculateGridCounts(List<GridInfo> grids)
        {
            foreach (GridInfo grid in grids)
            {
                grid.PointCount = CountPointClusters(
                    grid.BlockPoints,
                    ClusterDistance);

                grid.Markerball = CountMarkerball(
                    grid.BlockPoints,
                    ClusterDistance);
            }
        }

        private static int CountPointClusters(
            List<BlockPoint> points,
            double maxDistance)
        {
            if (points.Count == 0)
                return 0;

            double maxDistanceSquared = maxDistance * maxDistance;
            bool[] visited = new bool[points.Count];
            int totalClusters = 0;

            for (int i = 0; i < points.Count; i++)
            {
                if (visited[i])
                    continue;

                totalClusters++;

                var queue = new Queue<int>();
                queue.Enqueue(i);
                visited[i] = true;

                while (queue.Count > 0)
                {
                    int currentIndex = queue.Dequeue();
                    BlockPoint current = points[currentIndex];

                    for (int j = 0; j < points.Count; j++)
                    {
                        if (visited[j])
                            continue;

                        BlockPoint candidate = points[j];

                        double dx = current.X - candidate.X;
                        double dy = current.Y - candidate.Y;

                        if ((dx * dx) + (dy * dy) <= maxDistanceSquared)
                        {
                            visited[j] = true;
                            queue.Enqueue(j);
                        }
                    }
                }
            }

            return totalClusters;
        }

        private static int CountMarkerball(
            List<BlockPoint> points,
            double maxDistance)
        {
            int count = 0;
            double maxDistanceSquared = maxDistance * maxDistance;

            foreach (BlockPoint dap in points)
            {
                if (dap.ClassCode != "DAP")
                    continue;

                bool hasNearbyToby = points.Any(toby =>
                {
                    if (toby.ClassCode != "TOBY BOX")
                        return false;

                    double dx = dap.X - toby.X;
                    double dy = dap.Y - toby.Y;

                    return (dx * dx) + (dy * dy)
                           <= maxDistanceSquared;
                });

                if (!hasNearbyToby)
                    count++;
            }

            return count;
        }

        private static bool PointInsideGrid(
            double x,
            double y,
            GridInfo grid)
        {
            if (x < grid.MinX - BoundaryTolerance ||
                x > grid.MaxX + BoundaryTolerance ||
                y < grid.MinY - BoundaryTolerance ||
                y > grid.MaxY + BoundaryTolerance)
                return false;

            List<Point2d> vertices = grid.Vertices;
            int count = vertices.Count;

            // Boundary points are treated as inside.
            for (int i = 0; i < count; i++)
            {
                Point2d a = vertices[i];
                Point2d b = vertices[(i + 1) % count];

                if (PointOnSegment(
                    x, y, a.X, a.Y, b.X, b.Y,
                    BoundaryTolerance))
                    return true;
            }

            // Ray-casting point-in-polygon test.
            bool inside = false;
            int j = count - 1;

            for (int i = 0; i < count; i++)
            {
                Point2d pi = vertices[i];
                Point2d pj = vertices[j];

                if ((pi.Y > y) != (pj.Y > y))
                {
                    double crossingX =
                        (pj.X - pi.X) * (y - pi.Y) /
                        (pj.Y - pi.Y) + pi.X;

                    if (x < crossingX)
                        inside = !inside;
                }

                j = i;
            }

            return inside;
        }

        
        private static bool PointOnSegment(
            double x,
            double y,
            double x1,
            double y1,
            double x2,
            double y2,
            double tolerance)
        {
            double dx = x2 - x1;
            double dy = y2 - y1;

            double lengthSquared = dx * dx + dy * dy;

            if (lengthSquared <= tolerance * tolerance)
            {
                double px = x - x1;
                double py = y - y1;

                return (px * px + py * py) <=
                    tolerance * tolerance;
            }

            double cross =
                (x - x1) * dy - (y - y1) * dx;

            double length = Math.Sqrt(lengthSquared);

            if (Math.Abs(cross) > tolerance * length)
                return false;

            double dot =
                (x - x1) * dx + (y - y1) * dy;

            return dot >= -tolerance * length &&
                dot <= lengthSquared + tolerance * length;
        }


        private static ExcelInterop.Worksheet GetOrCreateReportSheet(
            ExcelInterop.Workbook workbook,
            string sheetName)
        {
            foreach (ExcelInterop.Worksheet sheet in workbook.Worksheets)
            {
                if (sheet.Name.Equals(
                    sheetName,
                    StringComparison.OrdinalIgnoreCase))
                    return sheet;
            }

            ExcelInterop.Worksheet newSheet =
                (ExcelInterop.Worksheet)workbook.Worksheets.Add(
                    After: workbook.Worksheets[
                        workbook.Worksheets.Count]);

            newSheet.Name = sheetName;
            return newSheet;
        }

        private static void PrepareReportSheet(
            ExcelInterop.Worksheet ws,
            string dwgPath)
        {
            ws.Cells.Clear();

            ExcelInterop.Range titleRange = ws.Range["A1:M1"];
            titleRange.Merge();

            ws.Range["A1"].Value2 = "GRID-WISE QUANTITY REPORT";
            ws.Range["A2"].Value2 = "DWG File:";
            ws.Range["B2"].Value2 = dwgPath;
            ws.Range["A3"].Value2 = "Generated:";
            ws.Range["B3"].Value = DateTime.Now;

            string[] headers =
            {
                "S.No.",
                "Grid Number",
                "BORE PIT",
                "TOBY BOX",
                "DAP",
                "PIT/STRUCTURE",
                "GRID ID",
                "MarkerBall",
                "2W DAP TOBY",
                "1W DAP TOBY",
                "EX. PIT",
                "EX. TOBY",
                "EX. DAP"
            };

            for (int i = 0; i < headers.Length; i++)
                ws.Cells[4, i + 1].Value2 = headers[i];
        }

        private static void UpdateExistingCounts(
            ExcelInterop.Workbook workbook,
            ExcelInterop.Worksheet gridSheet)
        {
            ExcelInterop.Worksheet mtextSheet = null;

            foreach (ExcelInterop.Worksheet sheet in workbook.Worksheets)
            {
                if (sheet.Name.Equals(
                    "MTEXT_OUTPUT",
                    StringComparison.OrdinalIgnoreCase))
                {
                    mtextSheet = sheet;
                    break;
                }
            }

            if (mtextSheet == null)
                throw new InvalidOperationException(
                    "MTEXT_OUTPUT worksheet was not found.");

            int lastMTextRow = mtextSheet.Cells[
                mtextSheet.Rows.Count, 1]
                .End[ExcelInterop.XlDirection.xlUp].Row;

            var counts = new Dictionary<string, int[]>(
                StringComparer.OrdinalIgnoreCase);

            // Group existing quantities by print number.
            for (int i = 2; i <= lastMTextRow; i++)
            {
                string type = Convert.ToString(
                    ((ExcelInterop.Range)mtextSheet.Cells[i, 15]).Value2)
                    ?? "";

                if (type.IndexOf(
                    "EX.",
                    StringComparison.OrdinalIgnoreCase) < 0)
                    continue;

                string printText = Convert.ToString(
                    ((ExcelInterop.Range)mtextSheet.Cells[i, 1]).Value2)
                    ?.Trim() ?? "";

                string key = GetLastTwoDigitNumber(printText);

                if (key == "")
                    key = "0";

                if (!counts.TryGetValue(key, out int[] values))
                {
                    values = new int[3];
                    counts.Add(key, values);
                }

                if (!IsCellEmpty(mtextSheet.Cells[i, 16]))
                    values[0]++;

                if (!IsCellEmpty(mtextSheet.Cells[i, 17]))
                    values[1]++;

                if (!IsCellEmpty(mtextSheet.Cells[i, 18]))
                    values[2]++;
            }

            int lastGridRow = gridSheet.Cells[
                gridSheet.Rows.Count, 2]
                .End[ExcelInterop.XlDirection.xlUp].Row;

            for (int i = 5; i <= lastGridRow; i++)
            {
                string gridNumber = Convert.ToString(
                    ((ExcelInterop.Range)gridSheet.Cells[i, 2]).Value2)
                    ?.Trim() ?? "";

                string key = GetLastTwoDigitNumber(gridNumber);

                int[] values = new int[3];

                if (key != "" && counts.TryGetValue(key, out int[] found))
                    values = found;

                gridSheet.Cells[i, 11].Value2 = values[0];
                gridSheet.Cells[i, 12].Value2 = values[1];
                gridSheet.Cells[i, 13].Value2 = values[2];
            }
        }

        private static string GetLastTwoDigitNumber(string value)
        {
            if (string.IsNullOrWhiteSpace(value) || value.Length < 2)
                return "";

            string lastTwo = value.Trim();

            if (lastTwo.Length < 2)
                return "";

            lastTwo = lastTwo.Substring(lastTwo.Length - 2);

            return int.TryParse(lastTwo, out int number)
                ? number.ToString(CultureInfo.InvariantCulture)
                : "";
        }

        private static bool IsCellEmpty(object cell)
        {
            object value = ((ExcelInterop.Range)cell).Value2;

            return value == null ||
                   string.IsNullOrWhiteSpace(
                       Convert.ToString(value));
        }

        private static void FormatReportSheet(
            ExcelInterop.Worksheet ws,
            int totalRow)
        {
            ExcelInterop.Range title = ws.Range["A1:M1"];
            title.Font.Bold = true;
            title.Font.Size = 16;
            title.HorizontalAlignment =
                ExcelInterop.XlHAlign.xlHAlignCenter;
            title.VerticalAlignment =
                ExcelInterop.XlVAlign.xlVAlignCenter;

            ws.Rows[1].RowHeight = 28;

            ExcelInterop.Range headers = ws.Range["A4:M4"];
            headers.Font.Bold = true;
            headers.Interior.Color =
                System.Drawing.ColorTranslator.ToOle(
                    System.Drawing.Color.FromArgb(31, 78, 121));
            headers.Font.Color =
                System.Drawing.ColorTranslator.ToOle(
                    System.Drawing.Color.White);
            headers.HorizontalAlignment =
                ExcelInterop.XlHAlign.xlHAlignCenter;
            headers.VerticalAlignment =
                ExcelInterop.XlVAlign.xlVAlignCenter;
            headers.WrapText = true;

            ExcelInterop.Range reportRange =
                ws.Range[$"A4:M{totalRow}"];

            reportRange.Borders.LineStyle =
                ExcelInterop.XlLineStyle.xlContinuous;
            reportRange.Borders.Weight =
                ExcelInterop.XlBorderWeight.xlThin;
            reportRange.VerticalAlignment =
                ExcelInterop.XlVAlign.xlVAlignCenter;

            ExcelInterop.Range totals =
                ws.Range[$"A{totalRow}:M{totalRow}"];

            totals.Font.Bold = true;
            totals.Interior.Color =
                System.Drawing.ColorTranslator.ToOle(
                    System.Drawing.Color.FromArgb(217, 225, 242));

            ws.Range[$"A5:A{totalRow}"].HorizontalAlignment =
                ExcelInterop.XlHAlign.xlHAlignCenter;

            ws.Range[$"C5:F{totalRow}"].HorizontalAlignment =
                ExcelInterop.XlHAlign.xlHAlignCenter;

            ws.Range["B3"].NumberFormat =
                "dd-mmm-yyyy hh:mm";

            ws.Columns["A:M"].AutoFit();

            ExcelInterop.Range columnB = ws.Columns["B"];
            double width = Convert.ToDouble(columnB.ColumnWidth);

            columnB.ColumnWidth =
                Math.Min(35, Math.Max(16, width));

            ws.Columns["G"].Hidden = true;

            ws.Activate();

            ExcelInterop.Window window = ws.Application.ActiveWindow;

            if (window != null)
            {
                window.FreezePanes = false;
                window.SplitColumn = 0;
                window.SplitRow = 4;
                window.FreezePanes = true;
            }
        }
    }
}
