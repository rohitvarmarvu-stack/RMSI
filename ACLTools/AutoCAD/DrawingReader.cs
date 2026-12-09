
using Autodesk.AutoCAD.DatabaseServices;
using System;
using System.Collections.Generic;

namespace ACLTools.AutoCAD
{
    public class MTextRecord
    {
        public string Layout { get; set; }
        public string Layer { get; set; }
        public string Text { get; set; }
    }

    public static class DrawingReader
    {
        public static List<MTextRecord> ReadAllMText(Database db)
        {
            var records = new List<MTextRecord>();

            using (Transaction tr =
                db.TransactionManager.StartTransaction())
            {
                DBDictionary layoutDict =
                    (DBDictionary)tr.GetObject(
                        db.LayoutDictionaryId,
                        OpenMode.ForRead);

                foreach (DBDictionaryEntry entry in layoutDict)
                {
                    Layout layout =
                        (Layout)tr.GetObject(
                            entry.Value,
                            OpenMode.ForRead);

                    string layoutName = layout.LayoutName;

                    if (!layoutName.StartsWith(
                        "PRINT",
                        StringComparison.OrdinalIgnoreCase))
                        continue;

                    BlockTableRecord btr =
                        (BlockTableRecord)tr.GetObject(
                            layout.BlockTableRecordId,
                            OpenMode.ForRead);

                    foreach (ObjectId id in btr)
                    {
                        if (!id.IsValid || id.IsErased)
                            continue;

                        Entity ent = tr.GetObject(
                            id,
                            OpenMode.ForRead,
                            false) as Entity;

                        if (ent is MText mt)
                        {
                            string content = mt.Contents ?? "";

                            records.Add(new MTextRecord
                            {
                                Layout = layoutName,
                                Layer = mt.Layer,
                                Text = content.Trim()
                            });
                        }
                    }
                }

                tr.Commit();
            }

            return records;
        }
    }
}
