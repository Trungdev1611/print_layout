using Autodesk.AutoCAD.DatabaseServices;

namespace PrintLayoutAddin.Core
{
    /// <summary>Per-drawing options, stored inside the DWG (named objects dictionary).</summary>
    public sealed class DrawingSettings
    {
        private const string Key = "PLADDIN_SETTINGS";

        /// <summary>Off: title-block text is written directly, no .dst involved.</summary>
        public bool UseSheetSet { get; set; }

        /// <summary>Sheet revision written to the title block when Sheet Set is off.</summary>
        public string Revision { get; set; } = "";

        public static DrawingSettings Load(Database db)
        {
            var settings = new DrawingSettings();
            using (var tr = db.TransactionManager.StartOpenCloseTransaction())
            {
                var nod = (DBDictionary)tr.GetObject(db.NamedObjectsDictionaryId, OpenMode.ForRead);
                if (nod.Contains(Key))
                {
                    var record = (Xrecord)tr.GetObject(nod.GetAt(Key), OpenMode.ForRead);
                    var values = record.Data?.AsArray();
                    if (values != null && values.Length >= 2)
                    {
                        settings.UseSheetSet = values[0].Value as string == "1";
                        settings.Revision = values[1].Value as string ?? "";
                    }
                }
                tr.Commit();
            }
            return settings;
        }

        /// <summary>Caller must hold a document lock when not inside a command.</summary>
        public void Save(Database db)
        {
            using (var tr = db.TransactionManager.StartTransaction())
            {
                var nod = (DBDictionary)tr.GetObject(db.NamedObjectsDictionaryId, OpenMode.ForWrite);
                Xrecord record;
                if (nod.Contains(Key))
                {
                    record = (Xrecord)tr.GetObject(nod.GetAt(Key), OpenMode.ForWrite);
                }
                else
                {
                    record = new Xrecord();
                    nod.SetAt(Key, record);
                    tr.AddNewlyCreatedDBObject(record, true);
                }
                record.Data = new ResultBuffer(
                    new TypedValue((int)DxfCode.Text, UseSheetSet ? "1" : "0"),
                    new TypedValue((int)DxfCode.Text, Revision ?? ""));
                tr.Commit();
            }
        }
    }
}
