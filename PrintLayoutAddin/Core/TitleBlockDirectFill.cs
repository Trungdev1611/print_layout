using System;
using System.Collections.Generic;
using System.Linq;
using Autodesk.AutoCAD.DatabaseServices;

namespace PrintLayoutAddin.Core
{
    /// <summary>
    /// Writes sheet number / title / revision as plain text into the title-block text of each
    /// layout (no Sheet Set). Each text is tagged with XData on first write so later updates
    /// find it again after its field / placeholder is gone.
    /// Handles DBText / MText on the layout and attributes of blocks inserted on it; text
    /// drawn inside a block or xref definition is not touched.
    /// </summary>
    public static class TitleBlockDirectFill
    {
        private const string RegApp = "PLADDIN_FIELD";
        private const string Number = "NUMBER";
        private const string Title = "TITLE";
        private const string Revision = "REVISION";
        private const string Upper = "|UPPER";

        public sealed class Result
        {
            public int Layouts;
            public int Texts;
            public List<string> LayoutsWithoutFields = new List<string>();
        }

        public static Result Apply(
            Database db,
            IEnumerable<string> layoutNames,
            IDictionary<string, string> drawingNames,
            string revision)
        {
            var result = new Result();
            using (var tr = db.TransactionManager.StartTransaction())
            {
                EnsureRegApp(db, tr);
                var layouts = (DBDictionary)tr.GetObject(db.LayoutDictionaryId, OpenMode.ForRead);

                foreach (var name in layoutNames.Distinct(StringComparer.OrdinalIgnoreCase))
                {
                    if (!layouts.Contains(name)) continue;
                    var layout = (Layout)tr.GetObject(layouts.GetAt(name), OpenMode.ForRead);
                    var space = (BlockTableRecord)tr.GetObject(layout.BlockTableRecordId, OpenMode.ForRead);

                    string title = drawingNames != null
                        && drawingNames.TryGetValue(name, out var dn)
                        && !string.IsNullOrWhiteSpace(dn) ? dn.Trim() : name;

                    int written = 0;
                    foreach (ObjectId id in TextsOn(space, tr))
                    {
                        var entity = tr.GetObject(id, OpenMode.ForRead) as Entity;
                        if (!(entity is DBText) && !(entity is MText)) continue;

                        string kind = KindOf(entity, tr);
                        if (kind == null) continue;

                        bool upper = kind.EndsWith(Upper, StringComparison.Ordinal);
                        string field = upper ? kind.Substring(0, kind.Length - Upper.Length) : kind;
                        string value = field == Number ? name
                            : field == Title ? title
                            : revision ?? "";
                        if (upper) value = value.ToUpper();

                        // forceOpenOnLockedLayer: title blocks often sit on locked layers.
                        var target = (Entity)tr.GetObject(id, OpenMode.ForWrite, false, true);
                        if (target.HasFields) target.RemoveField();
                        if (target is DBText text)
                        {
                            text.TextString = value;
                            if (text.Justify != AttachmentPoint.BaseLeft) text.AdjustAlignment(db);
                        }
                        else
                        {
                            ((MText)target).Contents = value;
                        }
                        target.XData = new ResultBuffer(
                            new TypedValue((int)DxfCode.ExtendedDataRegAppName, RegApp),
                            new TypedValue((int)DxfCode.ExtendedDataAsciiString, kind));
                        written++;
                    }

                    if (written == 0) result.LayoutsWithoutFields.Add(name);
                    else result.Layouts++;
                    result.Texts += written;
                }
                tr.Commit();
            }
            return result;
        }

        /// <summary>Entities of the layout plus the attributes of its blocks.</summary>
        private static IEnumerable<ObjectId> TextsOn(BlockTableRecord space, Transaction tr)
        {
            foreach (ObjectId id in space)
            {
                yield return id;
                if (tr.GetObject(id, OpenMode.ForRead) is BlockReference block)
                {
                    foreach (ObjectId attributeId in block.AttributeCollection)
                        yield return attributeId;
                }
            }
        }

        /// <summary>Tag from an earlier write, else the Sheet Set field code, else a placeholder.</summary>
        private static string KindOf(Entity entity, Transaction tr)
        {
            using (var xdata = entity.GetXDataForApplication(RegApp))
            {
                var values = xdata?.AsArray();
                if (values != null && values.Length >= 2) return values[1].Value as string;
            }

            if (entity.HasFields)
            {
                string code = FieldCode((Field)tr.GetObject(entity.GetField(), OpenMode.ForRead), tr);
                // %tc1 = the field shows upper case; keep that once the field is gone.
                string suffix = code.Contains("%tc1") ? Upper : "";
                if (code.Contains("Sheet.RevisionNumber")) return Revision + suffix;
                if (code.Contains("Sheet.Number")) return Number + suffix;
                if (code.Contains("Sheet.Title")) return Title + suffix;
                return null;
            }

            string plain = entity is DBText t ? t.TextString : ((MText)entity).Text;
            switch ((plain ?? "").Trim().ToUpperInvariant())
            {
                case "DRAWING_NO": return Number;
                case "DRAWING_NAME": return Title;
                case "REVISION": return Revision;
                default: return null;
            }
        }

        private static string FieldCode(Field field, Transaction tr)
        {
            string code = field.GetFieldCode() ?? "";
            var children = field.GetChildren();
            if (children != null)
            {
                foreach (var child in children)
                    code += FieldCode((Field)tr.GetObject(child.ObjectId, OpenMode.ForRead), tr);
            }
            return code;
        }

        private static void EnsureRegApp(Database db, Transaction tr)
        {
            var table = (RegAppTable)tr.GetObject(db.RegAppTableId, OpenMode.ForRead);
            if (table.Has(RegApp)) return;
            table.UpgradeOpen();
            var record = new RegAppTableRecord { Name = RegApp };
            table.Add(record);
            tr.AddNewlyCreatedDBObject(record, true);
        }
    }
}
