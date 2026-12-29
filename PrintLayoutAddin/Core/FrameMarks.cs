using System;
using System.Linq;
using Autodesk.AutoCAD.DatabaseServices;

namespace PrintLayoutAddin.Core
{
    /// <summary>
    /// Numbering aids (frame number / name attributes, PLSTT guide polyline) live on their own
    /// layer: visible in Model Space, frozen in every layout viewport and never plotted.
    /// </summary>
    public static class FrameMarks
    {
        public const string LayerName = "INNO-NOPRINT";

        /// <summary>
        /// Move the guide (optional) and all frame attributes to <see cref="LayerName"/>, whatever
        /// layer they were on, then freeze that layer in the viewports of every layout.
        /// </summary>
        public static void Hide(Database db, ObjectId guideId)
        {
            using (var tr = db.TransactionManager.StartTransaction())
            {
                ObjectId layerId = EnsureLayer(db, tr);
                if (!guideId.IsNull) MoveTo(tr, guideId);
                MoveFrameAttributes(db, tr);
                FreezeInViewports(db, tr, layerId);
                tr.Commit();
            }
        }

        public static ObjectId EnsureLayer(Database db, Transaction tr)
        {
            var layers = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);
            if (layers.Has(LayerName)) return layers[LayerName];
            layers.UpgradeOpen();
            var layer = new LayerTableRecord { Name = LayerName, IsPlottable = false };
            var id = layers.Add(layer);
            tr.AddNewlyCreatedDBObject(layer, true);
            return id;
        }

        private static void MoveTo(Transaction tr, ObjectId id)
        {
            var entity = (Entity)tr.GetObject(id, OpenMode.ForRead);
            if (entity.Layer == LayerName) return;
            // forceOpenOnLockedLayer: the object may sit on a locked layer.
            entity = (Entity)tr.GetObject(id, OpenMode.ForWrite, false, true);
            entity.Layer = LayerName;
        }

        private static void MoveFrameAttributes(Database db, Transaction tr)
        {
            var tags = new[] { Config.Instance.AttributeTag, Config.Instance.DrawingNameTag };
            var model = (BlockTableRecord)tr.GetObject(
                SymbolUtilityServices.GetBlockModelSpaceId(db), OpenMode.ForRead);
            foreach (ObjectId id in model)
            {
                if (id.ObjectClass.DxfName != "INSERT") continue;
                var block = (BlockReference)tr.GetObject(id, OpenMode.ForRead);
                foreach (ObjectId attId in block.AttributeCollection)
                {
                    var att = (AttributeReference)tr.GetObject(attId, OpenMode.ForRead);
                    if (tags.Contains(att.Tag, StringComparer.OrdinalIgnoreCase))
                        MoveTo(tr, attId);
                }
            }
        }

        private static void FreezeInViewports(Database db, Transaction tr, ObjectId layerId)
        {
            var layouts = (DBDictionary)tr.GetObject(db.LayoutDictionaryId, OpenMode.ForRead);
            foreach (DBDictionaryEntry entry in layouts)
            {
                var layout = (Layout)tr.GetObject(entry.Value, OpenMode.ForRead);
                if (layout.ModelType) continue;
                var space = (BlockTableRecord)tr.GetObject(layout.BlockTableRecordId, OpenMode.ForRead);
                // The first viewport of a layout is the paper sheet itself, not a window.
                bool sheet = true;
                foreach (ObjectId id in space)
                {
                    if (!(tr.GetObject(id, OpenMode.ForRead) is Viewport viewport)) continue;
                    if (sheet) { sheet = false; continue; }
                    if (viewport.IsLayerFrozenInViewport(layerId)) continue;
                    viewport = (Viewport)tr.GetObject(id, OpenMode.ForWrite, false, true);
                    viewport.FreezeLayersInViewport(new[] { layerId }.AsEnumerable().GetEnumerator());
                }
            }
        }
    }
}
