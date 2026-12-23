using System;
using System.Collections.Generic;
using System.Data;
using System.Reflection;
using OutSystems.HubEdition.RuntimePlatform.Db;
using System.Globalization;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using OfficeOpenXml.Style.Dxf;
using OutSystems.HubEdition.RuntimePlatform;
using OfficeOpenXml.Drawing.Chart;
using System.IO;

namespace OutSystems.NssAdvanced_Excel
{
    class Util
    {
        // Limits applied to the bytes of an untrusted workbook before EPPlus parses them.
        // A workbook is opened in the server's memory, so an archive that unpacks to far more
        // than a real spreadsheet (a zip bomb) is rejected instead of being decompressed.
        internal const int MaxZipEntries = 10000;
        internal const long MaxUncompressedBytes = 500L * 1024 * 1024;
        internal const long MaxStylesBytes = 32L * 1024 * 1024;

        public static DataTable Transpose(DataTable dt, string ssCellType)
        {
            DataTable dtNew = new DataTable();

            //adding columns    
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                DataColumn c = dtNew.Columns.Add(i.ToString());
                switch (ssCellType.ToLower())
                {
                    case "integer": c.DataType = typeof(int); break;
                    case "datetime": c.DataType = typeof(DateTime); break;
                    case "decimal": c.DataType = typeof(decimal); break;
                    case "boolean": c.DataType = typeof(bool); break;
                }
            }

            //Adding Row Data
            for (int k = 0; k < dt.Columns.Count; k++)
            {
                DataRow r = dtNew.NewRow();
                for (int j = 0; j < dt.Rows.Count; j++)
                {
                    switch (ssCellType.ToLower())
                    {
                        case "integer": r[j] = Convert.ToInt32(dt.Rows[j][k], CultureInfo.InvariantCulture); break;
                        case "datetime": r[j] = Convert.ToDateTime(dt.Rows[j][k], CultureInfo.InvariantCulture); break;
                        case "decimal": r[j] = Convert.ToDecimal(dt.Rows[j][k], CultureInfo.InvariantCulture); break;
                        case "boolean": r[j] = Convert.ToBoolean(dt.Rows[j][k], CultureInfo.InvariantCulture); break;
                        default: r[j] = dt.Rows[j][k]; break;
                    }
                }

                dtNew.Rows.Add(r);
            }

            return dtNew;
        }

        /// <summary>
        /// A date written with number format General shows in Excel as its serial number (45292).
        /// Give the DateTime columns of a range just loaded from dt Excel's built-in date format.
        /// </summary>
        internal static void FormatDateCells(ExcelWorksheet ws, ExcelRangeBase range, DataTable dt, bool hasHeaders)
        {
            int fromRow = range.Start.Row + (hasHeaders ? 1 : 0);
            for (int i = 0; i < dt.Columns.Count; i++)
            {
                if (dt.Columns[i].DataType == typeof(DateTime))
                {
                    int column = range.Start.Column + i;
                    FormatDateCells(ws, fromRow, column, range.End.Row, column);
                }
            }
        }

        /// <summary>
        /// Give the cells of the area that hold a date and have number format General Excel's built-in
        /// date format (14), or date and time (22) in a column where a date has a time. Excel shows both
        /// in the user's regional format. A cell with its own number format keeps it.
        /// </summary>
        internal static void FormatDateCells(ExcelWorksheet ws, int fromRow, int fromColumn, int toRow, int toColumn)
        {
            for (int c = fromColumn; c <= toColumn; c++)
            {
                var rows = new List<int>();
                bool hasTime = false;
                for (int r = fromRow; r <= toRow; r++)
                {
                    object value = ws.Cells[r, c].Value;
                    if (value is DateTime && ws.Cells[r, c].Style.Numberformat.NumFmtID == 0)
                    {
                        rows.Add(r);
                        hasTime |= ((DateTime)value).TimeOfDay != TimeSpan.Zero;
                    }
                }
                string format = hasTime ? "m/d/yy h:mm" : "mm-dd-yy";
                // one style change per run of consecutive rows, not per cell
                for (int i = 0; i < rows.Count; i++)
                {
                    int start = rows[i];
                    while (i + 1 < rows.Count && rows[i + 1] == rows[i] + 1)
                    {
                        i++;
                    }
                    ws.Cells[start, c, rows[i], c].Style.Numberformat.Format = format;
                }
            }
        }

        /// <summary>
        /// Writes each picture's position and size into its shape (a:xfrm off/ext, in EMU), taken from the
        /// cells it is anchored to. EPPlus 4.5 leaves them at 0 and relies on the anchors alone. Excel for
        /// Windows reads the anchors, but Excel for iOS and Mac, Numbers and Quick Look place and size a
        /// picture from the shape, so they showed nothing. Run just before saving, so later column and row
        /// size changes are included.
        /// </summary>
        /// <summary>
        /// Adds the missing image relationships of header/footer pictures inserted into a VML drawing part that
        /// EPPlus 4.5 loaded from the file. EPPlus creates them only for a new part (SaveHeaderFooterImages), so a
        /// picture added after a reopen or an earlier save was written with an empty o:relid and did not show (KI-74).
        /// Uses EPPlus's internal members, as its own save code does; For returns null when the part is new.
        /// </summary>
        internal sealed class HeaderFooterImageLinker
        {
            private const System.Reflection.BindingFlags Members = System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Public;
            private const string ImageRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";

            private readonly OfficeOpenXml.Drawing.Vml.ExcelVmlDrawingPictureCollection _pictures;
            private readonly object _part;
            private readonly Uri _partUri;
            private readonly HashSet<OfficeOpenXml.Drawing.Vml.ExcelVmlDrawingPicture> _existing = new HashSet<OfficeOpenXml.Drawing.Vml.ExcelVmlDrawingPicture>();
            private readonly System.Reflection.PropertyInfo _imageUri;
            private readonly System.Reflection.PropertyInfo _relId;
            private readonly System.Reflection.MethodInfo _createRelationship;
            private readonly object _internalMode;

            private HeaderFooterImageLinker(OfficeOpenXml.Drawing.Vml.ExcelVmlDrawingPictureCollection pictures, object part, Uri partUri)
            {
                _pictures = pictures;
                _part = part;
                _partUri = partUri;
                foreach (OfficeOpenXml.Drawing.Vml.ExcelVmlDrawingPicture pic in pictures)
                {
                    _existing.Add(pic);
                }

                // Every member is resolved here, before the picture is inserted, so a different EPPlus build fails without changing the sheet.
                Type pictureType = typeof(OfficeOpenXml.Drawing.Vml.ExcelVmlDrawingPicture);
                _imageUri = Member(pictureType, "ImageUri");
                _relId = Member(pictureType, "RelId");
                Type targetModeType = typeof(ExcelPackage).Assembly.GetType("OfficeOpenXml.Packaging.TargetMode", false);
                _createRelationship = targetModeType == null ? null : part.GetType().GetMethod("CreateRelationship", Members, null,
                    new Type[] { typeof(Uri), targetModeType, typeof(string) }, null);
                if (_createRelationship == null || !Enum.IsDefined(targetModeType, "Internal")
                    || _createRelationship.ReturnType.GetProperty("Id", Members) == null)
                {
                    throw Unsupported("ZipPackagePart.CreateRelationship");
                }
                _internalMode = Enum.Parse(targetModeType, "Internal");
            }

            /// <summary>Call before inserting pictures. Null when the VML part is new, because EPPlus then links every picture on save.</summary>
            internal static HeaderFooterImageLinker For(ExcelHeaderFooter headerFooter)
            {
                var pictures = headerFooter.Pictures;
                Type collectionType = typeof(OfficeOpenXml.Drawing.Vml.ExcelVmlDrawingBaseCollection);
                var partProperty = Member(collectionType, "Part");
                var uriProperty = Member(collectionType, "Uri");
                object part = partProperty.GetValue(pictures, null);
                if (part == null)
                {
                    return null;
                }
                return new HeaderFooterImageLinker(pictures, part, (Uri)uriProperty.GetValue(pictures, null));
            }

            /// <summary>Links each picture inserted since For to its image file, as EPPlus does for a new part.</summary>
            internal void LinkNewPictures()
            {
                Uri baseUri = new Uri("http://package" + _partUri.OriginalString);
                foreach (OfficeOpenXml.Drawing.Vml.ExcelVmlDrawingPicture pic in _pictures)
                {
                    if (_existing.Contains(pic))
                    {
                        continue;
                    }
                    Uri target = (Uri)_imageUri.GetValue(pic, null);
                    Uri relative = baseUri.MakeRelativeUri(new Uri("http://package" + target.OriginalString));
                    object rel = _createRelationship.Invoke(_part, new object[] { relative, _internalMode, ImageRelationship });
                    string id = (string)rel.GetType().GetProperty("Id", Members).GetValue(rel, null);
                    _relId.SetValue(pic, id, null);
                }
            }

            private static System.Reflection.PropertyInfo Member(Type type, string name)
            {
                var p = type.GetProperty(name, Members);
                if (p == null)
                {
                    throw Unsupported(type.Name + "." + name);
                }
                return p;
            }

            private static InvalidOperationException Unsupported(string member)
            {
                return new InvalidOperationException("This EPPlus version can't link header and footer pictures (" + member + " not found).");
            }
        }

        /// <summary>
        /// Re-synchronises EPPlus 4.5's two comment lookups after rows or columns are inserted or deleted (KI-77).
        /// EPPlus moves each comment's cell, but leaves VmlDrawingsComments._drawings keyed by the old cell ids,
        /// and on a sheet loaded from a file it also leaves each comment shape's Range and the worksheet's
        /// _commentsStore (cell to comment index) on the old cells. A later Comment_Delete, Comment_Add on the
        /// moved cell or an overlapping Row_Delete/Column_Delete then threw "Key does not exists" or
        /// "Comment does not exist in the worksheet". The saved file was already correct.
        /// Uses EPPlus's internal members; callers validate before changing the sheet.
        /// </summary>
        private sealed class CommentDrawingIndex
        {
            private const BindingFlags Members = BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public;

            private static volatile CommentDrawingIndex _cached;

            private readonly PropertyInfo _vmlDrawingsComments;
            private readonly FieldInfo _drawings;
            private readonly Type _listType;
            private readonly ConstructorInfo _rangeCollectionCtor;
            private readonly PropertyInfo _topNode;
            private readonly PropertyInfo _shapeRange;
            private readonly FieldInfo _commentList;
            private readonly FieldInfo _commentsStore;
            private readonly MethodInfo _storeSetValue;

            private CommentDrawingIndex()
            {
                _vmlDrawingsComments = typeof(ExcelWorksheet).GetProperty("VmlDrawingsComments", Members);
                if (_vmlDrawingsComments == null)
                {
                    throw Unsupported("ExcelWorksheet.VmlDrawingsComments");
                }
                _drawings = _vmlDrawingsComments.PropertyType.GetField("_drawings", Members);
                if (_drawings == null || !typeof(System.Collections.IEnumerable).IsAssignableFrom(_drawings.FieldType))
                {
                    throw Unsupported(_vmlDrawingsComments.PropertyType.Name + "._drawings");
                }
                Type rangeIdType = typeof(ExcelPackage).Assembly.GetType("OfficeOpenXml.IRangeID", false);
                if (rangeIdType == null)
                {
                    throw Unsupported("OfficeOpenXml.IRangeID");
                }
                _listType = typeof(List<>).MakeGenericType(rangeIdType);
                _rangeCollectionCtor = _drawings.FieldType.GetConstructor(Members, null, new Type[] { _listType }, null);
                if (_rangeCollectionCtor == null)
                {
                    throw Unsupported(_drawings.FieldType.Name + ".ctor(List<IRangeID>)");
                }
                _topNode = typeof(XmlHelper).GetProperty("TopNode", Members);
                if (_topNode == null || !typeof(System.Xml.XmlNode).IsAssignableFrom(_topNode.PropertyType))
                {
                    throw Unsupported("XmlHelper.TopNode");
                }
                _shapeRange = typeof(OfficeOpenXml.Drawing.Vml.ExcelVmlDrawingComment).GetProperty("Range", Members);
                if (_shapeRange == null || !_shapeRange.CanWrite || _shapeRange.PropertyType != typeof(ExcelRangeBase))
                {
                    throw Unsupported("ExcelVmlDrawingComment.Range");
                }
                _commentList = typeof(ExcelCommentCollection).GetField("_list", Members);
                if (_commentList == null || !typeof(System.Collections.IList).IsAssignableFrom(_commentList.FieldType))
                {
                    throw Unsupported("ExcelCommentCollection._list");
                }
                _commentsStore = typeof(ExcelWorksheet).GetField("_commentsStore", Members);
                _storeSetValue = _commentsStore == null ? null
                    : _commentsStore.FieldType.GetMethod("SetValue", Members, null, new Type[] { typeof(int), typeof(int), typeof(int) }, null);
                if (_storeSetValue == null || _commentsStore.FieldType.GetConstructor(Members, null, Type.EmptyTypes, null) == null)
                {
                    throw Unsupported("ExcelWorksheet._commentsStore");
                }
            }

            /// <summary>Resolves every EPPlus internal member needed to rebuild the comment drawing index.</summary>
            internal static CommentDrawingIndex Resolve()
            {
                CommentDrawingIndex resolved = _cached;
                if (resolved == null)
                {
                    resolved = new CommentDrawingIndex();
                    _cached = resolved;
                }
                return resolved;
            }

            /// <summary>
            /// Moves each comment shape to its comment's current cell, re-keys VmlDrawingsComments._drawings from
            /// the shapes, and rebuilds _commentsStore from the comments' current cells and list positions.
            /// </summary>
            internal void Rebuild(ExcelWorksheet ws)
            {
                object vml = _vmlDrawingsComments.GetValue(ws, null);
                var comments = (System.Collections.IList)_commentList.GetValue(ws.Comments);
                if (vml == null || comments == null)
                {
                    return;
                }
                object drawings = _drawings.GetValue(vml);
                if (drawings == null)
                {
                    return;
                }

                // A comment and its shape wrap the same <v:shape> node.
                var cellByShape = new Dictionary<System.Xml.XmlNode, ExcelAddress>();
                foreach (ExcelComment comment in comments)
                {
                    var node = _topNode.GetValue(comment, null) as System.Xml.XmlNode;
                    if (node != null && !string.IsNullOrEmpty(comment.Address))
                    {
                        var cell = new ExcelAddress(comment.Address);
                        cellByShape[node] = cell;
                        // ExcelComment is itself a comment shape; EPPlus's Remove looks it up by this Range.
                        _shapeRange.SetValue(comment, ws.Cells[cell.Start.Row, cell.Start.Column], null);
                    }
                }

                var list = (System.Collections.IList)Activator.CreateInstance(_listType);
                foreach (object item in (System.Collections.IEnumerable)drawings)
                {
                    var node = _topNode.GetValue(item, null) as System.Xml.XmlNode;
                    ExcelAddress cell;
                    if (node != null && cellByShape.TryGetValue(node, out cell))
                    {
                        _shapeRange.SetValue(item, ws.Cells[cell.Start.Row, cell.Start.Column], null);
                    }
                    list.Add(item);
                }
                _drawings.SetValue(vml, _rangeCollectionCtor.Invoke(new object[] { list }));

                object store = Activator.CreateInstance(_commentsStore.FieldType, true);
                for (int i = 0; i < comments.Count; i++)
                {
                    var comment = (ExcelComment)comments[i];
                    if (string.IsNullOrEmpty(comment.Address))
                    {
                        continue;
                    }
                    var cell = new ExcelAddress(comment.Address);
                    _storeSetValue.Invoke(store, new object[] { cell.Start.Row, cell.Start.Column, i });
                }
                _commentsStore.SetValue(ws, store);
            }

            private static InvalidOperationException Unsupported(string member)
            {
                return new InvalidOperationException("This EPPlus version can't update comment positions (" + member + " not found).");
            }
        }

        /// <summary>
        /// Renames a worksheet and updates what refers to it, as Excel does. EPPlus 4.5 rewrites every cell formula
        /// of the workbook when a name changes, and gets it wrong: it misses unquoted references, writes names with
        /// an apostrophe without doubling it, and drops the sheet from a reference to a name. It doesn't update
        /// anything outside the cells. So its formula stores are set aside while the name changes, and the
        /// references are updated here (KI-76).
        /// </summary>
        private sealed class SheetRenamer
        {
            private const System.Reflection.BindingFlags Members = System.Reflection.BindingFlags.Instance
                | System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.NonPublic;

            private static SheetRenamer _cached;

            private readonly System.Reflection.FieldInfo _formulas;
            private readonly System.Reflection.FieldInfo _formulaTokens;
            private readonly System.Reflection.FieldInfo _sharedFormulas;
            private readonly System.Reflection.FieldInfo _hyperLinks;
            private readonly System.Reflection.FieldInfo _dataValidation;
            private readonly System.Reflection.FieldInfo _pivotSourceRange;
            private readonly System.Reflection.PropertyInfo _nameFormula;
            private readonly System.Reflection.PropertyInfo _sharedFormula;
            private readonly System.Reflection.PropertyInfo _sharedTokens;
            private readonly Type _enumerator;

            private SheetRenamer()
            {
                _formulas = Field(typeof(ExcelWorksheet), "_formulas");
                _formulaTokens = Field(typeof(ExcelWorksheet), "_formulaTokens");
                _sharedFormulas = Field(typeof(ExcelWorksheet), "_sharedFormulas");
                _hyperLinks = Field(typeof(ExcelWorksheet), "_hyperLinks");
                _dataValidation = Field(typeof(ExcelWorksheet), "_dataValidation");
                _pivotSourceRange = Field(typeof(OfficeOpenXml.Table.PivotTable.ExcelPivotCacheDefinition), "_sourceRange");
                Type shared = _sharedFormulas.FieldType.GetGenericArguments()[1];
                _sharedFormula = shared.GetProperty("Formula", Members);
                _sharedTokens = shared.GetProperty("Tokens", Members);
                _enumerator = typeof(ExcelWorksheet).Assembly.GetType("CellsStoreEnumerator`1");
                _nameFormula = typeof(ExcelNamedRange).GetProperty("NameFormula", Members);
                if (_nameFormula == null || _sharedFormula == null || _sharedTokens == null || _enumerator == null)
                {
                    throw Unsupported("ExcelWorksheet formulas");
                }
            }

            internal static SheetRenamer Resolve()
            {
                SheetRenamer resolved = _cached;
                if (resolved == null)
                {
                    resolved = new SheetRenamer();
                    _cached = resolved;
                }
                return resolved;
            }

            internal void Rename(ExcelWorksheet ws, string newName)
            {
                string oldName = ws.Name;
                ExcelWorkbook workbook = ws.Workbook;
                var sheets = new List<ExcelWorksheet>();
                foreach (ExcelWorksheet sheet in workbook.Worksheets)
                {
                    sheets.Add(sheet);
                    // EPPlus reads these parts on first use: a part it can't read must fail before the rename
                    _ = sheet.Drawings.Count;
                    if (!(sheet is ExcelChartsheet))
                    {
                        _ = sheet.PivotTables.Count;
                        _ = sheet.Tables.Count;
                    }
                }

                var stores = new List<object[]>();
                try
                {
                    foreach (ExcelWorksheet sheet in sheets)
                    {
                        stores.Add(new object[] { sheet, _formulas.GetValue(sheet), _sharedFormulas.GetValue(sheet) });
                        _formulas.SetValue(sheet, Activator.CreateInstance(_formulas.FieldType, true));
                        _sharedFormulas.SetValue(sheet, Activator.CreateInstance(_sharedFormulas.FieldType, true));
                    }
                    ws.Name = newName;
                }
                finally
                {
                    foreach (object[] store in stores)
                    {
                        _formulas.SetValue(store[0], store[1]);
                        _sharedFormulas.SetValue(store[0], store[2]);
                    }
                }

                newName = ws.Name; // EPPlus trims it
                if (newName == oldName)
                {
                    return;
                }
                UpdateNames(workbook.Names, oldName, newName);
                foreach (ExcelWorksheet sheet in sheets)
                {
                    UpdateCells(sheet, oldName, newName);
                    if (UpdateXml(sheet.WorksheetXml, oldName, newName))
                    {
                        _dataValidation.SetValue(sheet, null); // it keeps its own copy of the formulas; EPPlus reads it again
                    }
                    UpdateDrawings(sheet, oldName, newName);
                    if (sheet is ExcelChartsheet)
                    {
                        continue;
                    }
                    UpdateNames(sheet.Names, oldName, newName);
                    foreach (OfficeOpenXml.Table.ExcelTable table in sheet.Tables)
                    {
                        UpdateXml(table.TableXml, oldName, newName);
                    }
                    foreach (OfficeOpenXml.Table.PivotTable.ExcelPivotTable pivot in sheet.PivotTables)
                    {
                        UpdatePivotSource(pivot.CacheDefinition.CacheDefinitionXml, oldName, newName);
                        // this range keeps the old name, and saving looks the sheet up by it; EPPlus builds it again
                        _pivotSourceRange.SetValue(pivot.CacheDefinition, null);
                    }
                }
            }

            /// <summary>Names that hold a formula. EPPlus updates the ones that hold a range.</summary>
            private void UpdateNames(ExcelNamedRangeCollection names, string oldName, string newName)
            {
                foreach (ExcelNamedRange name in names)
                {
                    var formula = (string)_nameFormula.GetValue(name, null);
                    if (!string.IsNullOrEmpty(formula))
                    {
                        _nameFormula.SetValue(name, RenameSheetInFormula(formula, oldName, newName), null);
                    }
                }
            }

            private void UpdateCells(ExcelWorksheet sheet, string oldName, string newName)
            {
                // shared and array formulas; the cells of a shared formula only hold its number
                foreach (object shared in ((System.Collections.IDictionary)_sharedFormulas.GetValue(sheet)).Values)
                {
                    var formula = (string)_sharedFormula.GetValue(shared, null);
                    string updated = RenameSheetInFormula(formula, oldName, newName);
                    if (updated != formula)
                    {
                        _sharedFormula.SetValue(shared, updated, null);
                    }
                    _sharedTokens.SetValue(shared, null, null);
                }
                UpdateStore<object>(_formulas.GetValue(sheet), value =>
                {
                    var formula = value as string;
                    return formula == null ? value : RenameSheetInFormula(formula, oldName, newName);
                });
                // the parsed formulas an earlier calculation kept still have the old name
                _formulaTokens.SetValue(sheet, Activator.CreateInstance(_formulaTokens.FieldType, true));

                UpdateStore<Uri>(_hyperLinks.GetValue(sheet), value =>
                {
                    var link = value as ExcelHyperLink;
                    if (link != null && !string.IsNullOrEmpty(link.ReferenceAddress))
                    {
                        link.ReferenceAddress = RenameSheetInFormula(link.ReferenceAddress, oldName, newName);
                    }
                    return value;
                });
            }

            private void UpdateStore<T>(object store, Func<T, T> update) where T : class
            {
                object cells = Activator.CreateInstance(_enumerator.MakeGenericType(typeof(T)), store);
                var next = (Func<bool>)Delegate.CreateDelegate(typeof(Func<bool>), cells, "MoveNext");
                var get = (Func<T>)Delegate.CreateDelegate(typeof(Func<T>), cells, "get_Value");
                var set = (Action<T>)Delegate.CreateDelegate(typeof(Action<T>), cells, "set_Value");
                while (next())
                {
                    T value = get();
                    T updated = update(value);
                    if (!ReferenceEquals(value, updated))
                    {
                        set(updated);
                    }
                }
            }

            private static void UpdateDrawings(ExcelWorksheet sheet, string oldName, string newName)
            {
                if (sheet.Drawings.Count == 0)
                {
                    return;
                }
                foreach (OfficeOpenXml.Drawing.ExcelDrawing drawing in sheet.Drawings)
                {
                    var chart = drawing as OfficeOpenXml.Drawing.Chart.ExcelChart;
                    if (chart != null)
                    {
                        UpdateXml(chart.ChartXml, oldName, newName);
                    }
                }
                // a shape can show the text of a cell
                foreach (System.Xml.XmlAttribute link in sheet.Drawings.DrawingXml.SelectNodes("//@textlink"))
                {
                    link.Value = RenameSheetInFormula(link.Value, oldName, newName);
                }
            }

            /// <summary>
            /// The formulas a part keeps in its XML: data validation, conditional formatting and sparklines of a
            /// worksheet, series of a chart, calculated columns and totals of a table. True when one changed.
            /// </summary>
            private static bool UpdateXml(System.Xml.XmlDocument part, string oldName, string newName)
            {
                bool changed = false;
                foreach (System.Xml.XmlNode node in part.SelectNodes("//*[local-name()='f' or local-name()='formula' or local-name()='formula1'"
                    + " or local-name()='formula2' or local-name()='calculatedColumnFormula' or local-name()='totalsRowFormula'][not(*)]"
                    + " | //*[local-name()='cfvo'][@type='formula']/@val"))
                {
                    string formula = node.InnerText;
                    string updated = RenameSheetInFormula(formula, oldName, newName);
                    if (updated != formula)
                    {
                        node.InnerText = updated;
                        changed = true;
                    }
                }
                return changed;
            }

            private static void UpdatePivotSource(System.Xml.XmlDocument cache, string oldName, string newName)
            {
                // a source with a relationship id is in another workbook
                foreach (System.Xml.XmlAttribute sheet in cache.SelectNodes("//*[local-name()='worksheetSource' or local-name()='rangeSet'][not(@*[local-name()='id'])]/@sheet"))
                {
                    if (string.Equals(sheet.Value, oldName, StringComparison.OrdinalIgnoreCase))
                    {
                        sheet.Value = newName;
                    }
                }
            }

            private static System.Reflection.FieldInfo Field(Type owner, string name)
            {
                System.Reflection.FieldInfo field = owner.GetField(name, Members);
                if (field == null)
                {
                    throw Unsupported(owner.Name + "." + name);
                }
                return field;
            }

            private static InvalidOperationException Unsupported(string member)
            {
                return new InvalidOperationException("This EPPlus version can't rename a worksheet (" + member + " not found).");
            }
        }

        /// <summary>Renames the worksheet and updates the formulas, charts and other parts that refer to it (KI-76).</summary>
        internal static void RenameSheet(ExcelWorksheet ws, string newName)
        {
            SheetRenamer.Resolve().Rename(ws, newName);
        }

        private static readonly string[] FormulaErrors = { "#REF!", "#NULL!", "#DIV/0!", "#VALUE!", "#NUM!" };

        /// <summary>
        /// The formula with every reference to the worksheet oldName pointing to newName, quoted. Names are compared
        /// without case, as Excel does. Text in double quotes, other workbooks ([1]Data!A1, '[Book.xlsx]Data'!A1) and
        /// table columns (Table1[Data!]) are left alone. Both ends of a 3D reference (Jan:Mar!A1) are updated.
        /// </summary>
        internal static string RenameSheetInFormula(string formula, string oldName, string newName)
        {
            if (string.IsNullOrEmpty(formula) || formula.IndexOf('!') < 0)
            {
                return formula;
            }
            var result = new System.Text.StringBuilder();
            int copied = 0;
            int i = 0;
            while (i < formula.Length)
            {
                char c = formula[i];
                int start = i;
                string sheets = null; // the sheet, or first:last, in front of a !
                if (c == '"' || c == '\'')
                {
                    i = SkipQuoted(formula, i);
                    if (c == '\'' && i < formula.Length && formula[i] == '!')
                    {
                        sheets = formula.Substring(start + 1, i - start - 2).Replace("''", "'");
                    }
                }
                else if (c == '[')
                {
                    i = SkipBrackets(formula, i);
                }
                else if (c == '#')
                {
                    string error = Array.Find(FormulaErrors, e => string.CompareOrdinal(formula, start, e, 0, e.Length) == 0);
                    i += error == null ? 1 : error.Length;
                }
                else if (IsNameChar(c))
                {
                    i = SkipName(formula, i);
                    if (i < formula.Length && formula[i] == ':' && StartsSheetRange(formula, start, i))
                    {
                        int end = SkipName(formula, i + 1);
                        if (end > i + 1 && end < formula.Length && formula[end] == '!')
                        {
                            i = end;
                        }
                    }
                    if (i < formula.Length && formula[i] == '!')
                    {
                        sheets = formula.Substring(start, i - start);
                    }
                }
                else
                {
                    i++;
                }

                bool otherWorkbook = start > 0 && formula[start - 1] == ']';
                if (sheets == null || otherWorkbook || sheets.IndexOf('[') >= 0)
                {
                    continue;
                }
                string[] ends = sheets.Split(':');
                bool found = false;
                for (int e = 0; e < ends.Length; e++)
                {
                    if (string.Equals(ends[e], oldName, StringComparison.OrdinalIgnoreCase))
                    {
                        ends[e] = newName;
                        found = true;
                    }
                }
                if (found)
                {
                    result.Append(formula, copied, start - copied).Append('\'').Append(string.Join(":", ends).Replace("'", "''")).Append('\'');
                    copied = i;
                }
            }
            return copied == 0 ? formula : result.Append(formula, copied, formula.Length - copied).ToString();
        }

        /// <summary>The position after the quoted text that starts at i. A doubled quote is part of the text.</summary>
        private static int SkipQuoted(string formula, int i)
        {
            char quote = formula[i++];
            while (i < formula.Length)
            {
                if (formula[i++] != quote)
                {
                    continue;
                }
                if (i >= formula.Length || formula[i] != quote)
                {
                    return i;
                }
                i++;
            }
            return i;
        }

        /// <summary>The position after the brackets that open at i. An apostrophe escapes the next character.</summary>
        private static int SkipBrackets(string formula, int i)
        {
            int depth = 0;
            for (; i < formula.Length; i++)
            {
                if (formula[i] == '\'')
                {
                    i++;
                }
                else if (formula[i] == '[')
                {
                    depth++;
                }
                else if (formula[i] == ']' && --depth == 0)
                {
                    return i + 1;
                }
            }
            return formula.Length;
        }

        private static int SkipName(string formula, int i)
        {
            while (i < formula.Length && IsNameChar(formula[i]))
            {
                i++;
            }
            return i;
        }

        private static bool IsNameChar(char c)
        {
            return char.IsLetterOrDigit(c) || c == '_' || c == '.' || c == '\\' || c > 127;
        }

        /// <summary>
        /// Whether the colon after this word can join two sheets, as in Jan:Mar!A1, and not two cells, as in
        /// Data!A1:Data!B2. Excel quotes a sheet name that looks like a cell.
        /// </summary>
        private static bool StartsSheetRange(string formula, int start, int end)
        {
            if (start > 0 && (formula[start - 1] == '!' || formula[start - 1] == '$'))
            {
                return false;
            }
            int letters = start;
            while (letters < end && ((formula[letters] >= 'A' && formula[letters] <= 'Z') || (formula[letters] >= 'a' && formula[letters] <= 'z')))
            {
                letters++;
            }
            int digits = letters;
            while (digits < end && formula[digits] >= '0' && formula[digits] <= '9')
            {
                digits++;
            }
            bool cell = digits == end && digits > letters && letters - start <= 3;
            return !cell;
        }

        /// <summary>
        /// Checks that the EPPlus internal members needed by <see cref="RebuildCommentDrawingIndex"/> are
        /// present before rows or columns are inserted or deleted on a sheet that has comments, so an
        /// incompatible EPPlus build fails without changing the sheet (KI-77).
        /// </summary>
        internal static void ValidateCommentDrawingIndex(ExcelWorksheet ws)
        {
            if (ws.Comments.Count == 0)
            {
                return;
            }
            CommentDrawingIndex.Resolve();
        }

        /// <summary>
        /// Re-keys the worksheet's comment VML drawing index from each shape's current cell id after rows
        /// or columns are inserted or deleted (KI-77). Does nothing when the sheet has no comments.
        /// </summary>
        internal static void RebuildCommentDrawingIndex(ExcelWorksheet ws)
        {
            if (ws.Comments.Count == 0)
            {
                return;
            }
            CommentDrawingIndex.Resolve().Rebuild(ws);
        }

        public static void SyncPictureShapes(ExcelWorksheet ws)
        {
            if (ws.Drawings.Count == 0)
            {
                return;
            }
            System.Xml.XmlDocument doc = ws.Drawings.DrawingXml;
            var ns = new System.Xml.XmlNamespaceManager(doc.NameTable);
            ns.AddNamespace("xdr", "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing");
            ns.AddNamespace("a", "http://schemas.openxmlformats.org/drawingml/2006/main");
            foreach (System.Xml.XmlNode anchor in doc.SelectNodes("/xdr:wsDr/xdr:twoCellAnchor[xdr:pic]", ns))
            {
                var off = anchor.SelectSingleNode("xdr:pic/xdr:spPr/a:xfrm/a:off", ns) as System.Xml.XmlElement;
                var ext = anchor.SelectSingleNode("xdr:pic/xdr:spPr/a:xfrm/a:ext", ns) as System.Xml.XmlElement;
                System.Xml.XmlNode from = anchor.SelectSingleNode("xdr:from", ns), to = anchor.SelectSingleNode("xdr:to", ns);
                if (off == null || ext == null || from == null || to == null) // coverage: defensive, EPPlus always writes them
                {
                    continue;
                }
                long x = ColumnLeftEmu(ws, AnchorPart(from, "xdr:col", ns)) + AnchorPart(from, "xdr:colOff", ns);
                long y = RowTopEmu(ws, AnchorPart(from, "xdr:row", ns)) + AnchorPart(from, "xdr:rowOff", ns);
                long x2 = ColumnLeftEmu(ws, AnchorPart(to, "xdr:col", ns)) + AnchorPart(to, "xdr:colOff", ns);
                long y2 = RowTopEmu(ws, AnchorPart(to, "xdr:row", ns)) + AnchorPart(to, "xdr:rowOff", ns);
                off.SetAttribute("x", x.ToString(CultureInfo.InvariantCulture));
                off.SetAttribute("y", y.ToString(CultureInfo.InvariantCulture));
                ext.SetAttribute("cx", Math.Max(0, x2 - x).ToString(CultureInfo.InvariantCulture));
                ext.SetAttribute("cy", Math.Max(0, y2 - y).ToString(CultureInfo.InvariantCulture));
            }
        }

        private static int AnchorPart(System.Xml.XmlNode marker, string name, System.Xml.XmlNamespaceManager ns)
        {
            var node = marker.SelectSingleNode(name, ns);
            int value;
            return node != null && int.TryParse(node.InnerText, NumberStyles.Integer, CultureInfo.InvariantCulture, out value) ? value : 0;
        }

        private const long EmuPerPixel = 9525;
        private const long EmuPerPoint = 12700;

        /// <summary>Left edge of a 0-based column, in EMU: the widths of the columns before it, as Excel
        /// turns a width in characters into pixels (Calibri 11, 7 pixels per character).</summary>
        private static long ColumnLeftEmu(ExcelWorksheet ws, int column)
        {
            long pixels = 0;
            for (int c = 1; c <= column; c++)
            {
                var col = ws.Column(c);
                double width = col.Hidden ? 0 : col.Width;
                pixels += (long)Math.Truncate((256 * width + Math.Truncate(128.0 / 7)) / 256 * 7);
            }
            return pixels * EmuPerPixel;
        }

        /// <summary>Top edge of a 0-based row, in EMU: the heights of the rows before it.</summary>
        private static long RowTopEmu(ExcelWorksheet ws, int row)
        {
            double points = 0;
            for (int r = 1; r <= row; r++)
            {
                var excelRow = ws.Row(r);
                points += excelRow.Hidden ? 0 : excelRow.Height;
            }
            return (long)Math.Round(points * EmuPerPoint);
        }

        /// <summary>
        /// An image for EPPlus to keep, from untrusted picture bytes. Only the picture header is read,
        /// so a corrupt or oversized picture is rejected before its pixels are decoded. Accepts PNG,
        /// JPEG, GIF and BMP up to 40 megapixels; anything else throws ArgumentException(paramName).
        /// GDI+ needs the stream for as long as the image lives, so the stream is left open and goes
        /// away with the image.
        /// </summary>
        public static Image ImageFromBytes(byte[] bytes, string paramName)
        {
            Image image;
            try
            {
                // The third argument is false: read the header without decoding every pixel.
                image = Image.FromStream(new MemoryStream(bytes), false, false);
            }
            catch (ArgumentException)
            {
                throw new ArgumentException("The image is not a valid picture.", paramName);
            }
            catch (OutOfMemoryException)
            {
                // GDI+ reports "not enough memory" for some malformed pictures.
                throw new ArgumentException("The image is not a valid picture.", paramName);
            }
            catch (ExternalException)
            {
                throw new ArgumentException("The image is not a valid picture.", paramName);
            }

            Guid format = image.RawFormat.Guid;
            if (format != ImageFormat.Png.Guid && format != ImageFormat.Jpeg.Guid
                && format != ImageFormat.Gif.Guid && format != ImageFormat.Bmp.Guid)
            {
                image.Dispose();
                throw new ArgumentException("The image must be PNG, JPEG, GIF or BMP.", paramName);
            }

            if ((long)image.Width * image.Height > 40000000)
            {
                image.Dispose();
                throw new ArgumentException("The image is larger than 40 megapixels.", paramName);
            }

            return image;
        }

        /// <summary>
        /// True when a worksheet other than ws is visible.
        /// </summary>
        public static bool HasOtherVisibleSheet(ExcelWorksheet ws)
        {
            foreach (ExcelWorksheet other in ws.Workbook.Worksheets)
            {
                if (other != ws && other.Hidden == eWorkSheetHidden.Visible)
                {
                    return true;
                }
            }
            return false;
        }

        /// <summary>
        /// Split a raw OOXML header or footer string into its left (&amp;L), center (&amp;C) and
        /// right (&amp;R) sections without losing empty sections, quoted font names or escaped &amp;&amp;.
        /// </summary>
        public static void SplitHeaderFooterSections(string text, out string left, out string center, out string right)
        {
            if (string.IsNullOrEmpty(text))
            {
                left = "";
                center = "";
                right = "";
                return;
            }

            var sbLeft = new System.Text.StringBuilder();
            var sbCenter = new System.Text.StringBuilder();
            var sbRight = new System.Text.StringBuilder();
            System.Text.StringBuilder current = sbCenter;

            int i = 0;
            while (i < text.Length)
            {
                if (text[i] != '&')
                {
                    current.Append(text[i]);
                    i++;
                }
                else if (i + 1 >= text.Length)
                {
                    current.Append('&');
                    i++;
                }
                else
                {
                    char next = text[i + 1];
                    switch (next)
                    {
                        case 'L':
                            current = sbLeft;
                            i += 2;
                            break;
                        case 'C':
                            current = sbCenter;
                            i += 2;
                            break;
                        case 'R':
                            current = sbRight;
                            i += 2;
                            break;
                        case '"':
                            int closeQuote = text.IndexOf('"', i + 2);
                            if (closeQuote < 0)
                            {
                                current.Append(text, i, text.Length - i);
                                i = text.Length;
                            }
                            else
                            {
                                current.Append(text, i, closeQuote - i + 1);
                                i = closeQuote + 1;
                            }
                            break;
                        default:
                            current.Append('&').Append(next);
                            i += 2;
                            break;
                    }
                }
            }

            left = sbLeft.ToString();
            center = sbCenter.ToString();
            right = sbRight.ToString();
        }

        private static System.Xml.XmlElement WorkbookProtectionNode(ExcelWorkbook wb)
        {
            System.Xml.XmlElement root = wb.WorkbookXml.DocumentElement;
            foreach (System.Xml.XmlNode node in root.ChildNodes)
            {
                if (node.LocalName == "workbookProtection" && node.NamespaceURI == root.NamespaceURI)
                {
                    return (System.Xml.XmlElement)node;
                }
            }
            return null;
        }

        /// <summary>
        /// The workbook's password hash (the workbookPassword attribute), or null when it has none.
        /// </summary>
        public static string WorkbookPasswordHash(ExcelWorkbook wb)
        {
            System.Xml.XmlElement node = WorkbookProtectionNode(wb);
            return node != null && node.HasAttribute("workbookPassword") ? node.GetAttribute("workbookPassword") : null;
        }

        /// <summary>
        /// Puts back a password hash read with WorkbookPasswordHash. The workbookProtection element
        /// must exist, which it does once a lock is set.
        /// </summary>
        public static void SetWorkbookPasswordHash(ExcelWorkbook wb, string hash)
        {
            WorkbookProtectionNode(wb).SetAttribute("workbookPassword", hash);
        }

        private static readonly string[] SheetProtectionPasswordAttributes =
        {
            "password", "algorithmName", "hashValue", "saltValue", "spinCount"
        };

        private static System.Xml.XmlElement SheetProtectionNode(ExcelWorksheet ws)
        {
            System.Xml.XmlElement root = ws.WorksheetXml.DocumentElement;
            foreach (System.Xml.XmlNode node in root.ChildNodes)
            {
                if (node.LocalName == "sheetProtection" && node.NamespaceURI == root.NamespaceURI)
                {
                    return (System.Xml.XmlElement)node;
                }
            }
            return null;
        }

        /// <summary>
        /// Removes any existing sheetProtection element from ws and returns its password attributes
        /// (legacy password hash or modern algorithmName/hashValue/saltValue/spinCount), or null
        /// when the sheet had none.
        /// </summary>
        public static Dictionary<string, string> ClearSheetProtection(ExcelWorksheet ws)
        {
            System.Xml.XmlElement node = SheetProtectionNode(ws);
            if (node == null)
            {
                return null;
            }

            Dictionary<string, string> kept = null;
            foreach (string attr in SheetProtectionPasswordAttributes)
            {
                if (node.HasAttribute(attr))
                {
                    if (kept == null)
                    {
                        kept = new Dictionary<string, string>();
                    }
                    kept[attr] = node.GetAttribute(attr);
                }
            }

            node.ParentNode.RemoveChild(node);
            return kept;
        }

        /// <summary>
        /// Puts back password attributes read with ClearSheetProtection. The sheetProtection element
        /// must exist, which it does once IsProtected is set to true.
        /// </summary>
        public static void RestoreSheetPasswordAttributes(ExcelWorksheet ws, Dictionary<string, string> attributes)
        {
            if (attributes == null || attributes.Count == 0)
            {
                return;
            }
            System.Xml.XmlElement node = SheetProtectionNode(ws);
            if (node == null)
            {
                return;
            }
            foreach (KeyValuePair<string, string> kv in attributes)
            {
                node.SetAttribute(kv.Key, kv.Value);
            }
        }

        public static byte[] ImageToByteArray(Image imageIn)
        {
            if (imageIn == null)
            {
                return new byte[0];
            }

            using (var ms = new MemoryStream())
            {
                System.Drawing.Imaging.ImageFormat format = System.Drawing.Imaging.ImageFormat.Png;
                try
                {
                    var raw = imageIn.RawFormat;
                    if (raw != null && raw.Guid != System.Drawing.Imaging.ImageFormat.MemoryBmp.Guid)
                    {
                        format = raw;
                    }
                }
                catch // coverage: defensive, RawFormat of a valid image does not throw
                {
                }

                try
                {
                    imageIn.Save(ms, format);
                }
                catch // coverage: defensive, EPPlus can only load images it can re-encode in their own format; reachable on Windows GDI+ only
                {
                    try
                    {
                        ms.SetLength(0);
                        imageIn.Save(ms, System.Drawing.Imaging.ImageFormat.Png);
                    }
                    catch // coverage: defensive, saving as PNG failed too
                    {
                        return new byte[0];
                    }
                }

                return ms.ToArray();
            }
        }
        public static DataTable ConvertArrayListToDataTable(IList<IRecord> arrayList)
        {
            DataTable dt = new DataTable();

            if (arrayList.Count != 0)
            {
                dt = ConvertObjectToDataTableSchema(arrayList[0]);


                FillData(arrayList, dt);
            }

            return dt;
        }

        /// <summary>
        /// Reset the record list, convert it to a DataTable and drop the platform-generated
        /// columns (OptimizedAttributes / OriginalKey). Returns null when the list is empty.
        /// </summary>
        public static DataTable RecordListToDataTable(RecordList rl)
        {
            rl.Reset();
            if (rl.Data.Count == 0)
            {
                return null;
            }

            DataTable dt = ConvertArrayListToDataTable(rl.Data);
            if (dt.Columns.Contains("OptimizedAttributes")) dt.Columns.Remove("OptimizedAttributes");
            if (dt.Columns.Contains("OriginalKey")) dt.Columns.Remove("OriginalKey");
            return dt;
        }

        /// <summary>
        /// The object whose fields are the columns of one list item. A record (an entity or aggregate
        /// row, a List of a Record) wraps its structure in its first field; in OutSystems 11 a List of
        /// a Structure holds the structures themselves.
        /// </summary>
        internal static object RowSource(object item)
        {
            string typeName = item.GetType().Name;
            if (typeName.StartsWith("RC", StringComparison.Ordinal) && typeName.EndsWith("Record", StringComparison.Ordinal))
            {
                FieldInfo[] fields = item.GetType().GetFields();
                if (fields.Length > 0)
                {
                    return fields[0].GetValue(item);
                }
            }
            return item;
        }

        public static DataTable ConvertObjectToDataTableSchema(Object o)
        {
            DataTable dt = new DataTable();
            foreach (FieldInfo field in RowSource(o).GetType().GetFields()) // columns/fields
            {
                DataColumn dc = new DataColumn(field.Name);
                dc.DataType = field.FieldType;
                dt.Columns.Add(dc);
            }
            return dt;
        }

        private static void FillData(IList<IRecord> arrayList, DataTable dt)
        {
            foreach (Object o in arrayList)
            {
                DataRow dr = dt.NewRow();
                object row = RowSource(o);

                DateTime nullDate = new DateTime(1901, 01, 01);
                DateTime d = DateTime.MinValue;

                foreach (FieldInfo field in row.GetType().GetFields()) // columns/fields
                {
                    if (field.FieldType == typeof(System.DateTime))
                    {
                        d = Convert.ToDateTime(field.GetValue(row));
                        if (d.CompareTo(nullDate) >= 1) dr[field.Name] = field.GetValue(row);
                    }
                    else
                        dr[field.Name] = field.GetValue(row);
                }
                dt.Rows.Add(dr);
            }
        }

        /// <summary>
        /// Converts a hex colour to a Color. Accepted: #RGB (each digit doubled, so #F00 is #FF0000),
        /// #RRGGBB (opaque) and #AARRGGBB, with or without the #, in any case. Anything else
        /// (another length, text that is not hex, a colour name, null) gives white instead of an error.
        /// </summary>
        public static Color ConvertFromColorCode(string colorCode)
        {
            try
            {
                string hex = colorCode.Replace("#", "").Trim();

                for (int i = 0; i < hex.Length; i++)
                {
                    if (!Uri.IsHexDigit(hex[i]))
                    {
                        return Color.White;
                    }
                }

                if (hex.Length == 3)
                {
                    hex = new string(new char[] { hex[0], hex[0], hex[1], hex[1], hex[2], hex[2] });
                }

                if (hex.Length != 6 && hex.Length != 8)
                {
                    return Color.White;
                }

                int argb = unchecked((int)uint.Parse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture));

                if (hex.Length == 6)
                {
                    argb = unchecked((int)((uint)argb | 0xFF000000));
                }

                return Color.FromArgb(argb);
            }
            catch
            {
                // Assume white is the default color (instead of giving an error)
                return Color.White;
            }
        }

        private enum CompoundKind { Unknown, EncryptedOoxml, LegacyXls }

        /// <summary>
        /// Reads the stream names in the directory of an OLE compound file (signature already checked).
        /// An encrypted OOXML package has the streams "EncryptionInfo" and "EncryptedPackage"; a legacy
        /// .xls has "Workbook" (BIFF8) or "Book" (BIFF5). Anything that cannot be read with certainty
        /// (damaged header, a sector outside the buffer, a loop, no known stream) is Unknown, and the
        /// caller then behaves as it always did. Every read is checked against the buffer length.
        /// </summary>
        private static CompoundKind ClassifyCompoundFile(byte[] b)
        {
            try
            {
                if (b == null || b.Length < 512)
                {
                    return CompoundKind.Unknown;
                }
                int shift = b[0x1E] | (b[0x1F] << 8);
                if (shift != 9 && shift != 12)
                {
                    return CompoundKind.Unknown;
                }
                int sectorSize = 1 << shift;
                int entriesPerSector = sectorSize / 4;
                long headerSize = sectorSize;       // the header occupies the first sector (512 or 4096 bytes)
                if (b.Length < headerSize)
                {
                    return CompoundKind.Unknown;
                }

                uint fatCount = ReadUInt32(b, 0x2C);
                uint dirStart = ReadUInt32(b, 0x30);
                uint difatStart = ReadUInt32(b, 0x44);
                uint difatCount = ReadUInt32(b, 0x48);
                long maxSectors = (b.Length - headerSize) / sectorSize;
                if (fatCount == 0 || fatCount > maxSectors || difatCount > maxSectors)
                {
                    return CompoundKind.Unknown;
                }

                // locations of the FAT sectors: the first 109 are in the header, the rest in the DIFAT chain
                List<uint> fat = new List<uint>();
                for (int i = 0; i < 109 && fat.Count < fatCount; i++)
                {
                    fat.Add(ReadUInt32(b, 0x4C + 4 * i));
                }
                uint difat = difatStart;
                for (uint d = 0; d < difatCount && fat.Count < fatCount; d++)
                {
                    long offset = SectorOffset(difat, sectorSize, b.Length);
                    if (offset < 0)
                    {
                        return CompoundKind.Unknown;
                    }
                    for (int i = 0; i < entriesPerSector - 1 && fat.Count < fatCount; i++)
                    {
                        fat.Add(ReadUInt32(b, (int)offset + 4 * i));
                    }
                    difat = ReadUInt32(b, (int)offset + 4 * (entriesPerSector - 1));
                }
                if (fat.Count < fatCount)
                {
                    return CompoundKind.Unknown;
                }

                bool encryptionInfo = false, encryptedPackage = false, workbook = false, otherOffice = false;
                uint sector = dirStart;
                for (long hops = 0; hops <= maxSectors; hops++)
                {
                    long offset = SectorOffset(sector, sectorSize, b.Length);
                    if (offset < 0)
                    {
                        // end of the chain, or a sector outside the buffer
                        break;
                    }
                    for (int entry = 0; entry < sectorSize / 128; entry++)
                    {
                        int e = (int)offset + entry * 128;
                        int nameBytes = b[e + 0x40] | (b[e + 0x41] << 8);
                        byte type = b[e + 0x42];
                        if (type != 2 || nameBytes < 4 || nameBytes > 64 || (nameBytes & 1) != 0)
                        {
                            continue;
                        }
                        string name = System.Text.Encoding.Unicode.GetString(b, e, nameBytes - 2);
                        // stream names compare without case, as the compound-file format specifies
                        if (string.Equals(name, "EncryptionInfo", StringComparison.OrdinalIgnoreCase)) encryptionInfo = true;
                        else if (string.Equals(name, "EncryptedPackage", StringComparison.OrdinalIgnoreCase)) encryptedPackage = true;
                        else if (string.Equals(name, "Workbook", StringComparison.OrdinalIgnoreCase) || string.Equals(name, "Book", StringComparison.OrdinalIgnoreCase)) workbook = true;
                        else if (string.Equals(name, "WordDocument", StringComparison.OrdinalIgnoreCase) || string.Equals(name, "PowerPoint Document", StringComparison.OrdinalIgnoreCase)) otherOffice = true;
                    }

                    // next sector of the directory chain, from the FAT
                    uint fatIndex = sector / (uint)entriesPerSector;
                    if (fatIndex >= fat.Count)
                    {
                        return CompoundKind.Unknown;
                    }
                    long fatOffset = SectorOffset(fat[(int)fatIndex], sectorSize, b.Length);
                    if (fatOffset < 0)
                    {
                        return CompoundKind.Unknown;
                    }
                    sector = ReadUInt32(b, (int)fatOffset + 4 * (int)(sector % (uint)entriesPerSector));
                    if (sector >= 0xFFFFFFFA)
                    {
                        break;      // end of chain (or a special marker)
                    }
                    if (hops == maxSectors)
                    {
                        return CompoundKind.Unknown;    // a chain longer than the file: a loop
                    }
                }

                if (encryptionInfo || encryptedPackage)
                {
                    return CompoundKind.EncryptedOoxml;
                }
                // a Word or PowerPoint file can hold an embedded Workbook stream: that is not an .xls
                return workbook && !otherOffice ? CompoundKind.LegacyXls : CompoundKind.Unknown;
            }
            catch (Exception)
            {
                return CompoundKind.Unknown;
            }
        }

        /// <summary>The byte offset of a compound-file sector, or -1 when the sector is a marker or does not fit inside the buffer.</summary>
        private static long SectorOffset(uint sector, int sectorSize, int length)
        {
            if (sector >= 0xFFFFFFFA)
            {
                return -1;
            }
            long offset = ((long)sector + 1) * sectorSize;
            return offset + sectorSize <= length ? offset : -1;
        }

        private static uint ReadUInt32(byte[] b, int offset)
        {
            return (uint)(b[offset] | (b[offset + 1] << 8) | (b[offset + 2] << 16) | (b[offset + 3] << 24));
        }

        /// <summary>
        /// A new EPPlus package that counts worksheets from 1, as every action documents. EPPlus reads the
        /// appSetting EPPlus:ExcelPackage.Compatibility.IsWorksheets1Based when it creates a package, so a
        /// module whose web.config sets it to false would otherwise count from 0: opening threw
        /// "Worksheet position out of range." and the actions that take a worksheet index used the next sheet.
        /// The setting survives ExcelPackage.Load, including the reload in Workbook_GetBinaryData.
        /// </summary>
        internal static ExcelPackage NewPackage()
        {
            if (!epplusChecked)
            {
                EnsureShippedEPPlus(typeof(ExcelPackage).Assembly.GetName(), ReferencedEPPlus());
                epplusChecked = true;
            }
            ExcelPackage p = new ExcelPackage();
            p.Compatibility.IsWorksheets1Based = true;
            return p;
        }

        private static bool epplusChecked;

        /// <summary>The EPPlus this extension was compiled against, or null if the reference can't be read.</summary>
        private static System.Reflection.AssemblyName ReferencedEPPlus()
        {
            foreach (System.Reflection.AssemblyName name in typeof(Util).Assembly.GetReferencedAssemblies())
            {
                if (string.Equals(name.Name, "EPPlus", StringComparison.OrdinalIgnoreCase))
                {
                    return name;
                }
            }
            return null;
        }

        /// <summary>
        /// Throws when the EPPlus that is loaded is not the one this extension ships. When another extension in the
        /// same module ships its own EPPlus.dll, the module can end up running on that one instead: newer EPPlus
        /// versions count worksheets from 0 and change methods, so actions failed with errors such as
        /// "Worksheet position out of range." that don't point at the cause.
        /// </summary>
        internal static void EnsureShippedEPPlus(System.Reflection.AssemblyName loaded, System.Reflection.AssemblyName shipped)
        {
            if (loaded == null || shipped == null)
            {
                return;
            }
            bool sameVersion = loaded.Version == null || shipped.Version == null || loaded.Version.Equals(shipped.Version);
            byte[] loadedKey = loaded.GetPublicKeyToken() ?? new byte[0];
            byte[] shippedKey = shipped.GetPublicKeyToken() ?? new byte[0];
            bool sameKey = loadedKey.Length == shippedKey.Length && System.Linq.Enumerable.SequenceEqual(loadedKey, shippedKey);
            if (sameVersion && sameKey)
            {
                return;
            }
            throw new InvalidOperationException("Advanced Excel is running on a different EPPlus.dll (version " + loaded.Version
                + ") than the one it ships with. Another extension in this module probably includes its own EPPlus.dll. "
                + "Use the extensions that need different EPPlus versions from separate modules.");
        }

        /// <summary>
        /// True when the loaded package is saved as Strict Open XML Spreadsheet: its relationship to the workbook
        /// uses the Strict namespace. EPPlus 4.5 doesn't read that format and loads such a workbook with no
        /// worksheets. Read from the loaded package, so an encrypted workbook is already decrypted here.
        /// </summary>
        internal static bool IsStrictOpenXml(ExcelPackage package)
        {
            System.Reflection.MethodInfo byType = package.Package.GetType().GetMethod("GetRelationshipsByType",
                System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.NonPublic);
            var found = byType == null ? null : byType.Invoke(package.Package,
                new object[] { "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument" }) as System.Collections.IEnumerable;
            return found != null && found.GetEnumerator().MoveNext();
        }

        /// <summary>
        /// When the input starts with the zip signature PK (0x50 0x4B), verify that the archive
        /// is a complete zip package by reading its central directory and streaming every entry to
        /// the end. An old .xls compound file is rejected with a message saying only .xlsx is supported;
        /// other non-zip inputs (such as encrypted OLE compound workbooks) are untouched.
        /// Archives with more than <see cref="MaxZipEntries"/> entries, or that unpack to more than
        /// <see cref="MaxUncompressedBytes"/>, are rejected before EPPlus parses them.
        /// Residual risk (accepted): an encrypted workbook is an OLE compound document, not a zip,
        /// so these caps cannot be applied to it; EPPlus decrypts and unpacks it inside Load.
        /// </summary>
        internal static void EnsureCompleteZipPackage(byte[] bytes, string paramName)
        {
            if (bytes == null || bytes.Length == 0)
            {
                return;
            }
            if (bytes.Length < 2 || bytes[0] != 0x50 || bytes[1] != 0x4B)
            {
                // An encrypted workbook is an OLE compound file (D0 CF 11 E0 A1 B1 1A E1); EPPlus decrypts it.
                // Anything else is not a workbook, and EPPlus would answer with a message about passwords.
                bool compoundFile = bytes.Length >= 8 && bytes[0] == 0xD0 && bytes[1] == 0xCF && bytes[2] == 0x11 && bytes[3] == 0xE0
                    && bytes[4] == 0xA1 && bytes[5] == 0xB1 && bytes[6] == 0x1A && bytes[7] == 0xE1;
                if (compoundFile)
                {
                    // An old .xls is a compound file too; tell it apart from an encrypted .xlsx by its directory.
                    if (ClassifyCompoundFile(bytes) == CompoundKind.LegacyXls)
                    {
                        throw new ArgumentException("The file is an old .xls workbook. Only .xlsx is supported.", paramName);
                    }
                    return;
                }
                throw new ArgumentException("The file is not an .xlsx workbook.", paramName);
            }

            try
            {
                using (var ms = new MemoryStream(bytes, false))
                using (var zip = new System.IO.Compression.ZipArchive(ms, System.IO.Compression.ZipArchiveMode.Read))
                {
                    if (zip.Entries.Count == 0)
                    {
                        throw new InvalidDataException("Empty zip archive.");
                    }
                    if (zip.Entries.Count > MaxZipEntries)
                    {
                        throw new WorkbookLimitException("The workbook has more than 10000 parts, which Advanced Excel does not open.");
                    }
                    byte[] buffer = new byte[8192];
                    long archiveTotal = 0;
                    foreach (var entry in zip.Entries)
                    {
                        long expected = entry.Length;
                        if (expected > MaxUncompressedBytes)
                        {
                            // do not spend the CPU decompressing an entry we already know is too big
                            throw new WorkbookLimitException("The workbook unpacks to more than 500 MB, which Advanced Excel does not open.");
                        }
                        long total = 0;
                        using (var s = entry.Open())
                        {
                            int n;
                            while ((n = s.Read(buffer, 0, buffer.Length)) > 0)
                            {
                                total += n;
                                archiveTotal += n;
                                if (archiveTotal > MaxUncompressedBytes)
                                {
                                    // stop reading as soon as the cap is passed
                                    throw new WorkbookLimitException("The workbook unpacks to more than 500 MB, which Advanced Excel does not open.");
                                }
                            }
                        }
                        if (total != expected)
                        {
                            throw new InvalidDataException("Truncated zip entry.");
                        }
                    }
                }
            }
            catch (WorkbookLimitException ex)
            {
                // a limit is a decision, not damage: keep its message and its parameter name
                throw new ArgumentException(ex.Message, paramName);
            }
            catch (Exception)
            {
                throw new ArgumentException("The file is not a complete .xlsx workbook: it is damaged or was cut off.", paramName);
            }
        }

        /// <summary>
        /// Carries a size or entry-count limit out of EnsureCompleteZipPackage and
        /// EnsureStylesPartDefaults, so the catch-alls that turn damaged archives into the
        /// generic "damaged or was cut off" message rethrow these errors unchanged.
        /// </summary>
        private sealed class WorkbookLimitException : Exception
        {
            internal WorkbookLimitException(string message) : base(message) { }
        }

        /// <summary>
        /// Workbooks saved without required style lists (fonts, fills, borders, cellStyleXfs, cellXfs) or
        /// without a &lt;dxfs&gt; element (e.g. an empty &lt;styleSheet/&gt; part or files from minimal generators) make
        /// EPPlus throw a NullReferenceException when cells or conditional formats are written and saved.
        /// Inject any missing lists with Excel's defaults in CT_Stylesheet schema order, preserving the
        /// root element's namespace prefix. Returns the original bytes unchanged when all lists exist,
        /// the input isn't an xlsx package, or anything goes wrong (opening must never be blocked by this),
        /// except that a styles part larger than <see cref="MaxStylesBytes"/> is rejected.
        /// </summary>
        /// <param name="bytes">The workbook bytes.</param>
        /// <param name="paramName">The calling action's parameter name, used in the error for an oversized styles part.</param>
        internal static byte[] EnsureStylesPartDefaults(byte[] bytes, string paramName)
        {
            if (bytes == null || bytes.Length < 4 || bytes[0] != 0x50 || bytes[1] != 0x4B)
            {
                return bytes;
            }

            try
            {
                using (var srcMs = new MemoryStream(bytes, false))
                using (var srcZip = new System.IO.Compression.ZipArchive(srcMs, System.IO.Compression.ZipArchiveMode.Read))
                {
                    var stylesEntry = srcZip.GetEntry("xl/styles.xml");
                    if (stylesEntry == null)
                    {
                        return bytes;
                    }
                    string xml = ReadStylesPart(stylesEntry);
                    string patched = EnsureStylesPartLists(xml);
                    if (patched == xml)
                    {
                        return bytes;
                    }

                    using (var dstMs = new MemoryStream())
                    {
                        using (var dstZip = new System.IO.Compression.ZipArchive(dstMs, System.IO.Compression.ZipArchiveMode.Create, true))
                        {
                            foreach (var entry in srcZip.Entries)
                            {
                                var newEntry = dstZip.CreateEntry(entry.FullName, System.IO.Compression.CompressionLevel.Optimal);
                                newEntry.LastWriteTime = entry.LastWriteTime;
                                if (entry.FullName == "xl/styles.xml")
                                {
                                    using (var w = new StreamWriter(newEntry.Open(), new System.Text.UTF8Encoding(false)))
                                    {
                                        w.Write(patched);
                                    }
                                }
                                else
                                {
                                    using (var srcStream = entry.Open())
                                    using (var dstStream = newEntry.Open())
                                    {
                                        srcStream.CopyTo(dstStream);
                                    }
                                }
                            }
                        }
                        return dstMs.ToArray();
                    }
                }
            }
            catch (WorkbookLimitException ex)
            {
                // a limit is a decision, not damage: keep its message and its parameter name
                throw new ArgumentException(ex.Message, paramName);
            }
            catch
            {
                return bytes;
            }
        }

        /// <summary>
        /// Reads xl/styles.xml, counting characters as they arrive instead of trusting the zip entry's
        /// declared length, and stops as soon as the part is larger than <see cref="MaxStylesBytes"/>.
        /// </summary>
        private static string ReadStylesPart(System.IO.Compression.ZipArchiveEntry stylesEntry)
        {
            char[] chunk = new char[8192];
            long totalChars = 0;
            var text = new System.Text.StringBuilder();
            using (var r = new StreamReader(stylesEntry.Open()))
            {
                int n;
                while ((n = r.Read(chunk, 0, chunk.Length)) > 0)
                {
                    totalChars += n;
                    if (totalChars > MaxStylesBytes)
                    {
                        throw new WorkbookLimitException("The workbook's styles part is larger than 32 MB, which Advanced Excel does not open.");
                    }
                    text.Append(chunk, 0, n);
                }
            }
            return text.ToString();
        }

        private static readonly string[] StyleSheetSchemaOrder = {
            "numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs",
            "cellStyles", "dxfs", "tableStyles", "colors", "extLst"
        };

        private static readonly string[] RequiredStyleLists = {
            "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "dxfs"
        };

        /// <summary>
        /// Ensure xl/styles.xml contains fonts, fills, borders, cellStyleXfs, cellXfs and dxfs in
        /// CT_Stylesheet sequence, using the root styleSheet element's namespace and prefix.
        /// </summary>
        private static string EnsureStylesPartLists(string stylesXml)
        {
            var doc = new System.Xml.XmlDocument { PreserveWhitespace = true };
            using (var reader = System.Xml.XmlReader.Create(
                new StringReader(stylesXml),
                new System.Xml.XmlReaderSettings { DtdProcessing = System.Xml.DtdProcessing.Prohibit, XmlResolver = null }))
            {
                doc.Load(reader);
            }
            var root = doc.DocumentElement;
            if (root == null || root.LocalName != "styleSheet")
            {
                return stylesXml;
            }

            bool changed = false;
            foreach (string listName in RequiredStyleLists)
            {
                var existing = FindStyleChild(root, listName);
                if (existing == null)
                {
                    var el = CreateDefaultStyleList(doc, root.Prefix, root.NamespaceURI, listName);
                    InsertInStyleSchemaOrder(root, el);
                    changed = true;
                }
                else if (EnsureDefaultStyleListChildren(doc, existing, root.Prefix, root.NamespaceURI, listName))
                {
                    changed = true;
                }
            }

            return changed ? doc.OuterXml : stylesXml;
        }

        private static System.Xml.XmlElement FindStyleChild(System.Xml.XmlElement root, string localName)
        {
            foreach (System.Xml.XmlNode child in root.ChildNodes)
            {
                if (child.NodeType == System.Xml.XmlNodeType.Element && child.LocalName == localName)
                {
                    return (System.Xml.XmlElement)child;
                }
            }
            return null;
        }

        private static int CountStyleElementChildren(System.Xml.XmlElement list)
        {
            int count = 0;
            foreach (System.Xml.XmlNode child in list.ChildNodes)
            {
                if (child.NodeType == System.Xml.XmlNodeType.Element)
                {
                    count++;
                }
            }
            return count;
        }

        private static int GetStyleSchemaRank(string localName)
        {
            for (int i = 0; i < StyleSheetSchemaOrder.Length; i++)
            {
                if (StyleSheetSchemaOrder[i] == localName)
                {
                    return i;
                }
            }
            return StyleSheetSchemaOrder.Length;
        }

        private static void InsertInStyleSchemaOrder(System.Xml.XmlElement root, System.Xml.XmlElement newChild)
        {
            int targetRank = GetStyleSchemaRank(newChild.LocalName);
            foreach (System.Xml.XmlNode child in root.ChildNodes)
            {
                if (child.NodeType == System.Xml.XmlNodeType.Element && GetStyleSchemaRank(child.LocalName) > targetRank)
                {
                    root.InsertBefore(newChild, child);
                    return;
                }
            }
            root.AppendChild(newChild);
        }

        private static System.Xml.XmlElement CreateStyleElement(System.Xml.XmlDocument doc, string prefix, string ns, string localName)
        {
            return string.IsNullOrEmpty(prefix)
                ? doc.CreateElement(localName, ns)
                : doc.CreateElement(prefix, localName, ns);
        }

        private static System.Xml.XmlElement CreateDefaultStyleList(System.Xml.XmlDocument doc, string prefix, string ns, string listName)
        {
            var list = CreateStyleElement(doc, prefix, ns, listName);
            if (listName == "dxfs")
            {
                list.SetAttribute("count", "0");
            }
            else
            {
                EnsureDefaultStyleListChildren(doc, list, prefix, ns, listName);
            }
            return list;
        }

        private static bool EnsureDefaultStyleListChildren(System.Xml.XmlDocument doc, System.Xml.XmlElement list, string prefix, string ns, string listName)
        {
            int existingCount = CountStyleElementChildren(list);
            switch (listName)
            {
                case "fonts":
                {
                    if (existingCount > 0) return false;
                    list.SetAttribute("count", "1");
                    var font = CreateStyleElement(doc, prefix, ns, "font");
                    var sz = CreateStyleElement(doc, prefix, ns, "sz");
                    sz.SetAttribute("val", "11");
                    var name = CreateStyleElement(doc, prefix, ns, "name");
                    name.SetAttribute("val", "Calibri");
                    font.AppendChild(sz);
                    font.AppendChild(name);
                    list.AppendChild(font);
                    return true;
                }
                case "fills":
                {
                    if (existingCount >= 2) return false;
                    string[] defaults = { "none", "gray125" };
                    for (int i = existingCount; i < defaults.Length; i++)
                    {
                        var fill = CreateStyleElement(doc, prefix, ns, "fill");
                        var patternFill = CreateStyleElement(doc, prefix, ns, "patternFill");
                        patternFill.SetAttribute("patternType", defaults[i]);
                        fill.AppendChild(patternFill);
                        list.AppendChild(fill);
                    }
                    list.SetAttribute("count", "2");
                    return true;
                }
                case "borders":
                {
                    if (existingCount > 0) return false;
                    list.SetAttribute("count", "1");
                    var border = CreateStyleElement(doc, prefix, ns, "border");
                    foreach (string side in new[] { "left", "right", "top", "bottom", "diagonal" })
                    {
                        border.AppendChild(CreateStyleElement(doc, prefix, ns, side));
                    }
                    list.AppendChild(border);
                    return true;
                }
                case "cellStyleXfs":
                {
                    if (existingCount > 0) return false;
                    list.SetAttribute("count", "1");
                    var xf = CreateStyleElement(doc, prefix, ns, "xf");
                    xf.SetAttribute("numFmtId", "0");
                    xf.SetAttribute("fontId", "0");
                    xf.SetAttribute("fillId", "0");
                    xf.SetAttribute("borderId", "0");
                    list.AppendChild(xf);
                    return true;
                }
                case "cellXfs":
                {
                    if (existingCount > 0) return false;
                    list.SetAttribute("count", "1");
                    var xf = CreateStyleElement(doc, prefix, ns, "xf");
                    xf.SetAttribute("numFmtId", "0");
                    xf.SetAttribute("fontId", "0");
                    xf.SetAttribute("fillId", "0");
                    xf.SetAttribute("borderId", "0");
                    xf.SetAttribute("xfId", "0");
                    list.AppendChild(xf);
                    return true;
                }
                default:
                    return false;
            }
        }

        /// <summary>
        /// In a sheet saved with sheetFormatPr/@zeroHeight="1" every row without a row record is hidden, so a
        /// blank row is visible only through its record. EPPlus keeps no trace of a record that has no
        /// attributes, so before the load this reads the row numbers of the visible records of every such
        /// sheet, by sheet name. The cost is bounded by the rows actually in the file.
        /// </summary>
        internal static Dictionary<string, List<int>> CollectZeroHeightRowRecords(byte[] bytes)
        {
            var result = new Dictionary<string, List<int>>(StringComparer.OrdinalIgnoreCase);
            if (bytes == null || bytes.Length < 4 || bytes[0] != 0x50 || bytes[1] != 0x4B)
            {
                return result;
            }

            var settings = new System.Xml.XmlReaderSettings { DtdProcessing = System.Xml.DtdProcessing.Prohibit, XmlResolver = null };
            try
            {
                using (var ms = new MemoryStream(bytes, false))
                using (var zip = new System.IO.Compression.ZipArchive(ms, System.IO.Compression.ZipArchiveMode.Read))
                {
                    // sheet name -> relationship id (workbook.xml), relationship id -> part path (workbook.xml.rels)
                    var sheetRelIds = new List<KeyValuePair<string, string>>();
                    var relTargets = new Dictionary<string, string>(StringComparer.Ordinal);
                    var workbookEntry = zip.GetEntry("xl/workbook.xml");
                    var relsEntry = zip.GetEntry("xl/_rels/workbook.xml.rels");
                    if (workbookEntry == null || relsEntry == null)
                    {
                        return result;
                    }
                    using (var r = System.Xml.XmlReader.Create(workbookEntry.Open(), settings))
                    {
                        while (r.Read())
                        {
                            if (r.NodeType == System.Xml.XmlNodeType.Element && r.LocalName == "sheet")
                            {
                                string id = r.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
                                string name = r.GetAttribute("name");
                                if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(name))
                                {
                                    sheetRelIds.Add(new KeyValuePair<string, string>(name, id));
                                }
                            }
                        }
                    }
                    using (var r = System.Xml.XmlReader.Create(relsEntry.Open(), settings))
                    {
                        while (r.Read())
                        {
                            if (r.NodeType == System.Xml.XmlNodeType.Element && r.LocalName == "Relationship")
                            {
                                string id = r.GetAttribute("Id");
                                string target = r.GetAttribute("Target");
                                if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(target))
                                {
                                    relTargets[id] = target.StartsWith("/", StringComparison.Ordinal) ? target.TrimStart('/') : "xl/" + target;
                                }
                            }
                        }
                    }

                    foreach (var sheet in sheetRelIds)
                    {
                        string target;
                        if (!relTargets.TryGetValue(sheet.Value, out target))
                        {
                            continue;
                        }
                        var entry = zip.GetEntry(target);
                        if (entry == null)
                        {
                            continue;
                        }
                        List<int> rows = null;
                        using (var r = System.Xml.XmlReader.Create(entry.Open(), settings))
                        {
                            while (r.Read())
                            {
                                if (r.NodeType != System.Xml.XmlNodeType.Element)
                                {
                                    continue;
                                }
                                if (r.LocalName == "sheetFormatPr")
                                {
                                    string z = r.GetAttribute("zeroHeight");
                                    if (z != "1" && !string.Equals(z, "true", StringComparison.OrdinalIgnoreCase))
                                    {
                                        break;   // not a zeroHeight sheet: nothing to keep
                                    }
                                    rows = new List<int>();
                                }
                                else if (r.LocalName == "sheetData" && rows == null)
                                {
                                    break;       // sheetFormatPr comes before sheetData; none means no zeroHeight
                                }
                                else if (r.LocalName == "row" && rows != null)
                                {
                                    string hidden = r.GetAttribute("hidden");
                                    int rowNumber;
                                    if (hidden != "1" && !string.Equals(hidden, "true", StringComparison.OrdinalIgnoreCase)
                                        && int.TryParse(r.GetAttribute("r"), NumberStyles.None, CultureInfo.InvariantCulture, out rowNumber)
                                        && rowNumber >= 1 && rowNumber <= ExcelPackage.MaxRows)
                                    {
                                        rows.Add(rowNumber);
                                    }
                                }
                            }
                        }
                        if (rows != null && rows.Count > 0)
                        {
                            result[sheet.Key] = rows;
                        }
                    }
                }
            }
            catch
            {
                // Any error in this step must not block opening.
            }
            return result;
        }

        /// <summary>
        /// After a load, mark the visible row records CollectZeroHeightRowRecords found, so EPPlus writes them
        /// back (and moves them with inserted or deleted rows) and the rows stay visible after a save.
        /// </summary>
        internal static void MarkZeroHeightRowRecords(ExcelPackage package, Dictionary<string, List<int>> rowRecords)
        {
            if (package == null || rowRecords == null || rowRecords.Count == 0)
            {
                return;
            }
            foreach (var ws in package.Workbook.Worksheets)
            {
                List<int> rows;
                if (!rowRecords.TryGetValue(ws.Name, out rows))
                {
                    continue;
                }
                foreach (int r in rows)
                {
                    if (!ws.Row(r).Hidden)
                    {
                        ws.Row(r).CustomHeight = true;
                    }
                }
            }
        }

        /// <summary>
        /// Collect the table parts (xl/tables/*.xml) whose &lt;table&gt; has a header row
        /// (headerRowCount absent or not "0") and no &lt;autoFilter&gt; child element, so their
        /// ShowFilter=false state can be restored after EPPlus loads the package.
        /// </summary>
        internal static HashSet<string> CollectTablesWithoutAutoFilter(byte[] bytes)
        {
            var result = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (bytes == null || bytes.Length < 4 || bytes[0] != 0x50 || bytes[1] != 0x4B)
            {
                return result;
            }

            try
            {
                using (var ms = new MemoryStream(bytes, false))
                using (var zip = new System.IO.Compression.ZipArchive(ms, System.IO.Compression.ZipArchiveMode.Read))
                {
                    foreach (var entry in zip.Entries)
                    {
                        string path = entry.FullName.Replace('\\', '/').TrimStart('/');
                        if (!path.StartsWith("xl/tables/", StringComparison.OrdinalIgnoreCase)
                            || !path.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)
                            || path.IndexOf('/', "xl/tables/".Length) >= 0)
                        {
                            continue;
                        }

                        var doc = new System.Xml.XmlDocument();
                        using (var s = entry.Open())
                        using (var reader = System.Xml.XmlReader.Create(
                            s,
                            new System.Xml.XmlReaderSettings { DtdProcessing = System.Xml.DtdProcessing.Prohibit, XmlResolver = null }))
                        {
                            doc.Load(reader);
                        }

                        var root = doc.DocumentElement;
                        if (root == null || root.LocalName != "table")
                        {
                            continue;
                        }

                        if (root.HasAttribute("headerRowCount") && root.GetAttribute("headerRowCount") == "0")
                        {
                            continue;
                        }

                        if (FindStyleChild(root, "autoFilter") == null)
                        {
                            result.Add(path);
                            string tableName = root.GetAttribute("name");
                            if (!string.IsNullOrEmpty(tableName))
                            {
                                result.Add(tableName);
                            }
                        }
                    }
                }
            }
            catch
            {
                // Any error in this step must not block opening.
            }

            return result;
        }

        /// <summary>
        /// After a load, turn the filter off again on the tables CollectTablesWithoutAutoFilter found:
        /// EPPlus re-creates the autoFilter of every table with a header row when it loads one.
        /// </summary>
        internal static void RestoreTablesWithoutAutoFilter(ExcelPackage package, HashSet<string> tablesWithoutAutoFilter)
        {
            if (package == null || tablesWithoutAutoFilter == null || tablesWithoutAutoFilter.Count == 0)
            {
                return;
            }

            try
            {
                foreach (var ws in package.Workbook.Worksheets)
                {
                    if (ws is ExcelChartsheet)
                    {
                        continue; // EPPlus throws for its Tables
                    }
                    foreach (var tbl in ws.Tables)
                    {
                        string partPath = tbl.TableUri != null ? tbl.TableUri.OriginalString.Replace('\\', '/').TrimStart('/') : null;
                        if ((partPath != null && tablesWithoutAutoFilter.Contains(partPath))
                            || (!string.IsNullOrEmpty(tbl.Name) && tablesWithoutAutoFilter.Contains(tbl.Name)))
                        {
                            tbl.ShowFilter = false;
                        }
                    }
                }
            }
            catch
            {
                // Any error in this step must not block opening.
            }
        }

        /// <summary>
        /// Worksheets saved with sheetFormatPr/@zeroHeight="1" hide every row by default and rely on
        /// explicit row records to mark the visible ones. EPPlus's save prunes empty row records, which
        /// turns those visible blank rows hidden (content ends up squashed). For such sheets, pin a real
        /// record on each visible row in the used range so it survives the save. Other sheets are untouched.
        /// </summary>
        internal static void PreserveVisibleRowsForZeroHeightSheets(ExcelPackage package)
        {
            if (package == null)
            {
                return;
            }

            foreach (var ws in package.Workbook.Worksheets)
            {
                if (ws is ExcelChartsheet || ws.Dimension == null || !WorksheetUsesZeroHeight(ws))
                {
                    continue;
                }

                var rows = new HashSet<int>();
                foreach (var cell in ws.Cells[ws.Dimension.Address])
                {
                    rows.Add(cell.Start.Row);
                }

                foreach (int r in rows)
                {
                    if (!ws.Row(r).Hidden)
                    {
                        ws.Row(r).CustomHeight = true;
                    }
                }
            }
        }

        /// <summary>
        /// True when the worksheet's sheetFormatPr has zeroHeight set (all rows hidden by default).
        /// </summary>
        private static bool WorksheetUsesZeroHeight(ExcelWorksheet ws)
        {
            var xml = ws.WorksheetXml;
            var nsmgr = new System.Xml.XmlNamespaceManager(xml.NameTable);
            nsmgr.AddNamespace("d", xml.DocumentElement.NamespaceURI);
            var node = xml.SelectSingleNode("//d:sheetFormatPr", nsmgr) as System.Xml.XmlElement;
            string z = node == null ? "" : node.GetAttribute("zeroHeight");
            return z == "1" || string.Equals(z, "true", System.StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// Apply the specified format to a range of cells
        /// </summary>
        /// <param name="range">The range of cells to apply the formatting to</param>
        /// <param name="format">The format to apply to the range of cells</param>
        internal static void ApplyFormatToRange(ExcelRange range, RCCellFormatRecord format)
        {
            if (format == null)
            {
                return;
            }

            ValidateFormatNumbers(format.ssSTCellFormat);

            if (!string.IsNullOrEmpty(format.ssSTCellFormat.ssFontName))
            {
                range.Style.Font.Name = format.ssSTCellFormat.ssFontName;
            }

            if (format.ssSTCellFormat.ssFontSize != 0)
            {
                range.Style.Font.Size = format.ssSTCellFormat.ssFontSize;
            }

            if (!string.IsNullOrEmpty(format.ssSTCellFormat.ssBackgroundColor))
            {
                Color color = ConvertFromColorCode(format.ssSTCellFormat.ssBackgroundColor);
                range.Style.Fill.PatternType = ExcelFillStyle.Solid;
                range.Style.Fill.BackgroundColor.SetColor(color);
            }

            if (!string.IsNullOrEmpty(format.ssSTCellFormat.ssFontColor))
            {
                Color color = ConvertFromColorCode(format.ssSTCellFormat.ssFontColor);
                range.Style.Font.Color.SetColor(color);
            }

            range.Style.Font.Bold = format.ssSTCellFormat.ssBold;
            range.Style.Font.Italic = format.ssSTCellFormat.ssItalic;
            range.Style.Font.UnderLine = format.ssSTCellFormat.ssUnderline;
            range.Style.Font.Strike = format.ssSTCellFormat.ssStrikethrough;

            /*
             * Deprecated, must use specific styles for BorderBottom,BorderTop,BorderLeft,BorderRight
             */
            if (format.ssSTCellFormat.ssBorderStyle > 0)
            {
                Color borderColor = new Color();
                if (!string.IsNullOrEmpty(format.ssSTCellFormat.ssBorderColor))
                {
                    borderColor = ConvertFromColorCode(format.ssSTCellFormat.ssBorderColor);
                }
                ExcelBorderStyle borderStyle = (ExcelBorderStyle)format.ssSTCellFormat.ssBorderStyle;
                range.Style.Border.BorderAround(borderStyle, borderColor);
            }

            /*
             * Border styling. BorderBottom,BorderTop,BorderLeft,BorderRight
             */
            //BorderBottom
            if (!string.IsNullOrEmpty(format.ssSTCellFormat.ssBorderBottom.ssSTBorderStyle.ssColor) ||
                          format.ssSTCellFormat.ssBorderBottom.ssSTBorderStyle.ssStyle != 0)
            {
                Color borderColor = ConvertFromColorCode(format.ssSTCellFormat.ssBorderBottom.ssSTBorderStyle.ssColor);
                ExcelBorderStyle borderStyle = (ExcelBorderStyle)format.ssSTCellFormat.ssBorderBottom.ssSTBorderStyle.ssStyle;
                range.Style.Border.Bottom.Style = borderStyle;
                range.Style.Border.Bottom.Color.SetColor(borderColor);
            }

            //BorderTop
            if (!string.IsNullOrEmpty(format.ssSTCellFormat.ssBorderTop.ssSTBorderStyle.ssColor) ||
                          format.ssSTCellFormat.ssBorderTop.ssSTBorderStyle.ssStyle != 0)
            {
                Color borderColor = ConvertFromColorCode(format.ssSTCellFormat.ssBorderTop.ssSTBorderStyle.ssColor);
                ExcelBorderStyle borderStyle = (ExcelBorderStyle)format.ssSTCellFormat.ssBorderTop.ssSTBorderStyle.ssStyle;
                range.Style.Border.Top.Style = borderStyle;
                range.Style.Border.Top.Color.SetColor(borderColor);
            }

            //BorderLeft
            if (!string.IsNullOrEmpty(format.ssSTCellFormat.ssBorderLeft.ssSTBorderStyle.ssColor) ||
                          format.ssSTCellFormat.ssBorderLeft.ssSTBorderStyle.ssStyle != 0)
            {
                Color borderColor = ConvertFromColorCode(format.ssSTCellFormat.ssBorderLeft.ssSTBorderStyle.ssColor);
                ExcelBorderStyle borderStyle = (ExcelBorderStyle)format.ssSTCellFormat.ssBorderLeft.ssSTBorderStyle.ssStyle;
                range.Style.Border.Left.Style = borderStyle;
                range.Style.Border.Left.Color.SetColor(borderColor);
            }

            //BorderRight
            if (!string.IsNullOrEmpty(format.ssSTCellFormat.ssBorderRight.ssSTBorderStyle.ssColor) ||
                          format.ssSTCellFormat.ssBorderRight.ssSTBorderStyle.ssStyle != 0)
            {
                Color borderColor = ConvertFromColorCode(format.ssSTCellFormat.ssBorderRight.ssSTBorderStyle.ssColor);
                ExcelBorderStyle borderStyle = (ExcelBorderStyle)format.ssSTCellFormat.ssBorderRight.ssSTBorderStyle.ssStyle;
                range.Style.Border.Right.Style = borderStyle;
                range.Style.Border.Right.Color.SetColor(borderColor);
            }

            if (format.ssSTCellFormat.ssAutofitColumn)
            {
                range.AutoFitColumns();
            }

            if (!string.IsNullOrEmpty(format.ssSTCellFormat.ssNumberFormat))
            {
                range.Style.Numberformat.Format = format.ssSTCellFormat.ssNumberFormat;
            }

            if (format.ssSTCellFormat.ssHorizontalAlignment >= 0)
            {
                range.Style.HorizontalAlignment = (ExcelHorizontalAlignment)format.ssSTCellFormat.ssHorizontalAlignment;
            }

            if (format.ssSTCellFormat.ssVerticalAlignment >= 0)
            {
                range.Style.VerticalAlignment = (ExcelVerticalAlignment)format.ssSTCellFormat.ssVerticalAlignment;
            }

            range.Style.WrapText = format.ssSTCellFormat.ssWrapText;
            range.Style.TextRotation = format.ssSTCellFormat.ssTextRotation;
            range.Style.ShrinkToFit = format.ssSTCellFormat.ssShrinkToFit;
            range.Style.ReadingOrder = (ExcelReadingOrder)format.ssSTCellFormat.ssReadingOrder;
            range.Style.QuotePrefix = format.ssSTCellFormat.ssQuotePrefix;
            range.Style.Locked = format.ssSTCellFormat.ssLocked;
            range.Style.Indent = format.ssSTCellFormat.ssIndent;
            range.Style.Hidden = format.ssSTCellFormat.ssHidden;
        }

        /// <summary>
        /// Reject alignment and border-style numbers EPPlus has no value for, before any cell is changed.
        /// EPPlus stored them as they were and the next save threw NullReferenceException, so the workbook
        /// could no longer be saved. The numbers that mean "leave as is" stay accepted: a negative alignment
        /// and a legacy BorderStyle of 0 or less. The write actions call it before writing any value.
        /// </summary>
        internal static void ValidateFormatNumbers(STCellFormatStructure f)
        {
            if (f.ssHorizontalAlignment >= 0) RequireEnumNumber(typeof(ExcelHorizontalAlignment), f.ssHorizontalAlignment, "HorizontalAlignment");
            if (f.ssVerticalAlignment >= 0) RequireEnumNumber(typeof(ExcelVerticalAlignment), f.ssVerticalAlignment, "VerticalAlignment");
            if (f.ssBorderStyle > 0) RequireEnumNumber(typeof(ExcelBorderStyle), f.ssBorderStyle, "BorderStyle");
            RequireEnumNumber(typeof(ExcelBorderStyle), f.ssBorderBottom.ssSTBorderStyle.ssStyle, "BorderBottom.Style");
            RequireEnumNumber(typeof(ExcelBorderStyle), f.ssBorderTop.ssSTBorderStyle.ssStyle, "BorderTop.Style");
            RequireEnumNumber(typeof(ExcelBorderStyle), f.ssBorderLeft.ssSTBorderStyle.ssStyle, "BorderLeft.Style");
            RequireEnumNumber(typeof(ExcelBorderStyle), f.ssBorderRight.ssSTBorderStyle.ssStyle, "BorderRight.Style");
        }

        /// <summary>
        /// Throw a clear ArgumentException when the number is not one of the enum's values (they run from 0 up).
        /// </summary>
        private static void RequireEnumNumber(Type enumType, int value, string name)
        {
            if (!Enum.IsDefined(enumType, value))
            {
                int last = Enum.GetValues(enumType).Length - 1;
                throw new ArgumentException(name + " " + value.ToString(CultureInfo.InvariantCulture)
                    + " is not valid. Use a number from 0 to " + last.ToString(CultureInfo.InvariantCulture) + ".");
            }
        }

        /// <summary>
        /// Apply conditional formatting style to rule style property
        /// </summary>
        /// <param name="style"></param>
        /// <param name="ssStyle"></param>
        internal static void ApplyConditionalFormattingStyle(ExcelDxfStyleConditionalFormatting style, RCConditionalFormatStyleRecord ssStyle)
        {
            ExcelUnderLineType underline = (ExcelUnderLineType)ssStyle.ssSTConditionalFormatStyle.ssFont.ssSTFontStyle.ssUnderline;
            ExcelBorderStyle bTop = (ExcelBorderStyle)ssStyle.ssSTConditionalFormatStyle.ssBorderTop.ssSTBorderStyle.ssStyle;
            ExcelBorderStyle bBottom = (ExcelBorderStyle)ssStyle.ssSTConditionalFormatStyle.ssBorderBottom.ssSTBorderStyle.ssStyle;
            ExcelBorderStyle bLeft = (ExcelBorderStyle)ssStyle.ssSTConditionalFormatStyle.ssBorderLeft.ssSTBorderStyle.ssStyle;
            ExcelBorderStyle bRight = (ExcelBorderStyle)ssStyle.ssSTConditionalFormatStyle.ssBorderRight.ssSTBorderStyle.ssStyle;
            ExcelFillStyle patternType = (ExcelFillStyle)ssStyle.ssSTConditionalFormatStyle.ssFill.ssSTFillStyle.ssPatternType;

            style.Border.Bottom.Style = bBottom;

            if (!string.IsNullOrEmpty(ssStyle.ssSTConditionalFormatStyle.ssBorderBottom.ssSTBorderStyle.ssColor))
            {
                style.Border.Bottom.Color.Color = ConvertFromColorCode(ssStyle.ssSTConditionalFormatStyle.ssBorderBottom.ssSTBorderStyle.ssColor);
            }

            style.Border.Left.Style = bLeft;

            if (!string.IsNullOrEmpty(ssStyle.ssSTConditionalFormatStyle.ssBorderLeft.ssSTBorderStyle.ssColor))
            {
                style.Border.Left.Color.Color = ConvertFromColorCode(ssStyle.ssSTConditionalFormatStyle.ssBorderLeft.ssSTBorderStyle.ssColor);
            }

            style.Border.Right.Style = bRight;

            if (!string.IsNullOrEmpty(ssStyle.ssSTConditionalFormatStyle.ssBorderRight.ssSTBorderStyle.ssColor))
            {
                style.Border.Right.Color.Color = ConvertFromColorCode(ssStyle.ssSTConditionalFormatStyle.ssBorderRight.ssSTBorderStyle.ssColor);
            }

            style.Border.Top.Style = bTop;

            if (!string.IsNullOrEmpty(ssStyle.ssSTConditionalFormatStyle.ssBorderTop.ssSTBorderStyle.ssColor))
            {
                style.Border.Top.Color.Color = ConvertFromColorCode(ssStyle.ssSTConditionalFormatStyle.ssBorderTop.ssSTBorderStyle.ssColor);
            }

            if (!string.IsNullOrEmpty(ssStyle.ssSTConditionalFormatStyle.ssFill.ssSTFillStyle.ssBackgroundColor))
            {
                style.Fill.BackgroundColor.Color = ConvertFromColorCode(ssStyle.ssSTConditionalFormatStyle.ssFill.ssSTFillStyle.ssBackgroundColor);
            }

            if (!string.IsNullOrEmpty(ssStyle.ssSTConditionalFormatStyle.ssFill.ssSTFillStyle.ssPatternColor))
            {
                style.Fill.PatternColor.Color = ConvertFromColorCode(ssStyle.ssSTConditionalFormatStyle.ssFill.ssSTFillStyle.ssPatternColor);
            }

            // As for cell formats: a background colour with no pattern shows as a solid fill. An explicit pattern is kept.
            if (patternType == ExcelFillStyle.None && !string.IsNullOrEmpty(ssStyle.ssSTConditionalFormatStyle.ssFill.ssSTFillStyle.ssBackgroundColor))
            {
                patternType = ExcelFillStyle.Solid;
            }

            style.Fill.PatternType = patternType;
            style.Font.Bold = ssStyle.ssSTConditionalFormatStyle.ssFont.ssSTFontStyle.ssBold;
            style.Font.Italic = ssStyle.ssSTConditionalFormatStyle.ssFont.ssSTFontStyle.ssItalic;

            if (ssStyle.ssSTConditionalFormatStyle.ssFont.ssSTFontStyle.ssStrike)
            {
                style.Font.Strike = ssStyle.ssSTConditionalFormatStyle.ssFont.ssSTFontStyle.ssStrike;
            }
            else
            {
                style.Font.Strike = null;
            }

            if (underline != ExcelUnderLineType.None)
            {
                style.Font.Underline = underline;
            }
            else
            {
                style.Font.Underline = null;
            }

            if (!string.IsNullOrEmpty(ssStyle.ssSTConditionalFormatStyle.ssFont.ssSTFontStyle.ssColor))
            {
                style.Font.Color.Color = ConvertFromColorCode(ssStyle.ssSTConditionalFormatStyle.ssFont.ssSTFontStyle.ssColor);
            }

            if (!string.IsNullOrEmpty(ssStyle.ssSTConditionalFormatStyle.ssNumberFormat))
            {
                style.NumberFormat.Format = ssStyle.ssSTConditionalFormatStyle.ssNumberFormat;
            }
        }

        /// <summary>
        /// Read a conditional-formatting rule's differential style (fill, font, borders, number
        /// format) back into a record. Mirror of <see cref="ApplyConditionalFormattingStyle"/> so
        /// GetAllRules returns the rule's actual style instead of defaults.
        /// </summary>
        /// <param name="ws">The worksheet that holds the rule (its workbook holds the rule's dxf)</param>
        /// <param name="rule">The rule to read</param>
        internal static RCConditionalFormatStyleRecord ReadConditionalFormattingStyle(ExcelWorksheet ws, OfficeOpenXml.ConditionalFormatting.Contracts.IExcelConditionalFormattingRule rule)
        {
            var rec = new RCConditionalFormatStyleRecord(null);
            ExcelDxfStyleConditionalFormatting style = rule.Style;
            System.Xml.XmlElement dxfFont = DxfFontNode(ws, rule);

            // Fill
            if (style.Fill != null)
            {
                if (style.Fill.PatternType.HasValue)
                {
                    rec.ssSTConditionalFormatStyle.ssFill.ssSTFillStyle.ssPatternType = (int)style.Fill.PatternType.Value;
                }
                if (style.Fill.BackgroundColor != null && style.Fill.BackgroundColor.Color.HasValue)
                {
                    rec.ssSTConditionalFormatStyle.ssFill.ssSTFillStyle.ssBackgroundColor = ToHexRgb(style.Fill.BackgroundColor.Color.Value);
                }
                if (style.Fill.PatternColor != null && style.Fill.PatternColor.Color.HasValue)
                {
                    rec.ssSTConditionalFormatStyle.ssFill.ssSTFillStyle.ssPatternColor = ToHexRgb(style.Fill.PatternColor.Color.Value);
                }
            }

            // Font
            if (style.Font != null)
            {
                if (style.Font.Bold.HasValue) rec.ssSTConditionalFormatStyle.ssFont.ssSTFontStyle.ssBold = style.Font.Bold.Value;
                else if (HasFlagWithoutVal(dxfFont, "b")) rec.ssSTConditionalFormatStyle.ssFont.ssSTFontStyle.ssBold = true;
                if (style.Font.Italic.HasValue) rec.ssSTConditionalFormatStyle.ssFont.ssSTFontStyle.ssItalic = style.Font.Italic.Value;
                else if (HasFlagWithoutVal(dxfFont, "i")) rec.ssSTConditionalFormatStyle.ssFont.ssSTFontStyle.ssItalic = true;
                if (style.Font.Strike.HasValue) rec.ssSTConditionalFormatStyle.ssFont.ssSTFontStyle.ssStrike = style.Font.Strike.Value;
                else if (HasFlagWithoutVal(dxfFont, "strike")) rec.ssSTConditionalFormatStyle.ssFont.ssSTFontStyle.ssStrike = true;
                if (style.Font.Underline.HasValue) rec.ssSTConditionalFormatStyle.ssFont.ssSTFontStyle.ssUnderline = (int)style.Font.Underline.Value;
                else if (HasFlagWithoutVal(dxfFont, "u")) rec.ssSTConditionalFormatStyle.ssFont.ssSTFontStyle.ssUnderline = (int)ExcelUnderLineType.Single;
                if (style.Font.Color != null && style.Font.Color.Color.HasValue) rec.ssSTConditionalFormatStyle.ssFont.ssSTFontStyle.ssColor = ToHexRgb(style.Font.Color.Color.Value);
            }

            // Borders
            if (style.Border != null)
            {
                if (style.Border.Top.Style.HasValue) rec.ssSTConditionalFormatStyle.ssBorderTop.ssSTBorderStyle.ssStyle = (int)style.Border.Top.Style.Value;
                if (style.Border.Top.Color != null && style.Border.Top.Color.Color.HasValue) rec.ssSTConditionalFormatStyle.ssBorderTop.ssSTBorderStyle.ssColor = ToHexRgb(style.Border.Top.Color.Color.Value);

                if (style.Border.Bottom.Style.HasValue) rec.ssSTConditionalFormatStyle.ssBorderBottom.ssSTBorderStyle.ssStyle = (int)style.Border.Bottom.Style.Value;
                if (style.Border.Bottom.Color != null && style.Border.Bottom.Color.Color.HasValue) rec.ssSTConditionalFormatStyle.ssBorderBottom.ssSTBorderStyle.ssColor = ToHexRgb(style.Border.Bottom.Color.Color.Value);

                if (style.Border.Left.Style.HasValue) rec.ssSTConditionalFormatStyle.ssBorderLeft.ssSTBorderStyle.ssStyle = (int)style.Border.Left.Style.Value;
                if (style.Border.Left.Color != null && style.Border.Left.Color.Color.HasValue) rec.ssSTConditionalFormatStyle.ssBorderLeft.ssSTBorderStyle.ssColor = ToHexRgb(style.Border.Left.Color.Color.Value);

                if (style.Border.Right.Style.HasValue) rec.ssSTConditionalFormatStyle.ssBorderRight.ssSTBorderStyle.ssStyle = (int)style.Border.Right.Style.Value;
                if (style.Border.Right.Color != null && style.Border.Right.Color.Color.HasValue) rec.ssSTConditionalFormatStyle.ssBorderRight.ssSTBorderStyle.ssColor = ToHexRgb(style.Border.Right.Color.Color.Value);
            }

            // Number format
            if (style.NumberFormat != null && !string.IsNullOrEmpty(style.NumberFormat.Format))
            {
                rec.ssSTConditionalFormatStyle.ssNumberFormat = style.NumberFormat.Format;
            }

            return rec;
        }

        /// <summary>
        /// The font element of the dxf a rule loaded from a file points to, or null (a rule added in this
        /// session has no dxfId until the workbook is saved). EPPlus reads the spec's short form of a font
        /// flag (&lt;b/&gt;, &lt;i/&gt;, &lt;strike/&gt;, &lt;u/&gt;: no val means on, as Excel writes it) as not set,
        /// so <see cref="ReadConditionalFormattingStyle"/> reads those flags here.
        /// </summary>
        private static System.Xml.XmlElement DxfFontNode(ExcelWorksheet ws, OfficeOpenXml.ConditionalFormatting.Contracts.IExcelConditionalFormattingRule rule)
        {
            var cfRule = ((OfficeOpenXml.ConditionalFormatting.ExcelConditionalFormattingRule)rule).Node as System.Xml.XmlElement;
            int dxfId;
            if (cfRule == null || !int.TryParse(cfRule.GetAttribute("dxfId"), NumberStyles.None, CultureInfo.InvariantCulture, out dxfId))
            {
                return null;
            }
            var styles = ws.Workbook.StylesXml;
            var ns = new System.Xml.XmlNamespaceManager(styles.NameTable);
            ns.AddNamespace("d", styles.DocumentElement.NamespaceURI);
            return styles.SelectSingleNode("/d:styleSheet/d:dxfs/d:dxf[" + (dxfId + 1).ToString(CultureInfo.InvariantCulture) + "]/d:font", ns) as System.Xml.XmlElement;
        }

        /// <summary>
        /// True when the font element has the named flag child without a val attribute (which means on).
        /// </summary>
        private static bool HasFlagWithoutVal(System.Xml.XmlElement font, string name)
        {
            if (font == null)
            {
                return false;
            }
            foreach (System.Xml.XmlNode child in font.ChildNodes)
            {
                var e = child as System.Xml.XmlElement;
                if (e != null && e.LocalName == name && !e.HasAttribute("val"))
                {
                    return true;
                }
            }
            return false;
        }

        private static string ToHexRgb(System.Drawing.Color c)
        {
            return "#" + c.R.ToString("X2") + c.G.ToString("X2") + c.B.ToString("X2");
        }

        /// <summary>
        /// Copying a worksheet into another workbook carries its conditional-formatting rules but not
        /// the differential styles (dxfs) they reference, so the destination rules lose their format.
        /// Re-read each source rule's style and re-apply it to the matching copied rule, which makes
        /// EPPlus materialise a fresh dxf in the destination workbook. Colour-scale / icon-set / data-bar
        /// rules don't use a dxf and are left alone (their colours travel in the rule itself).
        /// </summary>
        internal static void PreserveConditionalFormattingStyles(ExcelWorksheet source, ExcelWorksheet copy)
        {
            if (source.Workbook != copy.Workbook)
            {
                RemoveDxfIds(copy);
            }

            try
            {
                int count = Math.Min(source.ConditionalFormatting.Count, copy.ConditionalFormatting.Count);
                for (int i = 0; i < count; i++)
                {
                    var src = source.ConditionalFormatting[i];
                    if (!RuleUsesDxfStyle(src.Type))
                    {
                        continue;
                    }

                    var styleRecord = ReadConditionalFormattingStyle(source, src);
                    ApplyConditionalFormattingStyle(copy.ConditionalFormatting[i].Style, styleRecord);
                }
            }
            catch // coverage: defensive, never block a worksheet copy because of an unreadable rule style
            {
                // never block a worksheet copy because of this
            }
        }

        /// <summary>
        /// A copied rule keeps its dxfId, an index into the source workbook's dxfs. In another workbook that index
        /// points at a different style, or past the end of the list, and then every save of the workbook fails.
        /// Drop it before EPPlus first reads the copied rules: <see cref="PreserveConditionalFormattingStyles"/>
        /// re-applies each style, and EPPlus writes it as a new dxf of this workbook when it is saved.
        /// </summary>
        private static void RemoveDxfIds(ExcelWorksheet copy)
        {
            var xml = copy.WorksheetXml;
            var ns = new System.Xml.XmlNamespaceManager(xml.NameTable);
            ns.AddNamespace("d", xml.DocumentElement.NamespaceURI);
            foreach (System.Xml.XmlElement rule in xml.SelectNodes("//d:conditionalFormatting/d:cfRule[@dxfId]", ns))
            {
                rule.RemoveAttribute("dxfId");
            }
        }

        /// <summary>
        /// Copying a worksheet into another workbook keeps each cell's display text but drops its
        /// hyperlink. Re-apply the hyperlinks from the source sheet's allocated cells onto the copy.
        /// </summary>
        internal static void PreserveHyperlinks(ExcelWorksheet source, ExcelWorksheet copy)
        {
            if (source == null || copy == null || source.Dimension == null)
            {
                return;
            }

            try
            {
                foreach (var cell in source.Cells[source.Dimension.Address])
                {
                    if (cell.Hyperlink != null && copy.Cells[cell.Address].Hyperlink == null)
                    {
                        copy.Cells[cell.Address].Hyperlink = cell.Hyperlink;
                    }
                }
            }
            catch // coverage: defensive, never block a worksheet copy because of a hyperlink
            {
                // never block a worksheet copy because of this
            }
        }

        /// <summary>
        /// Repairs header and footer pictures copied by EPPlus 4.5's <c>Worksheets.Add(name, source)</c>.
        /// Fixes two EPPlus 4.5 defects:
        /// 1. When a source picture came from a saved file, EPPlus copies its <c>type</c> attribute next to
        ///    the new shape's <c>o:type</c> attribute (empty namespace), producing duplicate <c>type</c>
        ///    attributes in the saved VML part so it is no longer well-formed XML (KI-78).
        /// 2. When the source sheet belongs to a different workbook, the copied pictures keep the source
        ///    package's <c>ImageUri</c> without copying the image part into the target package, leaving VML
        ///    relationships pointing to missing media parts (KI-79).
        /// All internal EPPlus members are resolved before anything changes, and no reflection runs when
        /// the copy has no header or footer pictures.
        /// </summary>
        /// <param name="source">The worksheet that was copied.</param>
        /// <param name="copy">The newly created worksheet copy.</param>
        internal static void RepairCopiedHeaderFooterPictures(ExcelWorksheet source, ExcelWorksheet copy)
        {
            if (source == null || copy == null)
            {
                return;
            }
            var copyPictures = copy.HeaderFooter.Pictures;
            if (copyPictures.Count == 0)
            {
                return;
            }

            const BindingFlags members = BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public;

            // Resolve every EPPlus member before modifying the copy or the target package.
            Type pictureType = typeof(OfficeOpenXml.Drawing.Vml.ExcelVmlDrawingPicture);
            PropertyInfo topNodeProperty = pictureType.GetProperty("TopNode", members);
            if (topNodeProperty == null || !typeof(System.Xml.XmlNode).IsAssignableFrom(topNodeProperty.PropertyType))
            {
                throw UnsupportedHeaderFooterCopy("ExcelVmlDrawingPicture.TopNode");
            }
            FieldInfo packageField = typeof(ExcelWorksheet).GetField("_package", members);
            if (packageField == null || packageField.FieldType != typeof(ExcelPackage))
            {
                throw UnsupportedHeaderFooterCopy("ExcelWorksheet._package");
            }
            PropertyInfo imageUriProperty = pictureType.GetProperty("ImageUri", members);
            if (imageUriProperty == null || !imageUriProperty.CanRead || !imageUriProperty.CanWrite || imageUriProperty.PropertyType != typeof(Uri))
            {
                throw UnsupportedHeaderFooterCopy("ExcelVmlDrawingPicture.ImageUri");
            }
            PropertyInfo packageProperty = typeof(ExcelPackage).GetProperty("Package", members);
            if (packageProperty == null)
            {
                throw UnsupportedHeaderFooterCopy("ExcelPackage.Package");
            }
            Type zipPackageType = packageProperty.PropertyType;
            MethodInfo partExistsMethod = zipPackageType.GetMethod("PartExists", members, null, new Type[] { typeof(Uri) }, null);
            if (partExistsMethod == null || partExistsMethod.ReturnType != typeof(bool))
            {
                throw UnsupportedHeaderFooterCopy("ZipPackage.PartExists");
            }
            MethodInfo getPartMethod = zipPackageType.GetMethod("GetPart", members, null, new Type[] { typeof(Uri) }, null);
            if (getPartMethod == null)
            {
                throw UnsupportedHeaderFooterCopy("ZipPackage.GetPart");
            }
            MethodInfo getStreamMethod = getPartMethod.ReturnType.GetMethod("GetStream", members, null, Type.EmptyTypes, null);
            if (getStreamMethod == null || !typeof(MemoryStream).IsAssignableFrom(getStreamMethod.ReturnType))
            {
                throw UnsupportedHeaderFooterCopy("ZipPackagePart.GetStream");
            }
            MethodInfo addImageMethod = typeof(ExcelPackage).GetMethod("AddImage", members, null, new Type[] { typeof(byte[]) }, null);
            if (addImageMethod == null)
            {
                throw UnsupportedHeaderFooterCopy("ExcelPackage.AddImage");
            }
            PropertyInfo imageInfoUriProperty = addImageMethod.ReturnType.GetProperty("Uri", members);
            if (imageInfoUriProperty == null || imageInfoUriProperty.PropertyType != typeof(Uri))
            {
                throw UnsupportedHeaderFooterCopy("ImageInfo.Uri");
            }

            // KI-78: remove the un-namespaced o:type attribute when a normal type attribute is also present.
            foreach (OfficeOpenXml.Drawing.Vml.ExcelVmlDrawingPicture pic in copyPictures)
            {
                var topNode = topNodeProperty.GetValue(pic, null) as System.Xml.XmlNode;
                if (topNode == null || topNode.Attributes == null)
                {
                    continue;
                }
                System.Xml.XmlAttribute duplicateType = null;
                bool hasType = false;
                foreach (System.Xml.XmlAttribute att in topNode.Attributes)
                {
                    if (att.Name == "o:type" && string.IsNullOrEmpty(att.NamespaceURI))
                    {
                        duplicateType = att;
                    }
                    else if (att.Name == "type")
                    {
                        hasType = true;
                    }
                }
                if (duplicateType != null && hasType)
                {
                    topNode.Attributes.Remove(duplicateType);
                }
            }

            // KI-79: when copying across workbooks, add each source image to the target package and repoint ImageUri.
            var sourcePackage = packageField.GetValue(source) as ExcelPackage;
            var copyPackage = packageField.GetValue(copy) as ExcelPackage;
            if (sourcePackage == null || copyPackage == null || ReferenceEquals(sourcePackage, copyPackage))
            {
                return;
            }

            var sourceById = new Dictionary<string, OfficeOpenXml.Drawing.Vml.ExcelVmlDrawingPicture>(StringComparer.Ordinal);
            foreach (OfficeOpenXml.Drawing.Vml.ExcelVmlDrawingPicture sourcePic in source.HeaderFooter.Pictures)
            {
                if (sourcePic.Id != null)
                {
                    sourceById[sourcePic.Id] = sourcePic;
                }
            }

            object sourceZip = packageProperty.GetValue(sourcePackage, null);
            if (sourceZip == null)
            {
                return;
            }

            foreach (OfficeOpenXml.Drawing.Vml.ExcelVmlDrawingPicture copyPic in copyPictures)
            {
                OfficeOpenXml.Drawing.Vml.ExcelVmlDrawingPicture sourcePic;
                if (copyPic.Id == null || !sourceById.TryGetValue(copyPic.Id, out sourcePic))
                {
                    continue;
                }
                Uri sourceUri = imageUriProperty.GetValue(sourcePic, null) as Uri;
                if (sourceUri == null || !(bool)partExistsMethod.Invoke(sourceZip, new object[] { sourceUri }))
                {
                    continue;
                }
                object sourcePart = getPartMethod.Invoke(sourceZip, new object[] { sourceUri });
                if (sourcePart == null)
                {
                    continue;
                }
                var stream = getStreamMethod.Invoke(sourcePart, null) as MemoryStream;
                if (stream == null)
                {
                    continue;
                }
                byte[] imageBytes = stream.ToArray();
                object imageInfo = addImageMethod.Invoke(copyPackage, new object[] { imageBytes });
                Uri copyUri = imageInfo == null ? null : imageInfoUriProperty.GetValue(imageInfo, null) as Uri;
                if (copyUri != null)
                {
                    imageUriProperty.SetValue(copyPic, copyUri, null);
                }
            }
        }

        private static InvalidOperationException UnsupportedHeaderFooterCopy(string member)
        {
            return new InvalidOperationException("This EPPlus version can't copy header and footer pictures (" + member + " not found).");
        }

        private static bool RuleUsesDxfStyle(OfficeOpenXml.ConditionalFormatting.eExcelConditionalFormattingRuleType type)
        {
            switch (type)
            {
                case OfficeOpenXml.ConditionalFormatting.eExcelConditionalFormattingRuleType.TwoColorScale:
                case OfficeOpenXml.ConditionalFormatting.eExcelConditionalFormattingRuleType.ThreeColorScale:
                case OfficeOpenXml.ConditionalFormatting.eExcelConditionalFormattingRuleType.ThreeIconSet:
                case OfficeOpenXml.ConditionalFormatting.eExcelConditionalFormattingRuleType.FourIconSet:
                case OfficeOpenXml.ConditionalFormatting.eExcelConditionalFormattingRuleType.FiveIconSet:
                case OfficeOpenXml.ConditionalFormatting.eExcelConditionalFormattingRuleType.DataBar:
                    return false;
                default:
                    return true;
            }
        }

        private static readonly char[] ForbiddenSheetNameChars = { ':', '\\', '/', '?', '*', '[', ']' };

        /// <summary>
        /// Throw an ArgumentException when a worksheet name breaks Excel's rules: at most 31 characters,
        /// none of : \ / ? * [ ], and no apostrophe at the start or end. EPPlus accepts some of these
        /// (for example *), and Excel then can't open the file. Empty names are left to EPPlus.
        /// </summary>
        internal static void ValidateSheetName(string name, string paramName)
        {
            if (string.IsNullOrEmpty(name))
            {
                return;
            }
            if (name.Length > 31 || name.IndexOfAny(ForbiddenSheetNameChars) >= 0 || name[0] == '\'' || name[name.Length - 1] == '\'')
            {
                throw new ArgumentException($"'{name}' is not a valid worksheet name: it must be at most 31 characters, must not contain : \\ / ? * [ ] and must not start or end with an apostrophe.", paramName);
            }
        }

        /// <summary>
        /// 
        /// </summary>
        /// <param name="dimension"></param>
        /// <returns></returns>
        internal static RCDimensionRecord CastDimension(ExcelAddressBase dimension)
        {
            RCDimensionRecord dim = new RCDimensionRecord(null);

            if (dimension == null)
            {
                return dim;
            }

            dim.ssSTDimension.ssAddress = dimension.Address;
            dim.ssSTDimension.ssColumns = dimension.Columns;
            dim.ssSTDimension.ssEnd = CastAddress(dimension.End);
            dim.ssSTDimension.ssRows = dimension.Rows;
            dim.ssSTDimension.ssStart = CastAddress(dimension.Start);

            return dim;
        }

        /// <summary>
        /// 
        /// </summary>
        /// <param name="address"></param>
        /// <returns></returns>
        internal static RCAddressRecord CastAddress(ExcelCellAddress address)
        {
            RCAddressRecord add = new RCAddressRecord(null);

            add.ssSTAddress.ssAddress = address.Address;
            add.ssSTAddress.ssColumn = address.Column;
            add.ssSTAddress.ssIsRef = address.IsRef;
            add.ssSTAddress.ssRow = address.Row;

            return add;
        }

        /// <summary>
        /// Log a message to the General Log
        /// </summary>
        /// <param name="message">What to log</param>
        internal static void LogMessage(object message)
        {
            try // coverage: platform-only, needs the OutSystems runtime (tests have none, so the call throws)
            {
                GenericExtendedActions.LogMessage(AppInfo.GetAppInfo().OsContext, message?.ToString() ?? "", "AdvXL");
            }
            catch // coverage: defensive, logging must never throw
            {
                // Logging must never throw (e.g. when no OutSystems runtime context is available).
            }
        }

        /// <summary>
        /// Chart type names this extension supports, in the order they are offered to the caller.
        /// </summary>
        private static readonly string[] SupportedChartTypes = new string[]
        {
            "Area3D",
            "AreaStacked3D",
            "AreaStacked1003D",
            "BarClustered3D",
            "BarStacked3D",
            "BarStacked1003D",
            "ColumnClustered3D",
            "ColumnStacked3D",
            "ColumnStacked1003D",
            "Line3D",
            "Pie3D",
            "PieExploded3D",
            "Area",
            "AreaStacked",
            "AreaStacked100",
            "BarClustered",
            "BarOfPie",
            "BarStacked",
            "BarStacked100",
            "Bubble",
            "Bubble3DEffect",
            "ColumnClustered",
            "ColumnStacked",
            "ColumnStacked100",
            "ConeBarClustered",
            "ConeBarStacked",
            "ConeBarStacked100",
            "ConeCol",
            "ConeColClustered",
            "ConeColStacked",
            "ConeColStacked100",
            "CylinderBarClustered",
            "CylinderBarStacked",
            "CylinderBarStacked100",
            "CylinderCol",
            "CylinderColClustered",
            "CylinderColStacked",
            "CylinderColStacked100",
            "Doughnut",
            "DoughnutExploded",
            "Line",
            "LineMarkers",
            "LineMarkersStacked",
            "LineMarkersStacked100",
            "LineStacked",
            "LineStacked100",
            "Pie",
            "PieExploded",
            "PieOfPie",
            "PyramidBarClustered",
            "PyramidBarStacked",
            "PyramidBarStacked100",
            "PyramidCol",
            "PyramidColClustered",
            "PyramidColStacked",
            "PyramidColStacked100",
            "Radar",
            "RadarFilled",
            "RadarMarkers",
            "Surface",
            "SurfaceTopView",
            "SurfaceTopViewWireframe",
            "SurfaceWireframe",
            "XYScatter",
            "XYScatterLines",
            "XYScatterLinesNoMarkers",
            "XYScatterSmooth",
            "XYScatterSmoothNoMarkers"
        };

        /// <summary>
        /// Chart type names the extension documents but EPPlus 4.5 does not implement: AddChart
        /// throws NotImplementedException for them, so they are rejected instead.
        /// </summary>
        private static readonly string[] UnsupportedChartTypes = new string[]
        {
            "Column3D",
            "StockHLC",
            "StockOHLC",
            "StockVHLC",
            "StockVOHLC"
        };

        /// <summary>Chart type name to EPPlus chart type. Case-sensitive, as the names are documented.</summary>
        private static readonly Dictionary<string, eChartType> ChartTypes = CreateChartTypeMap();

        private static Dictionary<string, eChartType> CreateChartTypeMap()
        {
            // Each supported name is the name of its EPPlus chart type.
            Dictionary<string, eChartType> chartTypes = new Dictionary<string, eChartType>(StringComparer.Ordinal);
            foreach (string name in SupportedChartTypes)
            {
                chartTypes.Add(name, (eChartType)Enum.Parse(typeof(eChartType), name));
            }
            return chartTypes;
        }

        /// <summary>
        /// Converts a chart type name into the EPPlus chart type of the same name.
        /// </summary>
        /// <param name="chartType">Chart type name, one of the names listed in MssChart_Create.</param>
        /// <returns>The EPPlus chart type.</returns>
        /// <exception cref="ArgumentException">
        /// The chart type is not supported by this extension, or is not a known chart type.
        /// </exception>
        internal static eChartType StringToChartType(string chartType)
        {
            string name = chartType ?? "";

            if (Array.IndexOf(UnsupportedChartTypes, name) >= 0)
            {
                throw new ArgumentException("ChartType '" + name + "' is not supported by this extension.", "ssChartType");
            }

            eChartType result;
            if (ChartTypes.TryGetValue(name, out result))
            {
                return result;
            }

            throw new ArgumentException("Unknown ChartType '" + name + "'. Use one of: "
                + string.Join(", ", SupportedChartTypes) + ".", "ssChartType");
        }

    }
}
