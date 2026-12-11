using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using ExcelTemplateAutomationTool.Core.Exceptions;
using ExcelTemplateAutomationTool.Core.Interfaces;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Excel.ExcelInteropEngine
{
    public sealed class ComExcelEngine : IExcelEngine
    {
        private object _application;
        private object _workbook;
        private bool _closed = true;
        private int _exportWorksheetIndex = 1;
        private bool _exportOnlyTargetWorksheet;
        private bool _limitPrintAreaToData;

        public bool OpenTemplate(string templatePath)
        {
            if (string.IsNullOrWhiteSpace(templatePath))
            {
                throw new ArgumentException("Template path cannot be empty.", nameof(templatePath));
            }

            if (!File.Exists(templatePath))
            {
                throw new FileNotFoundException("Excel template file was not found.", templatePath);
            }

            try
            {
                _application = CreateSpreadsheetApplication();
                dynamic app = _application;
                app.Visible = false;
                app.DisplayAlerts = false;
                _workbook = app.Workbooks.Open(templatePath, 0, true);
                _closed = false;
                return true;
            }
            catch (Exception ex)
            {
                Close();
                throw new ExcelEngineException("Failed to open Excel template.", ex);
            }
        }

        public bool ValidateNamedRanges(IList<string> rangeNames)
        {
            EnsureWorkbookOpen();
            var missing = new List<string>();
            foreach (var rangeName in (rangeNames ?? new List<string>())
                         .Where(name => !string.IsNullOrWhiteSpace(name))
                         .Distinct(StringComparer.OrdinalIgnoreCase))
            {
                object name = null;
                object range = null;
                try
                {
                    name = ((dynamic)_workbook).Names.Item(rangeName);
                    range = ((dynamic)name).RefersToRange;
                    if (range == null)
                    {
                        missing.Add(rangeName);
                    }
                }
                catch
                {
                    missing.Add(rangeName);
                }
                finally
                {
                    ReleaseComObject(range);
                    ReleaseComObject(name);
                }
            }

            if (missing.Count > 0)
            {
                throw new ExcelEngineException("签到表模板缺少命名区域：" + string.Join("、", missing) + "。", null);
            }
            return true;
        }

        public bool ApplyWorksheetLayout(WorksheetLayoutDefinition layout)
        {
            EnsureWorkbookOpen();
            _exportWorksheetIndex = layout == null || layout.WorksheetIndex <= 0 ? 1 : layout.WorksheetIndex;
            _exportOnlyTargetWorksheet = layout?.ExportOnlyTargetWorksheet == true;
            _limitPrintAreaToData = layout?.LimitPrintAreaToData == true;

            object worksheets = null;
            object worksheet = null;
            object pageSetup = null;
            try
            {
                worksheets = ((dynamic)_workbook).Worksheets;
                var worksheetCount = (int)((dynamic)worksheets).Count;
                if (_exportWorksheetIndex > worksheetCount)
                {
                    throw new ExcelEngineException("签到表模板目标工作表不存在：" + _exportWorksheetIndex + "。", null);
                }

                if (layout?.KeepOnlyTargetWorksheet == true)
                {
                    for (var index = worksheetCount; index >= 1; index--)
                    {
                        if (index == _exportWorksheetIndex)
                        {
                            continue;
                        }

                        object extraWorksheet = null;
                        try
                        {
                            extraWorksheet = ((dynamic)worksheets).Item(index);
                            ((dynamic)extraWorksheet).Delete();
                        }
                        finally
                        {
                            ReleaseComObject(extraWorksheet);
                        }
                    }
                    _exportWorksheetIndex = 1;
                }

                worksheet = ((dynamic)worksheets).Item(_exportWorksheetIndex);
                if (layout?.FitToOnePageWide == true)
                {
                    pageSetup = ((dynamic)worksheet).PageSetup;
                    ((dynamic)pageSetup).Zoom = false;
                    ((dynamic)pageSetup).FitToPagesWide = 1;
                    ((dynamic)pageSetup).FitToPagesTall = false;
                }
                else if (layout != null && layout.PrintZoom > 0)
                {
                    pageSetup = ((dynamic)worksheet).PageSetup;
                    ((dynamic)pageSetup).Zoom = layout.PrintZoom;
                }
                return true;
            }
            finally
            {
                ReleaseComObject(pageSetup);
                ReleaseComObject(worksheet);
                ReleaseComObject(worksheets);
            }
        }

        public bool WriteNamedRange(string rangeName, object value, FieldDefinition field)
        {
            EnsureWorkbookOpen();

            if (string.IsNullOrWhiteSpace(rangeName))
            {
                throw new ArgumentException("Named range cannot be empty.", nameof(rangeName));
            }

            object name = null;
            object range = null;

            try
            {
                dynamic workbook = _workbook;
                name = workbook.Names.Item(rangeName);
                dynamic dynamicName = name;
                range = dynamicName.RefersToRange;
                dynamic dynamicRange = range;
                dynamicRange.Value2 = value;
                if (field?.WrapText.HasValue == true)
                {
                    dynamicRange.WrapText = field.WrapText.Value;
                }
                return true;
            }
            catch (Exception ex)
            {
                throw new ExcelEngineException("Failed to write named range: " + rangeName, ex);
            }
            finally
            {
                ReleaseComObject(range);
                ReleaseComObject(name);
            }
        }

        public bool WriteTable(string startRangeName, int templateRows, IList<IDictionary<string, object>> rows, IList<TableColumnDefinition> columns)
        {
            EnsureWorkbookOpen();

            if (string.IsNullOrWhiteSpace(startRangeName))
            {
                throw new ArgumentException("Table start range cannot be empty.", nameof(startRangeName));
            }

            if (rows == null || rows.Count == 0 || columns == null || columns.Count == 0)
            {
                return true;
            }

            var orderedColumns = columns.OrderBy(column => column.Offset).ToList();
            var columnNames = orderedColumns.Select(column => column.Name).ToList();

            object name = null;
            object startRange = null;
            object worksheet = null;

            try
            {
                dynamic workbook = _workbook;
                name = workbook.Names.Item(startRangeName);
                dynamic dynamicName = name;
                startRange = dynamicName.RefersToRange;
                dynamic range = startRange;
                worksheet = range.Worksheet;
                dynamic sheet = worksheet;

                var startRow = (int)range.Row;
                var startColumn = (int)range.Column;
                var existingRows = templateRows <= 0 ? 1 : templateRows;
                var templateLastRow = startRow + existingRows - 1;
                var templateFormatRow = startRow;

                if (rows.Count > existingRows)
                {
                    var extraRows = rows.Count - existingRows;
                    object sourceRow = null;
                    object insertRows = null;
                    try
                    {
                        var insertStart = templateLastRow + 1;
                        var insertEnd = templateLastRow + extraRows;

                        sourceRow = sheet.Rows[templateFormatRow];
                        dynamic dynamicSourceRow = sourceRow;
                        dynamicSourceRow.Copy();

                        insertRows = sheet.Rows[insertStart + ":" + insertEnd];
                        dynamic dynamicInsertRows = insertRows;
                        dynamicInsertRows.Insert();

                        object formatRows = null;
                        try
                        {
                            formatRows = sheet.Rows[insertStart + ":" + insertEnd];
                            dynamic dynamicFormatRows = formatRows;
                            dynamicSourceRow.Copy(dynamicFormatRows);
                        }
                        finally
                        {
                            ReleaseComObject(formatRows);
                        }
                    }
                    finally
                    {
                        try
                        {
                            dynamic app = _application;
                            app.CutCopyMode = false;
                        }
                        catch
                        {
                        }

                        ReleaseComObject(insertRows);
                        ReleaseComObject(sourceRow);
                    }
                }

                object formatSourceRow = null;
                object formatTargetRows = null;
                try
                {
                    formatSourceRow = sheet.Rows[templateFormatRow];
                    formatTargetRows = sheet.Rows[startRow + ":" + (startRow + rows.Count - 1)];
                    dynamic dynamicFormatSourceRow = formatSourceRow;
                    dynamicFormatSourceRow.Copy(formatTargetRows);
                }
                finally
                {
                    try
                    {
                        dynamic app = _application;
                        app.CutCopyMode = false;
                    }
                    catch
                    {
                    }

                    ReleaseComObject(formatTargetRows);
                    ReleaseComObject(formatSourceRow);
                }

                object clearRange = null;
                try
                {
                    clearRange = sheet.Range[sheet.Cells[startRow, startColumn], sheet.Cells[startRow + Math.Max(rows.Count, existingRows) - 1, startColumn + columnNames.Count - 1]];
                    dynamic dynamicClearRange = clearRange;
                    dynamicClearRange.ClearContents();
                }
                finally
                {
                    ReleaseComObject(clearRange);
                }

                for (var rowIndex = 0; rowIndex < rows.Count; rowIndex++)
                {
                    var targetRow = startRow + rowIndex;

                    for (var columnIndex = 0; columnIndex < columnNames.Count; columnIndex++)
                    {
                        object cell = null;
                        try
                        {
                            var columnName = columnNames[columnIndex];
                            object value;
                            rows[rowIndex].TryGetValue(columnName, out value);
                            cell = sheet.Cells[targetRow, startColumn + columnIndex];
                            dynamic dynamicCell = cell;
                            dynamicCell.Value2 = value == null ? null : Convert.ToString(value);
                        }
                        finally
                        {
                            ReleaseComObject(cell);
                        }
                    }
                }

                ApplyTableColumnLayout(sheet, startRow, startColumn, rows, orderedColumns);
                if (_limitPrintAreaToData)
                {
                    ApplyPrintArea(sheet, startRow + rows.Count - 1, startColumn + orderedColumns.Count - 1);
                }

                return true;
            }
            catch (Exception ex)
            {
                throw new ExcelEngineException("Failed to write dynamic table: " + startRangeName, ex);
            }
            finally
            {
                ReleaseComObject(worksheet);
                ReleaseComObject(startRange);
                ReleaseComObject(name);
            }
        }

        public void ApplyDailySignIn(
            TableDefinition table,
            IReadOnlyList<Dictionary<string, object>> rows,
            IEnumerable<SignInDay> days,
            System.Threading.CancellationToken cancellationToken)
        {
            EnsureWorkbookOpen();
            if (rows.Count == 0) throw new InvalidDataException("多日签到需要至少一名人员。");
            var schedule = days.OrderBy(day => day.Date).ToList();
            var signatureOffset = table.Columns.Single(column => column.Name == "Signature").Offset;
            if (table.Columns.Any(column => column.Offset > signatureOffset))
                throw new InvalidDataException("多日签到要求签名列位于模板最后一列。");

            object sheets = null;
            object original = null;
            object name = null;
            object start = null;
            try
            {
                dynamic book = _workbook;
                sheets = book.Worksheets;
                dynamic worksheets = sheets;
                if ((int)worksheets.Count != 1)
                    throw new InvalidDataException("多日签到需要单工作表模板。");

                name = book.Names.Item(table.Start);
                start = ((dynamic)name).RefersToRange;
                original = ((dynamic)start).Worksheet;
                var firstRow = (int)((dynamic)start).Row;
                var firstColumn = (int)((dynamic)start).Column + signatureOffset;
                dynamic source = original;

                for (var index = 1; index < schedule.Count; index++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    object last = index == 1 ? original : (object)worksheets.Item(index);
                    try { source.Copy(Type.Missing, last); }
                    finally { if (index != 1) ReleaseComObject(last); }
                }

                for (var index = 0; index < schedule.Count; index++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    var sheet = index == 0 ? original : (object)worksheets.Item(index + 1);
                    try { WriteDailySignatureColumns(sheet, schedule[index], rows, firstRow, firstColumn); }
                    finally { if (index != 0) ReleaseComObject(sheet); }
                }
                source.Activate();
                _exportOnlyTargetWorksheet = false;
            }
            finally
            {
                ReleaseComObject(original);
                ReleaseComObject(start);
                ReleaseComObject(name);
                ReleaseComObject(sheets);
            }
        }

        private static void WriteDailySignatureColumns(dynamic sheet, SignInDay day,
            IReadOnlyList<Dictionary<string, object>> rows, int firstRow, int firstColumn)
        {
            var periods = day.GetPeriods().ToList();
            var dateLabel = day.Date.ToString("M月d日", CultureInfo.InvariantCulture);
            var headerRow = firstRow - 1;
            var lastRow = firstRow + rows.Count - 1;
            sheet.Name = day.Date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);

            object original = null;
            object pageSetup = null;
            try
            {
                original = sheet.Range[sheet.Cells[headerRow, firstColumn], sheet.Cells[lastRow, firstColumn]];
                for (var index = 0; index < periods.Count; index++)
                {
                    var column = firstColumn + index;
                    object target = null;
                    try
                    {
                        target = index == 0 ? original : (object)sheet.Range[sheet.Cells[headerRow, column], sheet.Cells[lastRow, column]];
                        dynamic range = target;
                        if (index != 0) ((dynamic)original).Copy(range);
                        range.ColumnWidth = 17;
                        var values = new object[rows.Count + 1, 1];
                        values[0, 0] = dateLabel + " " + periods[index] + "签名";
                        for (var row = 0; row < rows.Count; row++)
                        {
                            object number;
                            if (rows[row].TryGetValue("StudentNo", out number) &&
                                ManualPerson.IsStaffStudentNumber(Convert.ToString(number, CultureInfo.InvariantCulture)))
                                values[row + 1, 0] = "免签";
                        }
                        range.Value2 = values;
                        range.WrapText = true;
                    }
                    finally { if (index != 0) ReleaseComObject(target); }
                }

                ApplyPrintArea(sheet, lastRow, firstColumn + periods.Count - 1);
                pageSetup = sheet.PageSetup;
                dynamic print = pageSetup;
                print.PaperSize = 9;
                print.Orientation = 2;
                print.Zoom = false;
                print.FitToPagesWide = 1;
                print.FitToPagesTall = false;
                print.PrintTitleRows = "$1:$" + headerRow.ToString(CultureInfo.InvariantCulture);
            }
            finally
            {
                ReleaseComObject(pageSetup);
                ReleaseComObject(original);
            }
        }

        public bool ExportPdf(string outputPath, bool overwrite)
        {
            EnsureWorkbookOpen();

            if (string.IsNullOrWhiteSpace(outputPath))
            {
                throw new ArgumentException("PDF output path cannot be empty.", nameof(outputPath));
            }

            try
            {
                var directory = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrWhiteSpace(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                if (File.Exists(outputPath))
                {
                    if (!overwrite)
                    {
                        throw new IOException("PDF output file already exists: " + outputPath);
                    }

                    File.Delete(outputPath);
                }

                if (_exportOnlyTargetWorksheet)
                {
                    object worksheets = null;
                    object worksheet = null;
                    try
                    {
                        worksheets = ((dynamic)_workbook).Worksheets;
                        worksheet = ((dynamic)worksheets).Item(_exportWorksheetIndex);
                        ((dynamic)worksheet).ExportAsFixedFormat(0, outputPath);
                    }
                    finally
                    {
                        ReleaseComObject(worksheet);
                        ReleaseComObject(worksheets);
                    }
                }
                else
                {
                    dynamic workbook = _workbook;
                    workbook.ExportAsFixedFormat(0, outputPath);
                }
                return true;
            }
            catch (Exception ex)
            {
                throw new ExcelEngineException("Failed to export PDF.", ex);
            }
        }

        public bool SaveAs(string outputPath, bool overwrite)
        {
            EnsureWorkbookOpen();

            if (string.IsNullOrWhiteSpace(outputPath))
            {
                throw new ArgumentException("Output path cannot be empty.", nameof(outputPath));
            }

            try
            {
                var directory = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrWhiteSpace(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                if (File.Exists(outputPath))
                {
                    if (!overwrite)
                    {
                        throw new IOException("Output file already exists: " + outputPath);
                    }

                    File.Delete(outputPath);
                }

                dynamic workbook = _workbook;
                workbook.SaveAs(outputPath);
                return true;
            }
            catch (Exception ex)
            {
                throw new ExcelEngineException("Failed to save Excel output file.", ex);
            }
        }

        public void Close()
        {
            if (_closed)
            {
                return;
            }

            try
            {
                if (_workbook != null)
                {
                    dynamic workbook = _workbook;
                    workbook.Close(false);
                }
            }
            finally
            {
                ReleaseComObject(_workbook);
                _workbook = null;

                try
                {
                    if (_application != null)
                    {
                        dynamic app = _application;
                        app.Quit();
                    }
                }
                finally
                {
                    ReleaseComObject(_application);
                _application = null;
                _closed = true;
                _exportWorksheetIndex = 1;
                _exportOnlyTargetWorksheet = false;
                _limitPrintAreaToData = false;
                GC.Collect();
                    GC.WaitForPendingFinalizers();
                }
            }
        }

        public void Dispose()
        {
            Close();
        }

        private static void ApplyTableColumnLayout(
            dynamic sheet,
            int startRow,
            int startColumn,
            IList<IDictionary<string, object>> rows,
            IList<TableColumnDefinition> columns)
        {
            for (var index = 0; index < columns.Count; index++)
            {
                var definition = columns[index];
                var columnNumber = startColumn + index;
                object worksheetColumn = null;
                object firstCell = null;
                object lastCell = null;
                object dataRange = null;
                object font = null;
                try
                {
                    if (definition.Width > 0)
                    {
                        worksheetColumn = sheet.Columns.Item(columnNumber);
                        ((dynamic)worksheetColumn).ColumnWidth = definition.Width;
                    }

                    if (!string.IsNullOrWhiteSpace(definition.FontName) || definition.FontSize > 0)
                    {
                        firstCell = sheet.Cells[startRow, columnNumber];
                        lastCell = sheet.Cells[startRow + rows.Count - 1, columnNumber];
                        dataRange = sheet.Range[firstCell, lastCell];
                        font = ((dynamic)dataRange).Font;
                        if (!string.IsNullOrWhiteSpace(definition.FontName)) ((dynamic)font).Name = definition.FontName;
                        if (definition.FontSize > 0) ((dynamic)font).Size = definition.FontSize;
                    }

                    if (!string.IsNullOrWhiteSpace(definition.NonNumericFontName) || definition.NonNumericFontSize > 0)
                    {
                        for (var rowIndex = 0; rowIndex < rows.Count; rowIndex++)
                        {
                            object value;
                            rows[rowIndex].TryGetValue(definition.Name, out value);
                            decimal numericValue;
                            if (decimal.TryParse(Convert.ToString(value, CultureInfo.InvariantCulture), NumberStyles.Number,
                                CultureInfo.InvariantCulture, out numericValue)) continue;

                            object cell = null;
                            object cellFont = null;
                            try
                            {
                                cell = sheet.Cells[startRow + rowIndex, columnNumber];
                                cellFont = ((dynamic)cell).Font;
                                if (!string.IsNullOrWhiteSpace(definition.NonNumericFontName))
                                {
                                    ((dynamic)cellFont).Name = definition.NonNumericFontName;
                                }
                                if (definition.NonNumericFontSize > 0)
                                {
                                    ((dynamic)cellFont).Size = definition.NonNumericFontSize;
                                }
                            }
                            finally
                            {
                                ReleaseComObject(cellFont);
                                ReleaseComObject(cell);
                            }
                        }
                    }
                }
                finally
                {
                    ReleaseComObject(font);
                    ReleaseComObject(dataRange);
                    ReleaseComObject(lastCell);
                    ReleaseComObject(firstCell);
                    ReleaseComObject(worksheetColumn);
                }
            }
        }

        private static void ApplyPrintArea(dynamic sheet, int lastRow, int lastColumn)
        {
            object firstCell = null;
            object lastCell = null;
            object printRange = null;
            object pageSetup = null;
            try
            {
                firstCell = sheet.Cells[1, 1];
                lastCell = sheet.Cells[lastRow, lastColumn];
                printRange = sheet.Range[firstCell, lastCell];
                pageSetup = sheet.PageSetup;
                ((dynamic)pageSetup).PrintArea = ((dynamic)printRange).Address;
            }
            finally
            {
                ReleaseComObject(pageSetup);
                ReleaseComObject(printRange);
                ReleaseComObject(lastCell);
                ReleaseComObject(firstCell);
            }
        }

        private static object CreateSpreadsheetApplication()
        {
            var excelType = Type.GetTypeFromProgID("Excel.Application")
                            ?? Type.GetTypeFromProgID("Ket.Application");

            if (excelType == null)
            {
                throw new InvalidOperationException("Microsoft Excel or WPS spreadsheet COM automation was not detected.");
            }

            return Activator.CreateInstance(excelType);
        }

        private void EnsureWorkbookOpen()
        {
            if (_closed || _workbook == null)
            {
                throw new InvalidOperationException("Open an Excel template first.");
            }
        }

        private static void ReleaseComObject(object comObject)
        {
            if (comObject != null && Marshal.IsComObject(comObject))
            {
                Marshal.FinalReleaseComObject(comObject);
            }
        }
    }
}
