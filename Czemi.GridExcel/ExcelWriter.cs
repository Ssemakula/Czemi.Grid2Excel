using ClosedXML.Excel;
using Czemi.NotifyMsg;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Text;

namespace Czemi.GridExcel
{
    public static class ExcelWriter
    {
        /// <summary>
        /// Saves DataGridView to Excel file
        /// (<paramref name="filename"/>).
        /// </summary>
        /// <param name="dgv"></param>
        /// <param name="filename">Filename (full or relative path)</param>
        /// <param name="includeHeader">specifies if headers are required. Defaults to true</param>
        /// <param name="worksheetname">Worksheet name. Defaults to Sheet1</param>
        /// <returns></returns>
        public static bool SaveToExcel(this DataGridView dgv, string filename, bool includeHeader = true, string worksheetname = "Sheet1")
        {
            if (dgv == null)
                throw new ArgumentNullException(nameof(dgv));

            if (string.IsNullOrWhiteSpace(filename))
                return false;

            // Ensure directory exists
            var dir = Path.GetDirectoryName(filename);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                Directory.CreateDirectory(dir);

            // Figure out which columns to export
            var visibleColumns = dgv.Columns
                .Cast<DataGridViewColumn>()
                .Where(c => c.Visible)
                .OrderBy(c => c.DisplayIndex)
                .ToList();

            if (visibleColumns.Count == 0)
                return false;

            try
            {
                using (var wb = new XLWorkbook())
                {
                    var ws = wb.Worksheets.Add(
                        string.IsNullOrWhiteSpace(worksheetname) ? "Sheet1" : worksheetname);

                    int currentRow = 1;
                    int currentCol = 1;

                    // Write header row
                    if (includeHeader)
                    {
                        foreach (var col in visibleColumns)
                        {
                            ws.Cell(currentRow, currentCol)
                              .Value = col.HeaderText;
                            currentCol++;
                        }

                        // Apply bold style to header row (optional)
                        ws.Range(1, 1, 1, visibleColumns.Count)
                          .Style.Font.SetBold();

                        // Apply autofilter to header row
                        ws.Range(1, 1, 1, visibleColumns.Count)
                          .SetAutoFilter();

                        currentRow++;
                    }

                    // Write data rows
                    foreach (DataGridViewRow dgvRow in dgv.Rows)
                    {
                        // skip the 'new row' at bottom
                        if (dgvRow.IsNewRow)
                            continue;

                        currentCol = 1;
                        foreach (var col in visibleColumns)
                        {
                            var cell = ws.Cell(currentRow, currentCol);

                            // grab the cell value; you might want to format dates/numbers etc.
                            var raw = dgvRow.Cells[col.Index].Value;

                            if (raw == null || raw == DBNull.Value)
                            {
                                //cell.Value = string.Empty;
                            }
                            else
                            {
                                // Handle different types explicitly
                                switch (raw)
                                {
                                    case DateTime dt:
                                        cell.Value = dt;
                                        break;

                                    case int i:
                                        cell.Value = i;
                                        break;

                                    case long l:
                                        cell.Value = l;
                                        break;

                                    case double d:
                                        cell.Value = d;
                                        break;

                                    case decimal dec:
                                        cell.Value = (double)dec; // Excel prefers double over decimal
                                        break;

                                    case float f:
                                        cell.Value = (double)f; // Excel prefers double over float
                                        break;

                                    case bool b:
                                        cell.Value = b;
                                        break;

                                    default:
                                        cell.Value = raw.ToString();  // Fallback for other types
                                        break;
                                }
                            }

                            currentCol++;
                        }
                        currentRow++;
                    }

                    // Optionally, you can adjust column widths to fit content:
                    ws.Columns(1, visibleColumns.Count).AdjustToContents();

                    wb.SaveAs(filename);
                    NotifyMessage.Notify($"Saved to file {filename}");
                }
                return true;
            }
            catch
            {
                // you could log the exception if you want
                return false;
            }
        }

        /// <summary>
        /// Saves a DataTable to an Excel file
        /// </summary>
        /// <param name="dataTable">The DataTable to export</param>
        /// <param name="filename">Full path to the Excel file</param>
        /// <param name="includeHeader">Include column headers in the export</param>
        /// <param name="worksheetName">Name of the Excel worksheet</param>
        /// <param name="autoSizeColumns">Automatically adjust column widths to fit content</param>
        /// <returns>True if successful, False otherwise</returns>
        public static bool SaveToExcel(this DataTable dataTable, string filename,
            bool includeHeader = true, string worksheetName = "Sheet1", bool autoSizeColumns = true)
        {
            if (dataTable == null)
                throw new ArgumentNullException(nameof(dataTable));

            if (string.IsNullOrWhiteSpace(filename))
                throw new ArgumentException("Filename cannot be null or empty", nameof(filename));

            // Ensure directory exists
            string directory = Path.GetDirectoryName(filename);
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                Directory.CreateDirectory(directory);

            if (dataTable.Rows.Count == 0 && dataTable.Columns.Count == 0)
            {
                // Empty table - could still create file if needed
                // return CreateEmptyExcelFile(filename, worksheetName);
            }

            try
            {
                using (var workbook = new XLWorkbook())
                {
                    // Create worksheet with the specified name or default
                    string sheetName = string.IsNullOrWhiteSpace(worksheetName) ?
                        "Sheet1" : worksheetName;

                    var worksheet = workbook.Worksheets.Add(sheetName);

                    int currentRow = 1;

                    // Write header row
                    if (includeHeader)
                    {
                        for (int col = 0; col < dataTable.Columns.Count; col++)
                        {
                            var cell = worksheet.Cell(currentRow, col + 1);
                            cell.Value = dataTable.Columns[col].ColumnName;

                            // Apply header formatting
                            cell.Style.Font.Bold = true;
                            cell.Style.Fill.BackgroundColor = XLColor.LightGray;
                            cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                        }

                        // Apply autofilter to header row
                        if (dataTable.Columns.Count > 0)
                        {
                            worksheet.Range(1, 1, 1, dataTable.Columns.Count).SetAutoFilter();
                        }

                        currentRow++;
                    }

                    // Write data rows
                    for (int row = 0; row < dataTable.Rows.Count; row++)
                    {
                        DataRow dataRow = dataTable.Rows[row];

                        for (int col = 0; col < dataTable.Columns.Count; col++)
                        {
                            var cell = worksheet.Cell(currentRow, col + 1);
                            object value = dataRow[col];

                            SetCellValueWithFormatting(cell, value, dataTable.Columns[col].DataType);
                        }

                        currentRow++;
                    }

                    // Auto-size columns if requested
                    if (autoSizeColumns && dataTable.Columns.Count > 0)
                    {
                        worksheet.Columns(1, dataTable.Columns.Count).AdjustToContents();
                    }

                    // Apply data validation for specific data types
                    ApplyDataValidation(worksheet, dataTable);

                    // Save the workbook
                    workbook.SaveAs(filename);

                    return true;
                }
            }
            catch (Exception ex)
            {
                // Log the exception (in real application, use proper logging)
                System.Diagnostics.Debug.WriteLine($"Error saving DataTable to Excel: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// Saves a DataTable to Excel with column selection
        /// </summary>
        /// <param name="dataTable">The DataTable to export</param>
        /// <param name="filename">Full path to the Excel file</param>
        /// <param name="columnsToInclude">Array of column names to include (null = all columns)</param>
        /// <param name="includeHeader">Include column headers</param>
        /// <param name="worksheetName">Name of the worksheet</param>
        /// <returns>True if successful</returns>
        public static bool SaveToExcel(this DataTable dataTable, string filename,
            string[] columnsToInclude, bool includeHeader = true, string worksheetName = "Sheet1")
        {
            if (dataTable == null)
                throw new ArgumentNullException(nameof(dataTable));

            if (columnsToInclude == null || columnsToInclude.Length == 0)
            {
                // Export all columns
                return dataTable.SaveToExcel(filename, includeHeader, worksheetName);
            }

            // Create a filtered DataTable with only the specified columns
            DataTable filteredTable = new DataTable(dataTable.TableName);

            foreach (string columnName in columnsToInclude)
            {
                if (dataTable.Columns.Contains(columnName))
                {
                    filteredTable.Columns.Add(columnName, dataTable.Columns[columnName].DataType);
                }
            }

            if (filteredTable.Columns.Count == 0)
            {
                throw new ArgumentException("None of the specified columns exist in the DataTable");
            }

            // Copy data
            foreach (DataRow row in dataTable.Rows)
            {
                DataRow newRow = filteredTable.NewRow();
                foreach (DataColumn column in filteredTable.Columns)
                {
                    newRow[column.ColumnName] = row[column.ColumnName];
                }
                filteredTable.Rows.Add(newRow);
            }

            // Export the filtered table
            return filteredTable.SaveToExcel(filename, includeHeader, worksheetName);
        }

        /// <summary>
        /// Saves multiple DataTables to a single Excel file with multiple worksheets
        /// </summary>
        /// <param name="dataTables">Dictionary of DataTables with sheet names as keys</param>
        /// <param name="filename">Full path to the Excel file</param>
        /// <param name="includeHeaders">Include column headers for all sheets</param>
        /// <returns>True if successful</returns>
        public static bool SaveMultipleToExcel(Dictionary<string, DataTable> dataTables,
            string filename, bool includeHeaders = true)
        {
            if (dataTables == null || dataTables.Count == 0)
                throw new ArgumentException("DataTables dictionary cannot be null or empty");

            try
            {
                using (var workbook = new XLWorkbook())
                {
                    foreach (var kvp in dataTables)
                    {
                        string sheetName = GetValidWorksheetName(kvp.Key);
                        var worksheet = workbook.Worksheets.Add(sheetName);

                        // Export this DataTable to the worksheet
                        ExportDataTableToWorksheet(kvp.Value, worksheet, includeHeaders);
                    }

                    workbook.SaveAs(filename);
                    return true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error saving multiple DataTables to Excel: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// Sets cell value with appropriate Excel formatting based on data type
        /// </summary>
        private static void SetCellValueWithFormatting(IXLCell cell, object value, Type dataType)
        {
            if (value == null || value == DBNull.Value)
            {
                cell.Value = string.Empty;
                return;
            }

            try
            {
                // Handle different data types with appropriate Excel formatting
                switch (value)
                {
                    case DateTime dateTime:
                        cell.Value = dateTime;
                        cell.Style.DateFormat.Format = GetDateTimeFormat(dateTime);
                        break;

                    case TimeSpan timeSpan:
                        cell.Value = timeSpan;
                        cell.Style.NumberFormat.Format = "hh:mm:ss";
                        break;

                    case decimal decimalValue:
                        cell.Value = (double)decimalValue; // Excel works better with double for decimals
                        cell.Style.NumberFormat.Format = "#,##0.00";
                        break;

                    case double doubleValue:
                        cell.Value = doubleValue;
                        cell.Style.NumberFormat.Format = "#,##0.00";
                        break;

                    case float floatValue:
                        cell.Value = (double)floatValue;
                        cell.Style.NumberFormat.Format = "#,##0.00";
                        break;

                    case int intValue:
                        cell.Value = intValue;
                        cell.Style.NumberFormat.NumberFormatId = 3; // Number with thousand separator
                        break;

                    case long longValue:
                        cell.Value = longValue;
                        cell.Style.NumberFormat.NumberFormatId = 3;
                        break;

                    case bool boolValue:
                        cell.Value = boolValue;
                        break;

                    case string stringValue:
                        cell.Value = stringValue;
                        // Detect if string is actually a number and format accordingly
                        if (decimal.TryParse(stringValue, out decimal parsedDecimal))
                        {
                            cell.Value = (double)parsedDecimal;
                            cell.Style.NumberFormat.Format = "#,##0.00";
                        }
                        break;

                    default:
                        // For other types, use string representation
                        cell.Value = value.ToString();
                        break;
                }
            }
            catch
            {
                // Fallback to string representation
                cell.Value = value?.ToString() ?? string.Empty;
            }
        }

        /// <summary>
        /// Applies data validation based on column data types
        /// </summary>
        private static void ApplyDataValidation(IXLWorksheet worksheet, DataTable dataTable, bool includeHeader = true)
        {
            for (int col = 0; col < dataTable.Columns.Count; col++)
            {
                DataColumn column = dataTable.Columns[col];

                if (column.DataType == typeof(DateTime))
                {
                    // Get the entire column as a range
                    var columnRange = worksheet.Column(col + 1);

                    // Apply date format to the entire column
                    columnRange.Style.DateFormat.Format = GetDateTimeFormat(DateTime.Now);

                    // Or apply to specific rows if you want to avoid formatting empty cells
                    int startRow = includeHeader ? 2 : 1; // Skip header if present
                    int endRow = dataTable.Rows.Count + (includeHeader ? 1 : 0);

                    if (endRow >= startRow)
                    {
                        worksheet.Range(startRow, col + 1, endRow, col + 1)
                                 .Style.DateFormat.Format = GetDateTimeFormat(DateTime.Now);
                    }
                }
                else if (column.DataType == typeof(int) || column.DataType == typeof(decimal) ||
                         column.DataType == typeof(double) || column.DataType == typeof(float))
                {
                    // Apply number format
                    var columnRange = worksheet.Column(col + 1);
                    columnRange.Style.NumberFormat.Format = "#,##0.00";
                }
            }
        }

        /// <summary>
        /// Gets appropriate Excel date/time format based on the DateTime value
        /// </summary>
        private static string GetDateTimeFormat(DateTime dateTime)
        {
            if (dateTime.TimeOfDay == TimeSpan.Zero)
                return "dd/MM/yyyy"; // Date only
            else if (dateTime.Date == DateTime.MinValue.Date)
                return "hh:mm:ss"; // Time only
            else
                return "dd/MM/yyyy hh:mm:ss"; // Date and time
        }

        /// <summary>
        /// Exports a DataTable to a specific worksheet
        /// </summary>
        private static void ExportDataTableToWorksheet(DataTable dataTable, IXLWorksheet worksheet, bool includeHeader)
        {
            int currentRow = 1;

            // Write header row
            if (includeHeader)
            {
                for (int col = 0; col < dataTable.Columns.Count; col++)
                {
                    worksheet.Cell(currentRow, col + 1).Value = dataTable.Columns[col].ColumnName;
                    worksheet.Cell(currentRow, col + 1).Style.Font.Bold = true;
                }
                currentRow++;
            }

            // Write data rows
            for (int row = 0; row < dataTable.Rows.Count; row++)
            {
                DataRow dataRow = dataTable.Rows[row];

                for (int col = 0; col < dataTable.Columns.Count; col++)
                {
                    var cell = worksheet.Cell(currentRow, col + 1);
                    object value = dataRow[col];

                    SetCellValueWithFormatting(cell, value, dataTable.Columns[col].DataType);
                }

                currentRow++;
            }

            // Auto-size columns
            if (dataTable.Columns.Count > 0)
            {
                worksheet.Columns(1, dataTable.Columns.Count).AdjustToContents();
            }
        }

        /// <summary>
        /// Ensures worksheet name is valid (Excel has restrictions on sheet names)
        /// </summary>
        private static string GetValidWorksheetName(string proposedName)
        {
            if (string.IsNullOrWhiteSpace(proposedName))
                return "Sheet1";

            // Remove invalid characters
            string validName = proposedName
                .Replace(":", "")
                .Replace("\\", "")
                .Replace("/", "")
                .Replace("?", "")
                .Replace("*", "")
                .Replace("[", "")
                .Replace("]", "");

            // Trim to max 31 characters (Excel limit)
            if (validName.Length > 31)
                validName = validName.Substring(0, 31);

            // Ensure not empty after cleaning
            if (string.IsNullOrWhiteSpace(validName))
                validName = "Sheet1";

            return validName;
        }

        /// <summary>
        /// Creates an empty Excel file with a single worksheet
        /// </summary>
        private static bool CreateEmptyExcelFile(string filename, string worksheetName = "Sheet1")
        {
            try
            {
                using (var workbook = new XLWorkbook())
                {
                    workbook.Worksheets.Add(worksheetName);
                    workbook.SaveAs(filename);
                    return true;
                }
            }
            catch
            {
                return false;
            }
        }
    }
}
