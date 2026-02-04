using ClosedXML.Excel;
using ExcelDataReader;
using System;
using System.Collections.Generic;
using System.Data;
using System.Text;

namespace Czemi.GridExcel
{
    public static class ExcelReader
    {
        // File attribute flag for cloud placeholder files that need to be hydrated
        private const FileAttributes RecallOnDataAccess = (FileAttributes)0x00400000;

        static ExcelReader()
        {
            // Register the CodePagesEncodingProvider to support legacy encodings like Windows-1252
            // Required for reading .xls files with ExcelDataReader
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        }

        /// <summary>
        /// Populates the specified DataGridView with data from an Excel worksheet.
        /// </summary>
        /// <remarks>The method sets the DataSource property of the DataGridView to a DataTable containing
        /// the worksheet data. Existing data in the DataGridView will be replaced. The method does not perform
        /// validation on the Excel file format or worksheet existence; ensure the file and worksheet are accessible and
        /// valid before calling.</remarks>
        /// <param name="dgv">The DataGridView control to display the imported Excel data.</param>
        /// <param name="excelFilePath">The full path to the Excel file to read data from. Must not be null or empty.</param>
        /// <param name="worksheetName">The name of the worksheet to import. If null, the first worksheet in the Excel file is used.</param>
        public static bool ReadExcel(this DataGridView dgv, string excelFilePath, string? worksheetName = null)
        {
            if (dgv == null)
                throw new ArgumentNullException(nameof(dgv));

            if (!File.Exists(excelFilePath))
            {
                throw new FileNotFoundException("Excel file not found.", excelFilePath);
            }

            DataTable? dataTable;
            bool result = false;

            EnsureFileIsHydrated(excelFilePath);

            try
            {
                dataTable = ReadExcelToDataTable(excelFilePath, worksheetName);
                result = true;
            }
            catch (Exception ex)
            {
                throw new DataException("Error reading Excel file.", ex);
            }

            if (dataTable != null)
            {
                dgv.DataSource = dataTable;
            }
            return result;
        }

        /// <summary>
        /// For backward compatibility
        /// </summary>
        /// <param name="dgv"></param>
        /// <param name="excelFilePath"></param>
        /// <param name="worksheetName"></param>
        public static void ReadExcelToDataGrid(this DataGridView dgv, string excelFilePath, string? worksheetName = null)
        {
            _ = ReadExcel(dgv, excelFilePath, worksheetName);
        }

        /// <summary>
        /// Reads Excel file data into an existing DataTable
        /// </summary>
        /// <param name="dataTable">Target DataTable to fill with data</param>
        /// <param name="excelFilePath">Path to the Excel file</param>
        /// <param name="worksheetName">Optional worksheet name (uses first worksheet if null)</param>
        public static bool ReadExcel(this DataTable dataTable, string excelFilePath, string? worksheetName = null)
        {
            if (dataTable == null)
                throw new ArgumentNullException(nameof(dataTable));

            if (!File.Exists(excelFilePath))
            {
                throw new FileNotFoundException("Excel file not found.", excelFilePath);
            }

            bool result = false;

            EnsureFileIsHydrated(excelFilePath);

            string extension = Path.GetExtension(excelFilePath).ToLower();

            if (extension == ".xls")
            {
                result = ReadXlsFile(dataTable, excelFilePath, worksheetName);
            }
            else if (extension == ".xlsx" || extension == ".xlsm")
            {
                result = ReadXlsxFile(dataTable, excelFilePath, worksheetName);
            }
            else
            {
                throw new NotSupportedException($"Unsupported Excel file format: {extension}");
            }
            return result;
        }

        /// <summary>
        /// Reads Excel file and returns a new DataTable (original static method for backward compatibility)
        /// </summary>
        public static DataTable? ReadExcelToDataTable(string excelFilePath, string? worksheetName = null)
        {
            DataTable dataTable = new DataTable();
            dataTable.ReadExcel(excelFilePath, worksheetName);
            return dataTable;
        }

        /// <summary>
        /// Reads data from an Excel worksheet into a DataTable with automatic type detection
        /// </summary>
        /// <param name="dataTable">DataTable to populate with the Excel data</param>
        /// <param name="excelFilePath">Full path to the Excel file</param>
        /// <param name="worksheetName">Name of the worksheet to read</param>
        private static bool ReadXlsFile(DataTable dataTable, string excelFilePath, string? worksheetName = null)
        {
            bool mresult = false;
            using (var stream = File.Open(excelFilePath, FileMode.Open, FileAccess.Read))
            {
                using (var reader = ExcelReaderFactory.CreateBinaryReader(stream))
                {
                    var result = reader.AsDataSet(new ExcelDataSetConfiguration()
                    {
                        ConfigureDataTable = (_) => new ExcelDataTableConfiguration()
                        {
                            UseHeaderRow = true
                        }
                    });

                    DataTable? sourceTable = string.IsNullOrEmpty(worksheetName)
                        ? result.Tables[0]
                        : result.Tables[worksheetName];

                    if (sourceTable == null)
                    {
                        throw new ArgumentException($"Worksheet '{worksheetName}' not found in the workbook.");
                    }

                    foreach (DataColumn column in sourceTable.Columns)
                    {
                        dataTable.Columns.Add(column.ColumnName, column.DataType);
                    }

                    foreach (DataRow row in sourceTable.Rows)
                    {
                        dataTable.ImportRow(row);
                    }
                }
                mresult = true;
            }
            return mresult;
        }

        private static bool ReadXlsxFile(DataTable dataTable, string excelFilePath, string? worksheetName = null)
        {
            bool result = false;
            using (var workbook = new XLWorkbook(excelFilePath))
            {
                var worksheet = string.IsNullOrEmpty(worksheetName)
                    ? workbook.Worksheet(1)
                    : workbook.Worksheet(worksheetName);

                if (worksheet == null)
                {
                    throw new ArgumentException($"Worksheet '{worksheetName}' not found in the workbook.");
                }

                var firstRowUsed = worksheet.FirstRowUsed();
                var firstRow = firstRowUsed.RowNumber();
                var lastRow = worksheet.LastRowUsed().RowNumber();

                var headerRow = worksheet.Row(firstRow);
                var lastColumn = headerRow.LastCellUsed().Address.ColumnNumber;

                // Create columns
                for (int col = 1; col <= lastColumn; col++)
                {
                    var headerCell = headerRow.Cell(col);
                    string columnName = headerCell.GetValue<string>();

                    if (string.IsNullOrWhiteSpace(columnName))
                    {
                        columnName = $"Column{col}";
                    }

                    dataTable.Columns.Add(columnName);
                }

                // Detect column data types
                if (lastRow > firstRow)
                {
                    var sampleRow = worksheet.Row(firstRow + 1);

                    for (int col = 1; col <= lastColumn; col++)
                    {
                        var cell = sampleRow.Cell(col);
                        Type columnType = DetectCellType(cell);
                        dataTable.Columns[col - 1].DataType = columnType;
                    }
                }

                // Read data rows
                for (int row = firstRow + 1; row <= lastRow; row++)
                {
                    var dataRow = dataTable.NewRow();

                    for (int col = 1; col <= lastColumn; col++)
                    {
                        var cell = worksheet.Cell(row, col);
                        dataRow[col - 1] = GetCellValue(cell, dataTable.Columns[col - 1].DataType);
                    }

                    dataTable.Rows.Add(dataRow);
                }
                result = true;
            }
            return result;
        }

        /// <summary>
        /// Detects the data type of a cell
        /// </summary>
        private static Type DetectCellType(IXLCell cell)
        {
            if (cell.IsEmpty())
            {
                return typeof(string);
            }

            switch (cell.DataType)
            {
                case XLDataType.Number:
                    // Check if it's a whole number or decimal
                    var numValue = cell.GetValue<double>();
                    if (numValue % 1 == 0 && numValue >= int.MinValue && numValue <= int.MaxValue)
                    {
                        return typeof(int);
                    }
                    else if (numValue >= long.MinValue && numValue <= long.MaxValue && numValue % 1 == 0)
                    {
                        return typeof(long);
                    }
                    return typeof(double);

                case XLDataType.Boolean:
                    return typeof(bool);

                case XLDataType.DateTime:
                    return typeof(DateTime);

                case XLDataType.TimeSpan:
                    return typeof(TimeSpan);

                case XLDataType.Text:
                default:
                    return typeof(string);
            }
        }

        /// <summary>
        /// Gets the cell value and converts it to the specified type
        /// </summary>
        private static object GetCellValue(IXLCell cell, Type targetType)
        {
            if (cell.IsEmpty())
            {
                return DBNull.Value;
            }

            try
            {
                if (targetType == typeof(string))
                {
                    return cell.GetValue<string>();
                }
                else if (targetType == typeof(int))
                {
                    return cell.GetValue<int>();
                }
                else if (targetType == typeof(long))
                {
                    return cell.GetValue<long>();
                }
                else if (targetType == typeof(double))
                {
                    return cell.GetValue<double>();
                }
                else if (targetType == typeof(decimal))
                {
                    return cell.GetValue<decimal>();
                }
                else if (targetType == typeof(bool))
                {
                    return cell.GetValue<bool>();
                }
                else if (targetType == typeof(DateTime))
                {
                    return cell.GetValue<DateTime>();
                }
                else if (targetType == typeof(TimeSpan))
                {
                    return cell.GetValue<TimeSpan>();
                }
                else
                {
                    return cell.GetValue<string>();
                }
            }
            catch
            {
                // If conversion fails, return DBNull
                return DBNull.Value;
            }
        }

        /// <summary>
        /// Checks if a file is a cloud placeholder and triggers hydration if needed
        /// </summary>
        private static void EnsureFileIsHydrated(string filePath)
        {
            try
            {
                var fileInfo = new FileInfo(filePath);

                // Check if file has the RecallOnDataAccess attribute (cloud placeholder)
                if ((fileInfo.Attributes & RecallOnDataAccess) != 0)
                {
                    // Trigger hydration by reading the file
                    using (var stream = File.OpenRead(filePath))
                    {
                        // Read a small portion to trigger cloud download
                        byte[] buffer = new byte[1];
                        stream.Read(buffer, 0, 1);

                        // Seek to the end to ensure the entire file is hydrated
                        if (stream.Length > 1)
                        {
                            stream.Seek(-1, SeekOrigin.End);
                            stream.Read(buffer, 0, 1);
                        }
                    }

                    // Wait briefly for hydration to complete
                    System.Threading.Thread.Sleep(100);
                }
            }
            catch (IOException ex) when (ex.Message.Contains("cloud file provider"))
            {
                throw new IOException(
                    $"Unable to access the file '{filePath}'. " +
                    "The file appears to be stored in cloud storage (e.g., OneDrive) but the cloud provider is not available. " +
                    "Please ensure you are connected to the internet and the cloud storage service is running, " +
                    "or manually download the file to your local drive.",
                    ex);
            }
            catch (Exception)
            {
                // Ignore other exceptions; file may not be a cloud placeholder
            }
        }
    }
}
