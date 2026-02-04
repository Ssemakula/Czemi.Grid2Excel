# Namespace #
	Czemi.GridExcel

# Classes #

## ExcelWriter ##
	bool SaveToExcel(this DataGridView dgv, string filename, 
			bool includeHeader = true, string worksheetname = "Sheet1")
	bool SaveToExcel(this DataTable dataTable, string filename,
            bool includeHeader = true, string worksheetName = "Sheet1", bool autoSizeColumns = true)
	bool SaveToExcel(this DataTable dataTable, string filename,
            string[] columnsToInclude, bool includeHeader = true, string worksheetName = "Sheet1")
	public static bool SaveMultipleToExcel(Dictionary<string, DataTable> dataTables,
			string filename, bool includeHeaders = true)
## ExcelReader ##
	bool ReadExcel(this DataGridView dgv, string excelFilePath, string? worksheetName = null)
	bool ReadExcel(this DataTable dataTable, string excelFilePath, string? worksheetName = null)
	
	### Depreciated ###
	void ReadExcelToDataGrid(this DataGridView dgv, string excelFilePath, string? worksheetName = null)
	DataTable? ReadExcelToDataTable(string excelFilePath, string? worksheetName = null)
	
## Configuration ##	
	void ConfigureCommand(this SqlCommand command, Dictionary<string, object>? parameters)
	string GetSqlErrorMessage(SqlException sqlEx, SqlConnection connection)
	
# Other Things #
 
 Licensed under [MIT Licence](https://opensource.org/license/mit)
 
  
