// Title: C# ISmartMarkerCallBack example that doubles numeric cells and appends text to strings after smart marker processing in Aspose.Cells
// Common Searches: how to use ISmartMarkerCallBack in Aspose.Cells to change cell values after processing | c# smart marker callback double numeric values in generated Excel file | append suffix to string cells in Aspose.Cells smart marker callback | modify workbook cells in post‑smart‑marker step using Aspose.Cells Designer | example of setting WorkbookDesigner.CallBack for custom cell handling in C#
// Tags: ISmartMarkerCallBack cell value transformation | post‑processing smart markers Aspose.Cells | double numeric cells callback C# | append suffix to string cells Aspose.Cells | WorkbookDesigner custom callback example

using System;
using System.Data;
using Aspose.Cells;

namespace SmartMarkerCallbackDemo
{
    // Callback implementation that modifies cell values after each smart marker is processed
    // The sample shows how to implement ISmartMarkerCallBack in C# to modify cells after each smart marker is processed. The callback doubles numeric values and appends a suffix to string values. A template workbook with smart markers is created, a DataTable supplies the data, the callback is attached to WorkbookDesigner, the markers are processed, and the final workbook is saved.
    public class CellValueModifierCallback : ISmartMarkerCallBack
    {
        private readonly Workbook _workbook;

        public CellValueModifierCallback(Workbook workbook)
        {
            _workbook = workbook ?? throw new ArgumentNullException(nameof(workbook));
        }

        public void Process(int sheetIndex, int rowIndex, int colIndex, string tableName, string columnName)
        {
            try
            {
                Worksheet sheet = _workbook.Worksheets[sheetIndex];
                Cell cell = sheet.Cells[rowIndex, colIndex];

                // Example modification:
                // - If the cell contains a numeric value, double it.
                // - If the cell contains a string, append a suffix.
                if (cell.Type == CellValueType.IsNumeric)
                {
                    double original = cell.DoubleValue;
                    cell.PutValue(original * 2);
                }
                else if (cell.Type == CellValueType.IsString)
                {
                    string original = cell.StringValue;
                    cell.PutValue($"{original} (processed)");
                }
                // For other types (date, bool, etc.) you can add additional logic if needed.
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Callback error at Sheet:{sheetIndex} Row:{rowIndex} Col:{colIndex} - {ex.Message}");
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output workbook
            const string outputPath = "SmartMarkerProcessed.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a template workbook that contains smart markers
                // ------------------------------------------------------------
                Workbook templateWorkbook = new Workbook();
                Worksheet templateSheet = templateWorkbook.Worksheets[0];
                Cells cells = templateSheet.Cells;

                // Smart markers using the syntax &=$Table.Column
                cells["A1"].PutValue("&=$People.Name");
                cells["B1"].PutValue("&=$People.Age");
                cells["A2"].PutValue("&=$People.Name");
                cells["B2"].PutValue("&=$People.Age");

                // ------------------------------------------------------------
                // 2. Prepare a data source (DataTable) for the smart markers
                // ------------------------------------------------------------
                DataTable peopleTable = new DataTable("People");
                peopleTable.Columns.Add("Name", typeof(string));
                peopleTable.Columns.Add("Age", typeof(int));

                peopleTable.Rows.Add("Alice", 30);
                peopleTable.Rows.Add("Bob", 45);
                peopleTable.Rows.Add("Charlie", 28);

                // ------------------------------------------------------------
                // 3. Set up WorkbookDesigner, assign data source and callback
                // ------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner();
                designer.Workbook = templateWorkbook;

                // Assign the data source
                designer.SetDataSource(peopleTable);

                // Attach the callback that will modify cell values after processing
                designer.CallBack = new CellValueModifierCallback(designer.Workbook);

                // ------------------------------------------------------------
                // 4. Process smart markers (the callback will be invoked for each cell)
                // ------------------------------------------------------------
                designer.Process();

                // ------------------------------------------------------------
                // 5. Save the resulting workbook
                // ------------------------------------------------------------
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
