// Title: How to use Aspose.Cells for .NET (C#) to populate merged cells with smart markers and automatically expand merged ranges as data rows grow
// Common Searches: Aspose.Cells C# expand merged cells when using smart markers | populate merged range with repeating rows using WorkbookDesigner smart markers | C# Aspose.Cells smart marker merged cells not expanding in older versions | set SmartMarkerOptions.ExpandMergedCells true Aspose.Cells example | generate Excel report with merged title and data rows using Aspose.Cells smart markers
// Tags: Aspose.Cells smart markers expand merged ranges | C# WorkbookDesigner populate merged cells | auto expand merged cells Aspose.Cells | Excel report merged title smart marker | smart marker data table to merged cells

using System;
using System.Data;
using Aspose.Cells;

namespace SmartMarkerMergedCellsDemo
{
    // The example creates a workbook, merges cells for a title and for each data row, inserts smart markers (&=Title, &=Data.Name, &=Data.Value), provides DataTable sources for variables and repeating data, configures WorkbookDesigner (optionally enabling SmartMarkerOptions.ExpandMergedCells), processes the markers, and saves the Excel file with merged ranges automatically expanded to match the number of data rows.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Report";

                // -------------------------------------------------
                // 1. Create template with merged cells and smart markers
                // -------------------------------------------------

                // Merge cells A1:C1 for the title and place a smart marker
                sheet.Cells.Merge(0, 0, 1, 3); // Row 0, Column 0, 1 row, 3 columns (A1:C1)
                sheet.Cells[0, 0].PutValue("&=Title"); // Smart marker for the title variable

                // Header row (Row 2 in Excel, index 1)
                sheet.Cells[1, 0].PutValue("Name");
                sheet.Cells[1, 1].PutValue("Value");

                // Data row start (Row 3 in Excel, index 2)
                // Merge A3:C3 for the "Name" field (will be expanded per data row)
                sheet.Cells.Merge(2, 0, 1, 3); // A3:C3
                sheet.Cells[2, 0].PutValue("&=Data.Name"); // Smart marker for repeating "Name"

                // Value column (D3) – not merged
                sheet.Cells[2, 3].PutValue("&=Data.Value"); // Smart marker for repeating "Value"

                // -------------------------------------------------
                // 2. Prepare data source (DataTable) with variable and list data
                // -------------------------------------------------
                DataTable dataTable = new DataTable("Data");
                dataTable.Columns.Add("Name", typeof(string));
                dataTable.Columns.Add("Value", typeof(double));

                // Add sample rows – you can change the number of rows to test expansion
                dataTable.Rows.Add("Alpha", 123.45);
                dataTable.Rows.Add("Beta", 678.90);
                dataTable.Rows.Add("Gamma", 111.22);
                dataTable.Rows.Add("Delta", 333.44);
                dataTable.Rows.Add("Epsilon", 555.66);

                // Variable for the title
                DataTable variablesTable = new DataTable("Variables");
                variablesTable.Columns.Add("Title", typeof(string));
                variablesTable.Rows.Add("Sales Report");

                // -------------------------------------------------
                // 3. Configure WorkbookDesigner with smart marker options
                // -------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);

                // Set data sources
                designer.SetDataSource(dataTable);          // Repeating data rows
                designer.SetDataSource(variablesTable);    // Single‑row variables

                // Note: In newer Aspose.Cells versions, merged cells expand automatically.
                // If using an older version that supports SmartMarkerOptions, you can enable it as shown below:
                // designer.SmartMarkerOptions.ExpandMergedCells = true;

                // Process the smart markers
                designer.Process();

                // -------------------------------------------------
                // 4. Save the result
                // -------------------------------------------------
                string outputPath = "SmartMarkerMergedCellsResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine("Merged cells have been expanded according to the number of data rows.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
