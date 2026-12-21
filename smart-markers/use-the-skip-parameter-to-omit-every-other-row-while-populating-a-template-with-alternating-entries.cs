// Title: Using Aspose.Cells smart markers skip=1 to insert alternating rows from a DataTable in C#
// Common Searches: Aspose.Cells skip parameter example for inserting every other row in Excel | C# WorkbookDesigner populate alternating rows with smart markers | How to bind a DataTable to a smart marker template with skip=1 in Aspose.Cells | Create Excel template that skips rows using Aspose.Cells smart markers | Smart markers skip=1 usage with DataTable source in C#
// Tags: Aspose.Cells smart markers row skipping | WorkbookDesigner alternate row insertion | C# DataTable binding to smart markers | Excel template skip rows Aspose.Cells | populate every other row using smart markers

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

// The example builds a DataTable of employee records, creates an in‑memory Excel template with smart markers that include the syntax '&=Employees.Column:skip=1', and uses WorkbookDesigner to bind the DataTable and process the template. The skip=1 parameter causes only every second row to be filled, producing an alternating‑row output saved as 'AlternatingEntries.xlsx'. The code then reloads the file to verify the populated rows.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Prepare sample data (DataTable) with several rows
            // ------------------------------------------------------------
            DataTable dt = new DataTable("Employees");
            dt.Columns.Add("Name", typeof(string));
            dt.Columns.Add("Age", typeof(int));

            dt.Rows.Add("Alice", 30);
            dt.Rows.Add("Bob", 25);
            dt.Rows.Add("Charlie", 28);
            dt.Rows.Add("Diana", 32);
            dt.Rows.Add("Ethan", 27);
            dt.Rows.Add("Fiona", 31);

            // ------------------------------------------------------------
            // 2. Build a template workbook in memory
            //    The smart markers include the skip parameter (skip=1) to
            //    populate every other row (i.e., omit every second row).
            // ------------------------------------------------------------
            Workbook templateWb = new Workbook();
            Worksheet sheet = templateWb.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header row
            cells["A1"].PutValue("Name");
            cells["B1"].PutValue("Age");

            // Row with smart markers and skip parameter
            // Syntax: &=TableName.ColumnName:skip=1
            cells["A2"].PutValue("&=Employees.Name:skip=1");
            cells["B2"].PutValue("&=Employees.Age:skip=1");

            // ------------------------------------------------------------
            // 3. Use WorkbookDesigner to bind the data source and process
            // ------------------------------------------------------------
            WorkbookDesigner designer = new WorkbookDesigner();
            designer.Workbook = templateWb;
            designer.SetDataSource(dt);
            designer.Process(); // Expands the smart markers respecting skip=1

            // ------------------------------------------------------------
            // 4. Save the result and display a simple verification
            // ------------------------------------------------------------
            string outputPath = "AlternatingEntries.xlsx";
            designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
            Console.WriteLine("Rows populated (every other row should contain data):");

            // Load the saved workbook to read back values for verification
            if (File.Exists(outputPath))
            {
                Workbook resultWb = new Workbook(outputPath);
                Worksheet resultSheet = resultWb.Worksheets[0];
                Cells resultCells = resultSheet.Cells;

                // Determine the used range
                int maxRow = resultCells.MaxDataRow;
                for (int row = 0; row <= maxRow; row++)
                {
                    string name = resultCells[row, 0].StringValue;
                    string age = resultCells[row, 1].StringValue;
                    Console.WriteLine($"Row {row + 1}: Name = '{name}', Age = '{age}'");
                }
            }
            else
            {
                Console.WriteLine($"Error: The file '{outputPath}' was not found.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
