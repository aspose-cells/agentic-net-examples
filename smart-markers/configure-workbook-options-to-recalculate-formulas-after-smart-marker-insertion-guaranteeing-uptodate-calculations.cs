// Title: How to recalculate Excel formulas after inserting smart markers with Aspose.Cells in C#
// Common Searches: Aspose.Cells C# recalculate formulas after WorkbookDesigner processes smart markers | C# example to update LEN formula values after smart marker expansion using Aspose.Cells | How to force formula evaluation in an Excel file after smart marker replacement with Aspose.Cells | Calculate Excel formulas automatically after smart marker data binding in .NET | Ensure up‑to‑date calculations when using smart markers in Aspose.Cells workbook
// Tags: smart marker formula recalculation Aspose.Cells | WorkbookDesigner calculate formulas C# | Aspose.Cells recalc after smart marker processing | Excel LEN formula update after smart marker expansion | set workbook options for formula evaluation Aspose.Cells

using System;
using System.Data;
using Aspose.Cells;

namespace SmartMarkerRecalcDemo
{
    // This example creates a workbook, places a smart marker '&=Name' in cell A2, adds a LEN formula in B2, binds a DataTable as the data source, processes the smart markers with WorkbookDesigner, calls CalculateFormula to refresh all formulas, and saves the updated Excel file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            const string outputPath = "SmartMarkerResult.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and add a worksheet with smart markers
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                // Place a smart marker in cell A2. The marker will be replaced by data from the "Name" column.
                sheet.Cells["A2"].PutValue("&=Name");

                // Put a header for clarity
                sheet.Cells["A1"].PutValue("Name");
                sheet.Cells["B1"].PutValue("Name Length");

                // Add a formula that calculates the length of the name placed by the smart marker.
                // This formula will reference the cell where the smart marker is expanded.
                sheet.Cells["B2"].Formula = "=LEN(A2)";

                // ------------------------------------------------------------
                // 2. Prepare the data source (DataTable) for the smart marker
                // ------------------------------------------------------------
                DataTable dt = new DataTable("Employees");
                dt.Columns.Add("Name", typeof(string));
                dt.Rows.Add("Alice");
                dt.Rows.Add("Bob");
                dt.Rows.Add("Charlie");

                // ------------------------------------------------------------
                // 3. Configure WorkbookDesigner and bind the data source
                // ------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                designer.SetDataSource(dt);

                // ------------------------------------------------------------
                // 4. Process the smart markers
                // ------------------------------------------------------------
                designer.Process();

                // ------------------------------------------------------------
                // 5. Ensure formulas are calculated after processing
                // ------------------------------------------------------------
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // 6. Save the resulting workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Sample output values:");
                for (int row = 1; row <= dt.Rows.Count; row++)
                {
                    string name = sheet.Cells[$"A{row + 1}"].StringValue;
                    string length = sheet.Cells[$"B{row + 1}"].StringValue;
                    Console.WriteLine($"Row {row}: Name = {name}, Length = {length}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
