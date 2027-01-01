// Title: How to use WorkbookDesigner.SetDataSource to toggle conditional smart marker sections with a boolean variable in Aspose.Cells for C#
// Common Searches: Aspose.Cells C# set boolean variable for conditional smart markers | WorkbookDesigner SetDataSource example to hide or show a smart marker block | toggle visibility of a smart marker section using a ShowDetails flag in .NET | conditional smart markers based on a boolean flag in an Excel template | C# code sample for processing smart markers with a boolean variable
// Tags: WorkbookDesigner boolean variable binding | smart marker block visibility control | Excel conditional sections using Aspose.Cells | C# smart markers processing with flag | Aspose.Cells template variable toggling

using System;
using System.Data;
using Aspose.Cells;

namespace SmartMarkerConditionalDemo
{
    // This example demonstrates how to bind a boolean flag to a smart marker template using WorkbookDesigner.SetDataSource in Aspose.Cells for .NET. The flag controls the visibility of a conditional section delimited by '&=ShowDetails?' markers, producing two Excel files—one with the details rows shown and one with them hidden.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and add a template worksheet
                Workbook workbook = new Workbook();
                Worksheet templateSheet = workbook.Worksheets[0];
                templateSheet.Name = "Template";

                // Build the template with smart markers.
                // Row 1: Title
                templateSheet.Cells["A1"].PutValue("Sales Report");
                // Row 2: Header for details section
                templateSheet.Cells["A2"].PutValue("Details:");
                // Row 3: Start of conditional section (ShowDetails)
                templateSheet.Cells["A3"].PutValue("&=ShowDetails?");
                // Row 4: Data row 1 (Item and Price)
                templateSheet.Cells["A4"].PutValue("&=Item");
                templateSheet.Cells["B4"].PutValue("&=Price");
                // Row 5: Data row 2 (Item and Price)
                templateSheet.Cells["A5"].PutValue("&=Item");
                templateSheet.Cells["B5"].PutValue("&=Price");
                // Row 6: End of conditional section
                templateSheet.Cells["A6"].PutValue("&=ShowDetails?");

                // Prepare a DataTable that will be bound to the smart markers
                DataTable dt = new DataTable("Items");
                dt.Columns.Add("Item", typeof(string));
                dt.Columns.Add("Price", typeof(double));
                dt.Rows.Add("Apple", 1.20);
                dt.Rows.Add("Banana", 0.80);
                dt.Rows.Add("Orange", 1.50);

                // First run: ShowDetails = true (the details section will be visible)
                ProcessTemplate(workbook, dt, true, "Output_ShowDetails_True.xlsx");

                // Second run: ShowDetails = false (the details section will be hidden)
                // Reload the original template to avoid previous processing side‑effects
                Workbook workbookForFalse = new Workbook();
                workbookForFalse.Worksheets[0].Copy(templateSheet);
                ProcessTemplate(workbookForFalse, dt, false, "Output_ShowDetails_False.xlsx");

                Console.WriteLine("Processing completed. Check the generated Excel files.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="workbook">Workbook containing the template.</param>
        /// <param name="dataTable">Data source for the smart markers.</param>
        /// <param name="showDetails">Boolean flag controlling the visibility of the conditional section.</param>
        /// <param name="outputPath">File name for the generated workbook.</param>
        private static void ProcessTemplate(Workbook workbook, DataTable dataTable, bool showDetails, string outputPath)
        {
            try
            {
                // Initialize WorkbookDesigner with the workbook template
                WorkbookDesigner designer = new WorkbookDesigner(workbook);

                // Bind the DataTable as a data source
                designer.SetDataSource(dataTable);

                // Bind the boolean flag as a variable for conditional smart markers
                designer.SetDataSource("ShowDetails", showDetails);

                // Process the smart markers
                designer.Process();

                // Save the processed workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to process template for '{outputPath}': {ex.Message}");
                throw;
            }
        }
    }
}
