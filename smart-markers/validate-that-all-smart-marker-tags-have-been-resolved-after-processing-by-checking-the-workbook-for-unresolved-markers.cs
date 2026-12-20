// Title: Check for unresolved smart markers after processing an Excel workbook with Aspose.Cells WorkbookDesigner in C#
// Common Searches: C# Aspose.Cells how to verify that all smart markers are resolved after processing | using WorkbookDesigner GetSmartMarkers to find remaining smart markers in an Excel file | detect leftover smart markers in a processed .xlsx file with Aspose.Cells | Aspose.Cells process smart markers without preserving unknown tags and validate | retrieve unresolved smart marker list after Aspose.Cells Designer.Process call
// Tags: Aspose.Cells WorkbookDesigner GetSmartMarkers method | smart marker resolution check C# | process smart markers while discarding unknown tags | unresolved smart markers detection in Excel | Aspose.Cells smart marker validation workflow

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace SmartMarkerValidation
{
    // Loads an Excel template containing smart markers, binds a DataTable as the data source, processes the markers without preserving unknown tags, uses GetSmartMarkers to retrieve any unresolved markers, reports the result, and saves the processed workbook.
    class Program
    {
        /// <param name="args">
        /// args[0] (optional) – Path to the Excel template that contains smart markers.
        /// args[1] (optional) – Path where the processed workbook will be saved.
        /// </param>
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string templatePath = args.Length > 0 ? args[0] : "SmartMarkerTemplate.xlsx";
            string outputPath   = args.Length > 1 ? args[1] : "ProcessedWorkbook.xlsx";

            // Verify that the template file exists
            if (!File.Exists(templatePath))
            {
                Console.WriteLine($"Error: Template file \"{templatePath}\" does not exist.");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // 1. Load the workbook that contains smart markers
                // ------------------------------------------------------------
                var designer = new WorkbookDesigner();
                designer.Workbook = new Workbook(templatePath);

                // ------------------------------------------------------------
                // 2. Prepare a data source that matches the smart markers
                // ------------------------------------------------------------
                var data = new DataTable("Employees");
                data.Columns.Add("Name", typeof(string));
                data.Columns.Add("Age", typeof(int));
                data.Columns.Add("Department", typeof(string));

                data.Rows.Add("Alice Johnson", 30, "Finance");
                data.Rows.Add("Bob Smith", 45, "Engineering");
                data.Rows.Add("Carol White", 28, "Marketing");

                // Bind the data source to the designer.
                designer.SetDataSource(data);

                // ------------------------------------------------------------
                // 3. Process the smart markers
                // ------------------------------------------------------------
                // false = do not preserve unrecognized markers
                designer.Process(false);

                // ------------------------------------------------------------
                // 4. Validate that all smart markers have been resolved
                // ------------------------------------------------------------
                // GetSmartMarkers returns an array of unresolved marker strings.
                string[] remainingMarkers = designer.GetSmartMarkers();

                if (remainingMarkers == null || remainingMarkers.Length == 0)
                {
                    Console.WriteLine("Success: All smart markers have been resolved.");
                }
                else
                {
                    Console.WriteLine($"Warning: {remainingMarkers.Length} smart marker(s) remain unresolved.");
                    for (int i = 0; i < remainingMarkers.Length; i++)
                    {
                        Console.WriteLine($"  Marker {i + 1}: {remainingMarkers[i]}");
                    }
                }

                // ------------------------------------------------------------
                // 5. Save the processed workbook (even if unresolved markers exist)
                // ------------------------------------------------------------
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Processed workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any exception that occurs during processing
                Console.WriteLine("An exception occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
