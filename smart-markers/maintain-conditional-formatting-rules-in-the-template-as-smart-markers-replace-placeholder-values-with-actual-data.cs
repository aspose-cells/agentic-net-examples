// Title: Keep Excel conditional formatting intact when populating smart markers with Aspose.Cells WorkbookDesigner in C#
// Common Searches: C# Aspose.Cells how to retain conditional formatting after processing smart markers | preserve Excel conditional formatting when using WorkbookDesigner.Process in .NET | populate smart markers without losing conditional formatting rules in an Excel template | Aspose.Cells conditional formatting disappears after data binding smart markers | verify conditional formatting count before and after WorkbookDesigner processing
// Tags: WorkbookDesigner smart markers data binding | Aspose.Cells conditional formatting rule retention | Excel template conditional formatting integrity | C# populate smart markers without rule loss | Aspose.Cells recalculate formulas after data fill

using System;
using System.Data;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace ConditionalFormattingSmartMarkers
{
    // The example loads an Excel template that contains smart markers and conditional formatting, binds a DataTable to the smart marker source, processes the markers with WorkbookDesigner, checks that the number of conditional formatting rules remains unchanged, recalculates formulas, and saves the populated workbook while preserving all original formatting rules.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string templatePath = "TemplateWithConditionalFormatting.xlsx";
            string outputPath = "ResultWithData.xlsx";

            try
            {
                // Verify that the template file exists to avoid FileNotFoundException
                if (!File.Exists(templatePath))
                {
                    Console.WriteLine($"Template file not found: {templatePath}");
                    return;
                }

                // Load the template workbook that contains smart markers and conditional formatting rules
                Workbook workbook = new Workbook(templatePath);
                Worksheet worksheet = workbook.Worksheets[0];

                // Display the number of conditional formatting rules before processing
                int cfCountBefore = worksheet.ConditionalFormattings.Count;
                Console.WriteLine($"Conditional formatting rules before processing: {cfCountBefore}");

                // Prepare a DataTable that matches the smart markers in the template
                DataTable dt = new DataTable("Products");
                dt.Columns.Add("Product", typeof(string));
                dt.Columns.Add("Quantity", typeof(int));
                dt.Columns.Add("Price", typeof(double));
                dt.Columns.Add("Total", typeof(double));

                // Sample data rows
                dt.Rows.Add("Apple", 10, 1.5, 15.0);
                dt.Rows.Add("Banana", 5, 0.8, 4.0);
                dt.Rows.Add("Cherry", 20, 2.0, 40.0);

                // Create a WorkbookDesigner to process smart markers
                WorkbookDesigner designer = new WorkbookDesigner(workbook);

                // Bind the DataTable to the smart marker name used in the template (e.g., &="Products")
                designer.SetDataSource(dt);

                // Process the smart markers – this replaces placeholders with actual data
                designer.Process();

                // After processing, verify that conditional formatting rules are still present
                int cfCountAfter = worksheet.ConditionalFormattings.Count;
                Console.WriteLine($"Conditional formatting rules after processing: {cfCountAfter}");

                if (cfCountAfter != cfCountBefore)
                {
                    Console.WriteLine("Warning: The number of conditional formatting rules changed after processing.");
                }
                else
                {
                    Console.WriteLine("Conditional formatting rules were preserved.");
                }

                // Recalculate formulas (if any) to ensure conditional formatting based on formulas works
                workbook.CalculateFormula();

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the resulting workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
