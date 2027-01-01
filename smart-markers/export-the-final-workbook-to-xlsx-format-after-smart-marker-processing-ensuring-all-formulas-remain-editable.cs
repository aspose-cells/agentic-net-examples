// Title: Save a smart‑marker processed workbook as XLSX with editable formulas using Aspose.Cells for .NET
// Common Searches: how to keep formulas editable after processing smart markers with Aspose.Cells in C# | Aspose.Cells C# export smart marker workbook to XLSX without converting formulas to values | save processed smart marker template as .xlsx while preserving formula cells using WorkbookDesigner | preserve calculated columns after smart marker replacement when saving workbook in C#
// Tags: smart marker export to xlsx | editable formulas after workbook save | WorkbookDesigner save format c# | Aspose.Cells preserve formulas | processed template export c#

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace SmartMarkerExport
{
    // The example loads a SmartMarkerTemplate.xlsx workbook, creates a DataTable with a calculated Total column, assigns it as the data source for a WorkbookDesigner, processes the smart markers, ensures the output directory exists, and then saves the resulting workbook as ProcessedWorkbook.xlsx in XLSX format, keeping all formulas editable.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input template and output workbook
            string templatePath = "SmartMarkerTemplate.xlsx";
            string outputPath = "ProcessedWorkbook.xlsx";

            // Verify that the template file exists
            if (!File.Exists(templatePath))
            {
                Console.WriteLine($"Error: Template file \"{templatePath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook that contains smart markers
                Workbook workbook = new Workbook(templatePath);

                // Prepare sample data for smart marker replacement
                DataTable dt = new DataTable("Products");
                dt.Columns.Add("Name", typeof(string));
                dt.Columns.Add("Quantity", typeof(int));
                dt.Columns.Add("Price", typeof(double));
                dt.Columns.Add("Total", typeof(double), "Quantity * Price"); // Formula column (optional)

                dt.Rows.Add("Apple", 10, 0.5);
                dt.Rows.Add("Banana", 5, 0.3);
                dt.Rows.Add("Orange", 8, 0.4);

                // Use WorkbookDesigner to process smart markers
                WorkbookDesigner designer = new WorkbookDesigner
                {
                    Workbook = workbook
                };
                designer.SetDataSource(dt);
                designer.Process(); // Smart marker processing

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the processed workbook to XLSX format.
                // Formulas remain editable in the resulting file.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook successfully saved to \"{outputPath}\" with editable formulas.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
