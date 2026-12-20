// Title: Save a processed smart‑marker workbook as an XLSX file using Aspose.Cells for .NET (C#)
// Common Searches: C# code to export a WorkbookDesigner processed smart marker workbook to XLSX with Aspose.Cells | how to keep smart marker formatting when saving workbook as XLSX in Aspose.Cells .NET | Aspose.Cells save workbook after smart marker processing to a specific file path | create output folder and save processed smart markers workbook using Aspose.Cells C# | export DataTable‑driven smart markers to XLSX with Aspose.Cells WorkbookDesigner
// Tags: Aspose.Cells save workbook as xlsx | WorkbookDesigner smart marker processing | export smart markers to xlsx in C# | create output folder before saving Aspose.Cells | preserve formatting of smart markers xlsx

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSmartMarkerDemo
{
    // The example creates a workbook, adds smart markers, fills a matching DataTable, processes the markers with WorkbookDesigner, ensures the target directory exists, and saves the final workbook as an XLSX file, preserving all generated content and formatting.
    class Program
    {
        static void Main(string[] args)
        {
            // Define path for the output file
            string outputPath = "ProcessedWorkbook.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and add smart markers manually
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header
                cells["A1"].PutValue("Customer Report");
                Style headerStyle = cells["A1"].GetStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.Font.Size = 14;
                cells["A1"].SetStyle(headerStyle);

                // Column titles
                cells["A2"].PutValue("Name");
                cells["B2"].PutValue("Age");
                Style titleStyle = cells["A2"].GetStyle();
                titleStyle.Font.IsBold = true;
                cells["A2"].SetStyle(titleStyle);
                titleStyle = cells["B2"].GetStyle();
                titleStyle.Font.IsBold = true;
                cells["B2"].SetStyle(titleStyle);

                // Smart markers – they will be replaced by data rows
                cells["A3"].PutValue("&=Customers.Name");
                cells["B3"].PutValue("&=Customers.Age");

                // ------------------------------------------------------------
                // 2. Prepare a DataTable that matches the smart marker name
                // ------------------------------------------------------------
                DataTable dt = new DataTable("Customers");
                dt.Columns.Add("Name", typeof(string));
                dt.Columns.Add("Age", typeof(int));

                dt.Rows.Add("Alice", 30);
                dt.Rows.Add("Bob", 45);
                dt.Rows.Add("Charlie", 28);

                // ------------------------------------------------------------
                // 3. Process the smart markers using WorkbookDesigner
                // ------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                designer.SetDataSource(dt);
                designer.Process();

                // ------------------------------------------------------------
                // 4. Ensure output directory exists and save the workbook as XLSX
                // ------------------------------------------------------------
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook processed and saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
