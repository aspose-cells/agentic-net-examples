// Title: Programmatically set smart marker variables in an Excel template using Aspose.Cells WorkbookDesigner (C#)
// Common Searches: how to set smart marker values with WorkbookDesigner in C# Aspose.Cells | assign report title and generated date to smart markers before processing Excel template | using SetDataSource to bind scalar data to smart markers in Aspose.Cells .NET | create in‑memory Excel template with smart markers and populate them programmatically | Aspose.Cells example for setting smart marker variables and generating result workbook
// Tags: WorkbookDesigner SetDataSource smart markers | Aspose.Cells populate smart marker variables C# | in‑memory Excel template creation Aspose.Cells | process smart markers before saving workbook | bind scalar values to smart markers Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The sample creates an Excel template in memory, defines smart markers for a report title and generated date, loads the template into a WorkbookDesigner, assigns values to the markers using SetDataSource, processes the template to replace the markers, and saves the final workbook to a file.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create an Excel template in memory and define smart markers
            // -----------------------------------------------------------------
            Workbook templateWorkbook = new Workbook();
            Worksheet templateSheet = templateWorkbook.Worksheets[0];
            templateSheet.Name = "Template";

            // Smart marker variables
            templateSheet.Cells["A1"].PutValue("&=ReportTitle");
            templateSheet.Cells["A2"].PutValue("Generated on:");
            templateSheet.Cells["B2"].PutValue("&=GeneratedDate");

            // Save the template to a memory stream
            using (MemoryStream templateStream = new MemoryStream())
            {
                templateWorkbook.Save(templateStream, SaveFormat.Xlsx);
                templateStream.Position = 0; // Reset for reading

                // -----------------------------------------------------------------
                // 2. Load the template into WorkbookDesigner
                // -----------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner();
                designer.Workbook = new Workbook(templateStream);

                // -----------------------------------------------------------------
                // 3. Set variable values programmatically before processing
                // -----------------------------------------------------------------
                // Bind scalar values to the smart marker variables
                designer.SetDataSource("ReportTitle", "Quarterly Sales Report");
                designer.SetDataSource("GeneratedDate", DateTime.Now);

                // -----------------------------------------------------------------
                // 4. Process the template (replace smart markers with values)
                // -----------------------------------------------------------------
                designer.Process();

                // -----------------------------------------------------------------
                // 5. Save the resulting workbook to disk
                // -----------------------------------------------------------------
                string outputPath = Path.Combine(Environment.CurrentDirectory, "Result.xlsx");
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook processed successfully. Output saved to: {outputPath}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
