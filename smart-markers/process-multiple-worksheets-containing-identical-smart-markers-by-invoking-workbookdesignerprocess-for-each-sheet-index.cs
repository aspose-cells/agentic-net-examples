// Title: Processing identical smart markers on every worksheet with WorkbookDesigner.Process in Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells process smart markers on each worksheet of a workbook | How to use WorkbookDesigner.Process with sheet index to populate smart markers | Iterate through worksheets and apply smart marker data source in Aspose.Cells | Bind a DataTable to a smart marker and generate a multi‑sheet Excel file using Aspose.Cells | Error handling while processing smart markers per sheet in Aspose.Cells C#
// Tags: WorkbookDesigner.Process per worksheet Aspose.Cells | bind DataTable to smart marker Aspose.Cells C# | iterate worksheets for smart marker processing Aspose.Cells | save workbook as Xlsx Aspose.Cells | smart marker error handling Aspose.Cells

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace SmartMarkerMultiSheetProcessor
{
    // The example loads a template workbook, creates a DataTable named "Employees", binds it to the smart marker name, then loops through all worksheets calling WorkbookDesigner.Process for each sheet index to populate identical smart markers. The processed workbook is saved as an Xlsx file, with comprehensive error handling for both sheet‑level and overall processing failures.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust if necessary. The template must exist in the same folder as the executable.
            const string templatePath = "template.xlsx";
            const string outputPath = "processed_output.xlsx";

            // Verify that the template file is present.
            if (!File.Exists(templatePath))
            {
                Console.Error.WriteLine($"Error: Template file \"{templatePath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook that contains identical smart markers on several worksheets.
                Workbook workbook = new Workbook(templatePath);

                // Create a data source that matches the smart markers.
                DataTable employeeTable = new DataTable("Employees");
                employeeTable.Columns.Add("Name", typeof(string));
                employeeTable.Columns.Add("Age", typeof(int));

                // Populate the table with sample data.
                employeeTable.Rows.Add("John Doe", 30);
                employeeTable.Rows.Add("Jane Smith", 28);
                employeeTable.Rows.Add("Bob Johnson", 45);

                // Initialize the WorkbookDesigner with the loaded workbook.
                WorkbookDesigner designer = new WorkbookDesigner(workbook);

                // Bind the data source to the smart marker name used in the template.
                designer.SetDataSource("Employees", employeeTable);

                // Process each worksheet that contains the smart markers.
                for (int sheetIndex = 0; sheetIndex < workbook.Worksheets.Count; sheetIndex++)
                {
                    try
                    {
                        Console.WriteLine($"Processing worksheet #{sheetIndex} – \"{workbook.Worksheets[sheetIndex].Name}\"");
                        designer.Process(sheetIndex, true);
                    }
                    catch (Exception exSheet)
                    {
                        Console.Error.WriteLine($"Error processing sheet index {sheetIndex}: {exSheet.Message}");
                    }
                }

                // Save the populated workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Processing complete. Output saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.Error.WriteLine("An exception occurred during processing:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
