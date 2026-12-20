// Title: C# example: handling missing data field exceptions in Aspose.Cells smart markers with try‑catch
// Common Searches: how to handle CellsException when a smart marker references a missing column in Aspose.Cells C# | C# try-catch for missing field errors during WorkbookDesigner.Process in Aspose.Cells | Aspose.Cells smart marker error handling for absent data source fields in .NET | catching missing data field exceptions while processing smart markers with Aspose.Cells | example of validating data source before processing smart markers in C#
// Tags: smart marker missing field exception | WorkbookDesigner process exception handling | CellsException handling in C# | Aspose.Cells smart marker error capture | C# try-catch with Aspose.Cells workbook designer

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace SmartMarkerErrorHandlingDemo
{
    // This C# sample loads a template workbook, binds a DataTable that intentionally omits a column referenced by a smart marker, and processes the markers using WorkbookDesigner. The processing is wrapped in try‑catch blocks that capture CellsException for missing fields and a generic Exception for other errors, providing clear console messages and ensuring the output directory exists before saving the result.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the template and the output workbook
            string templatePath = "Template.xlsx";
            string outputPath = "Result.xlsx";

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

                // Create a WorkbookDesigner instance for processing smart markers
                WorkbookDesigner designer = new WorkbookDesigner(workbook);

                // ------------------------------------------------------------
                // Prepare a data source (DataTable) that intentionally lacks a field
                // referenced by a smart marker in the template.
                // ------------------------------------------------------------
                DataTable dt = new DataTable("Employees");
                dt.Columns.Add("FirstName", typeof(string));
                dt.Columns.Add("LastName", typeof(string));
                // NOTE: The template contains a smart marker for "Salary" which is NOT added here.

                dt.Rows.Add("John", "Doe");
                dt.Rows.Add("Jane", "Smith");

                // Bind the data source to the designer
                designer.SetDataSource(dt);

                // Process the smart markers. This will throw if a marker references a missing field.
                designer.Process();

                // Ensure the output directory exists (if a directory part is present)
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the result
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook processed successfully and saved to \"{outputPath}\".");
            }
            catch (CellsException ex)
            {
                // Handle errors related to smart marker processing (e.g., missing data fields)
                Console.WriteLine("Smart marker processing failed.");
                Console.WriteLine($"Error Details: {ex.Message}");
            }
            catch (Exception ex)
            {
                // General exception handling for any other unexpected errors
                Console.WriteLine("An unexpected error occurred while processing the workbook.");
                Console.WriteLine($"Error Details: {ex.Message}");
            }
        }
    }
}
