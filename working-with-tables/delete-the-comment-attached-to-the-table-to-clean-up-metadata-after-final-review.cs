// Title: Remove all table comments from an Excel worksheet with Aspose.Cells for .NET (C#)
// Common Searches: C# code to clear ListObject comments in an Excel file using Aspose.Cells | Aspose.Cells .NET example for deleting table comments in .xlsx workbook | How to programmatically remove table metadata comments from Excel with Aspose.Cells | Batch delete comments from Excel tables using Aspose.Cells API in C# | Remove table comment property from worksheet ListObjects Aspose.Cells tutorial
// Tags: Aspose.Cells clear ListObject comment | remove Excel table comment .NET | delete table metadata comment Aspose | C# Aspose.Cells table comment removal | clear worksheet table comments programmatically

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

// The example loads an Excel workbook, checks the first worksheet for tables (ListObjects), iterates through each table, sets its Comment property to an empty string to delete any attached comment, and saves the modified workbook to the specified output path.
class Program
{
    static void Main(string[] args)
    {
        // Expect two arguments: input file path and output file path
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <input.xlsx> <output.xlsx>");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];

        // Verify that the input file exists before attempting to load it
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // Work with the first worksheet (adjust as needed)
            Worksheet worksheet = workbook.Worksheets[0];

            // Verify that the worksheet contains at least one table (ListObject)
            if (worksheet.ListObjects.Count == 0)
            {
                Console.WriteLine("No tables (ListObjects) found in the first worksheet.");
                return;
            }

            // Iterate through all tables and clear their comments
            foreach (ListObject table in worksheet.ListObjects)
            {
                // Use DisplayName if Name is unavailable in the current API version
                string tableName = !string.IsNullOrEmpty(table.DisplayName) ? table.DisplayName : "UnnamedTable";
                Console.WriteLine($"Removing comment from table '{tableName}'.");
                table.Comment = string.Empty; // Clear the comment
            }

            // Ensure the directory for the output file exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the modified workbook to the output path
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Successfully saved workbook without table comments to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
