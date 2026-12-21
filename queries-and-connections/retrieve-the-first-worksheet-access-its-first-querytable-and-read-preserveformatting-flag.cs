// Title: C# example to read the PreserveFormatting flag of the first QueryTable on the first worksheet with Aspose.Cells
// Common Searches: C# Aspose.Cells how to get PreserveFormatting value of a QueryTable in an Excel file | read PreserveFormatting property from the first QueryTable on the first sheet using Aspose.Cells .NET | retrieve QueryTable formatting flag in a console application with Aspose.Cells | check if PreserveFormatting is enabled for a QueryTable in a workbook via Aspose.Cells API | Aspose.Cells .NET get QueryTable PreserveFormatting setting from Excel workbook
// Tags: Aspose.Cells QueryTable PreserveFormatting C# | read QueryTable formatting flag Aspose.Cells | access first worksheet QueryTable Aspose.Cells | inspect QueryTable PreserveFormatting property .NET | retrieve Excel QueryTable settings using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The sample loads an Excel workbook, selects the first worksheet, verifies the presence of QueryTables, accesses the first QueryTable, and outputs its PreserveFormatting flag using the Aspose.Cells for .NET API.
class Program
{
    static void Main(string[] args)
    {
        // Validate input arguments
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program.exe <path-to-excel-file>");
            return;
        }

        string excelPath = args[0];

        // Verify that the file exists
        if (!File.Exists(excelPath))
        {
            Console.WriteLine($"Error: The file \"{excelPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(excelPath);

            // Retrieve the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];
            Console.WriteLine($"First worksheet name: {worksheet.Name}");

            // Check if any QueryTables are present
            if (worksheet.QueryTables.Count == 0)
            {
                Console.WriteLine("No QueryTables found in the first worksheet.");
                return;
            }

            // Access the first QueryTable
            QueryTable queryTable = worksheet.QueryTables[0];
            Console.WriteLine($"QueryTable name: {queryTable.Name}");

            // Read the PreserveFormatting flag
            bool preserveFormatting = queryTable.PreserveFormatting;
            Console.WriteLine($"PreserveFormatting flag: {preserveFormatting}");
        }
        catch (Exception ex)
        {
            // Output any unexpected errors
            Console.WriteLine($"An exception occurred: {ex.Message}");
        }
    }
}
