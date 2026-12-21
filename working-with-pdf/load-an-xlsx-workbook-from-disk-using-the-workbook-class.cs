// Title: Load an XLSX workbook from a file using Aspose.Cells Workbook constructor in C#
// Common Searches: c# aspocells load xlsx workbook from local file path | example of using Workbook(string) constructor to open Excel file with Aspose.Cells | how to check file existence before creating Aspose.Cells Workbook in C# | retrieve number of worksheets after loading an XLSX with Aspose.Cells | get name of first worksheet after opening workbook using Aspose.Cells C#
// Tags: Aspose.Cells Workbook file path loading | C# verify Excel file presence before workbook creation | Aspose.Cells retrieve worksheet count | Aspose.Cells get first worksheet name | load XLSX using Aspose.Cells Workbook API

using System;
using System.IO;
using Aspose.Cells;

// The sample program checks for a command‑line argument or defaults to "sample.xlsx", confirms the file exists, creates a Workbook instance with the file path, and then prints the total worksheet count and the name of the first worksheet, handling any loading errors.
class Program
{
    static void Main(string[] args)
    {
        // Determine the path of the XLSX file to load.
        // If a command‑line argument is supplied, use it; otherwise fall back to a default name.
        string filePath = args.Length > 0 ? args[0] : "sample.xlsx";

        // Verify that the file exists before attempting to load it.
        if (!File.Exists(filePath))
        {
            Console.Error.WriteLine($"Error: The file \"{filePath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified file.
            // The Workbook(string) constructor opens the file and parses its contents.
            Workbook workbook = new Workbook(filePath);

            // Report successful load and some basic information.
            Console.WriteLine($"Workbook loaded successfully from \"{filePath}\".");
            Console.WriteLine($"Number of worksheets: {workbook.Worksheets.Count}");

            if (workbook.Worksheets.Count > 0)
            {
                Console.WriteLine($"First worksheet name: {workbook.Worksheets[0].Name}");
            }
        }
        catch (Exception ex)
        {
            // Any exception during loading is reported to the user.
            Console.Error.WriteLine($"Failed to load workbook: {ex.Message}");
        }
    }
}
