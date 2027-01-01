// Title: List all named ranges in an Excel workbook and write their names and addresses to the debug console using Aspose.Cells for .NET (C#)
// Common Searches: how to get all named ranges and their addresses with Aspose.Cells in C# | Aspose.Cells iterate through workbook named ranges and log to Debug | C# code to retrieve named range address from an .xlsx file using Aspose.Cells | list named ranges in Excel file and output to console with Aspose.Cells .NET | debugging named ranges in Aspose.Cells workbook C# example
// Tags: Aspose.Cells enumerate named ranges | named range address extraction .NET | debug log Excel named ranges C# | Workbook.GetNamedRanges usage | C# iterate workbook named ranges

using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

// The sample loads an Excel workbook, calls Workbook.Worksheets.GetNamedRanges() to obtain every defined named range, checks for their presence, and then loops through each range, writing its Name and Address to both the Debug output and the console while handling missing files and runtime exceptions.
class Program
{
    static void Main(string[] args)
    {
        // Determine the workbook file to process.
        string filePath = args.Length > 0 ? args[0] : "input.xlsx";

        // Verify that the file exists before attempting to load it.
        if (!File.Exists(filePath))
        {
            Console.Error.WriteLine($"Error: File not found -> {filePath}");
            return;
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(filePath);

            // Retrieve all named ranges defined in the workbook.
            AsposeRange[] namedRanges = workbook.Worksheets.GetNamedRanges();

            if (namedRanges == null || namedRanges.Length == 0)
            {
                Debug.WriteLine("No named ranges found in the workbook.");
                Console.WriteLine("No named ranges found in the workbook.");
                return;
            }

            // Iterate through each named range and output its name and address.
            foreach (AsposeRange range in namedRanges)
            {
                string name = range.Name ?? "<Unnamed>";
                string address = range.Address ?? "<NoAddress>";
                string message = $"Named Range: {name}, Address: {address}";
                Debug.WriteLine(message);
                Console.WriteLine(message);
            }
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Exception while processing workbook: {ex.Message}");
        }
    }
}
