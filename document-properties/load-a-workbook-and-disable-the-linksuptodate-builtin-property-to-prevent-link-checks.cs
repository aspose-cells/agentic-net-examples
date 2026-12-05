// Title: How to disable the LinksUpToDate built-in document property in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set LinksUpToDate property to false | disable automatic link updates in Excel file with Aspose.Cells .NET | prevent link verification when loading workbook using Aspose.Cells | C# example to turn off LinksUpToDate built-in property in Excel workbook | Aspose.Cells built-in document properties modify LinksUpToDate
// Tags: Aspose.Cells disable LinksUpToDate | C# built-in document properties manipulation | prevent Excel link verification with Aspose.Cells | set workbook LinksUpToDate false .NET | load workbook without updating links Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Properties;

// The example loads an Excel file with Aspose.Cells for .NET, accesses the BuiltInDocumentPropertyCollection, sets the LinksUpToDate property to false to stop automatic link verification, and saves the workbook, including file‑existence checking and exception handling.
class Program
{
    static void Main(string[] args)
    {
        // Define input and output file paths
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        // Verify that the input file exists
        if (!System.IO.File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // Access the built‑in document properties collection
            BuiltInDocumentPropertyCollection builtInProps = workbook.BuiltInDocumentProperties;

            // Disable the LinksUpToDate property to prevent link checks
            builtInProps.LinksUpToDate = false;
            Console.WriteLine($"LinksUpToDate property set to: {builtInProps.LinksUpToDate}");

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Output any errors that occur during processing
            Console.WriteLine($"An exception occurred: {ex.Message}");
        }
    }
}
