// Title: Copy only cell formatting from range A1:B5 to C1:D5 in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# copy cell formatting from one range to another without copying values | How to transfer style between Excel ranges A1:B5 and C1:D5 using Aspose.Cells .NET | Copy only the style of a range in Aspose.Cells for .NET | Preserve cell values while copying formatting with Aspose.Cells in C# | Copy formatting between worksheet ranges without affecting data using Aspose.Cells
// Tags: Aspose.Cells copy range formatting | CopyStyle method C# | Excel range style transfer Aspose.Cells | Copy formatting only .NET | Workbook range style copy Aspose

using System;
using System.IO;
using Aspose.Cells;

// The example loads an Excel workbook, defines source (A1:B5) and destination (C1:D5) ranges on the first worksheet, copies only the formatting from the source range to the destination range using the CopyStyle method, and saves the updated workbook to a new file.
class Program
{
    static void Main(string[] args)
    {
        // Validate input arguments
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <input.xlsx> <output.xlsx>");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];

        // Ensure the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (adjust index or name as needed)
            Worksheet worksheet = workbook.Worksheets[0];

            // Create the source range (A1:B5) whose formatting will be copied
            Aspose.Cells.Range sourceRange = worksheet.Cells.CreateRange("A1:B5");

            // Create the destination range (C1:D5) where the formatting will be applied
            Aspose.Cells.Range destRange = worksheet.Cells.CreateRange("C1:D5");

            // Copy only the style (formatting) from sourceRange to destRange
            destRange.CopyStyle(sourceRange);

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the modified workbook to the output file
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Formatting copied successfully from {sourceRange.Address} to {destRange.Address}.");
            Console.WriteLine($"Workbook saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            // Output any errors that occur during processing
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
