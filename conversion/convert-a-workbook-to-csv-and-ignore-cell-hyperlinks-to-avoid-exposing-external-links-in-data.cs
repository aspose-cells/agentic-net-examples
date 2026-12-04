// Title: Convert an Excel workbook to CSV while stripping all hyperlinks with Aspose.Cells for .NET
// Common Searches: c# aspocells convert excel file to csv without preserving hyperlinks | how to remove all hyperlinks from an Excel workbook before CSV export using Aspose.Cells | Aspose.Cells delete hyperlink collection from each worksheet prior to saving as CSV | export first worksheet to CSV in .NET while ignoring hyperlink data | remove hyperlink objects from workbook with Aspose.Cells C# example
// Tags: Aspose.Cells remove worksheet hyperlinks | Aspose.Cells worksheet CSV export | Aspose.Cells hyperlink removal API | Aspose.Cells save workbook as CSV without links | Aspose.Cells C# CSV conversion example

using System;
using System.IO;
using Aspose.Cells;

// The program loads an Excel workbook, iterates through each worksheet, deletes every hyperlink from the HyperlinkCollection, and then saves the workbook as a CSV file (defaulting to the first worksheet) using Aspose.Cells for .NET.
class Program
{
    static void Main(string[] args)
    {
        if (args.Length != 2)
        {
            Console.WriteLine("Incorrect number of arguments.");
            Console.WriteLine("Usage: Program.exe <inputWorkbookPath> <outputCsvPath>");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file does not exist: {inputPath}");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Remove all hyperlinks from every worksheet to avoid exposing external links
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Hyperlinks are stored in the worksheet's HyperlinkCollection.
                // Iterate backwards so removal does not affect the index order.
                for (int i = sheet.Hyperlinks.Count - 1; i >= 0; i--)
                {
                    // Each Hyperlink object provides a Delete method.
                    sheet.Hyperlinks[i].Delete();
                }
            }

            // Save the workbook as CSV. Aspose.Cells will export the first worksheet by default.
            // If you need to export a specific sheet, set workbook.Worksheets.ActiveSheetIndex accordingly.
            workbook.Save(outputPath, SaveFormat.Csv);

            Console.WriteLine($"Workbook successfully converted to CSV without hyperlinks.");
            Console.WriteLine($"Output file: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during conversion:");
            Console.WriteLine(ex.Message);
        }
    }
}
