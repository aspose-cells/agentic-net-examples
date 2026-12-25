using System;
using System.IO;
using Aspose.Cells;

namespace AddHyperlinkExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output Excel file
                const string outputPath = "HyperlinkToPdfDemo.xlsx";

                // UNC path to the PDF document on a network share
                // Example: \\fileserver\shared\documents\example.pdf
                // Use verbatim string literal to avoid escaping backslashes
                const string pdfNetworkPath = @"\\fileserver\shared\documents\example.pdf";

                // Create a new workbook and get the first worksheet
                var workbook = new Workbook();
                var worksheet = workbook.Worksheets[0];

                // Put some descriptive text in the cell that will contain the hyperlink
                worksheet.Cells["A1"].PutValue("Open PDF Document");

                // Add a hyperlink to cell A1 that points to the network PDF
                // Parameters: firstRow, firstColumn, totalRows, totalColumns, address
                worksheet.Hyperlinks.Add(0, 0, 1, 1, pdfNetworkPath);

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");

                // Verify that the hyperlink was added by reading it back
                if (File.Exists(outputPath))
                {
                    try
                    {
                        var loadedWorkbook = new Workbook(outputPath);
                        var loadedSheet = loadedWorkbook.Worksheets[0];

                        if (loadedSheet.Hyperlinks.Count > 0)
                        {
                            Hyperlink link = loadedSheet.Hyperlinks[0];
                            Console.WriteLine("Hyperlink details:");
                            Console.WriteLine($"  Address          : {link.Address}");
                            Console.WriteLine($"  Text to display  : {link.TextToDisplay}");
                            Console.WriteLine($"  Screen tip       : {link.ScreenTip}");
                        }
                        else
                        {
                            Console.WriteLine("No hyperlinks found in the saved workbook.");
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.Error.WriteLine("Error while loading or inspecting the workbook:");
                        Console.Error.WriteLine(ex.Message);
                    }
                }
                else
                {
                    Console.Error.WriteLine($"Failed to locate the saved workbook at \"{outputPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the workbook with a hyperlink:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}