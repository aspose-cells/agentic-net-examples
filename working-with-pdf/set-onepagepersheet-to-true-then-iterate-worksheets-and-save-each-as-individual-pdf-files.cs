using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Path to the source Excel file. Adjust as needed.
        string inputFile = "input.xlsx";

        // Verify that the input file exists before attempting to load it.
        if (!File.Exists(inputFile))
        {
            Console.Error.WriteLine($"Error: The file '{inputFile}' does not exist.");
            return;
        }

        try
        {
            // Load the source workbook.
            Workbook sourceWorkbook = new Workbook(inputFile);

            // Iterate through each worksheet in the source workbook.
            for (int i = 0; i < sourceWorkbook.Worksheets.Count; i++)
            {
                try
                {
                    Worksheet sheet = sourceWorkbook.Worksheets[i];
                    string sheetName = sheet.Name;

                    // Create a temporary workbook containing only the current sheet.
                    Workbook tempWorkbook = new Workbook();
                    tempWorkbook.Worksheets.Clear();

                    // Add a copy of the current sheet by name.
                    tempWorkbook.Worksheets.AddCopy(sheetName);

                    // Configure PDF save options.
                    PdfSaveOptions pdfOptions = new PdfSaveOptions
                    {
                        OnePagePerSheet = true // Ensure the sheet fits on a single PDF page.
                    };

                    // Build output file name.
                    string outputFile = $"{Path.GetFileNameWithoutExtension(inputFile)}_{sheetName}.pdf";

                    // Save the temporary workbook (single sheet) as PDF.
                    tempWorkbook.Save(outputFile, pdfOptions);

                    Console.WriteLine($"Sheet '{sheetName}' saved to '{outputFile}'.");
                }
                catch (Exception sheetEx)
                {
                    Console.Error.WriteLine($"Failed to save sheet index {i}: {sheetEx.Message}");
                }
            }
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An exception occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}