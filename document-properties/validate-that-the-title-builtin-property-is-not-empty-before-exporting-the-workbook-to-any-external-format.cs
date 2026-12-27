using Aspose.Cells;
using System;
using System.IO;

class Program
{
    static void Main()
    {
        try
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.pdf";

            Workbook workbook;

            // Ensure the input file exists; create a simple workbook if it does not.
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
            }
            else
            {
                workbook = new Workbook();
                workbook.Worksheets[0].Name = "Sheet1";
                // Optionally add some data.
                workbook.Worksheets[0].Cells["A1"].PutValue("Sample");
                // Save the placeholder file for future runs.
                workbook.Save(inputPath);
            }

            // Access built‑in document properties.
            var properties = workbook.BuiltInDocumentProperties;

            // If Title is empty, assign a default value.
            if (string.IsNullOrWhiteSpace(properties.Title))
            {
                properties.Title = "Default Workbook Title";
            }

            // Validate that Title is not empty or whitespace.
            string title = properties.Title;
            if (string.IsNullOrWhiteSpace(title))
            {
                throw new InvalidOperationException("The workbook Title built‑in property must not be empty before export.");
            }

            // Export the workbook to PDF.
            workbook.Save(outputPath, SaveFormat.Pdf);
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Error: {ex.Message}");
        }
    }
}