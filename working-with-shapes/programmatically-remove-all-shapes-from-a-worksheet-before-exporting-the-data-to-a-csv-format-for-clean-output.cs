using System;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Expect two arguments: input workbook path and output CSV path
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <inputWorkbookPath> <outputCsvPath>");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // Remove all shapes from every worksheet in the workbook
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // ShapeCollection.Clear removes all shapes from the worksheet
                sheet.Shapes.Clear();
            }

            // Export the cleaned workbook to CSV.
            // By default, Save with SaveFormat.Csv writes the first worksheet.
            workbook.Save(outputPath, SaveFormat.Csv);

            Console.WriteLine($"CSV file saved successfully without shapes: {outputPath}");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}