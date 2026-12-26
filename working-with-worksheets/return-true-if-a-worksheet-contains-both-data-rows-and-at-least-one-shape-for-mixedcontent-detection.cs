using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    /// <summary>
    /// Determines whether the specified worksheet contains at least one data cell
    /// (i.e., MaxDataRow >= 0) and at least one shape.
    /// </summary>
    /// <param name="worksheet">The worksheet to examine.</param>
    /// <returns>True if both data and shapes are present; otherwise false.</returns>
    static bool HasMixedContent(Worksheet worksheet)
    {
        // Check for data rows. MaxDataRow returns -1 when no cell contains data.
        int maxDataRow = worksheet.Cells.MaxDataRow;
        bool hasData = maxDataRow >= 0;

        // Check for shapes. ShapeCollection.Count returns the number of shapes.
        bool hasShape = worksheet.Shapes.Count > 0;

        return hasData && hasShape;
    }

    static void Main(string[] args)
    {
        // Expect at least the path to the workbook.
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program.exe <input.xlsx> [worksheetIndex]");
            return;
        }

        string workbookPath = args[0];
        int worksheetIndex = 0; // default to first worksheet

        if (args.Length > 1 && int.TryParse(args[1], out int parsedIndex))
        {
            worksheetIndex = parsedIndex;
        }

        try
        {
            // Load the workbook from the supplied file.
            Workbook workbook = new Workbook(workbookPath);

            // Validate worksheet index.
            if (worksheetIndex < 0 || worksheetIndex >= workbook.Worksheets.Count)
            {
                Console.WriteLine($"Error: Worksheet index {worksheetIndex} is out of range. The workbook contains {workbook.Worksheets.Count} worksheet(s).");
                return;
            }

            Worksheet worksheet = workbook.Worksheets[worksheetIndex];

            // Perform mixed‑content detection.
            bool mixedContent = HasMixedContent(worksheet);

            Console.WriteLine($"Worksheet \"{worksheet.Name}\" mixed‑content detection result: {mixedContent}");
        }
        catch (Exception ex)
        {
            // Propagate any exception details to the console – no hidden failures.
            Console.WriteLine($"An error occurred while processing \"{workbookPath}\": {ex.Message}");
        }
    }
}