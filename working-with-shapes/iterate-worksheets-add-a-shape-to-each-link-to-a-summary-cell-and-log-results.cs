// Title: Add a linked rectangle auto shape to cell A1 on every worksheet and log the results with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells add rectangle shape to each worksheet and link it to a cell | How to iterate through worksheets and insert linked auto shapes using Aspose.Cells .NET | Logging shape creation when adding linked shapes to multiple Excel sheets with Aspose.Cells | Set LinkedCell property for an auto shape in Aspose.Cells C# example | Create rectangle auto shape at a specific row and column in every sheet with Aspose.Cells
// Tags: rectangle auto shape insertion Aspose.Cells | auto shape linked cell property C# | worksheet loop shape creation Aspose.Cells | shape addition logging Aspose.Cells | position auto shape by row column Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsShapeLinker
{
    // The example loads an existing workbook or creates a new one with at least three worksheets, ensures each sheet has a summary value in cell A1, then loops through all worksheets adding a rectangle auto shape at row 2, column 2 with defined dimensions, sets the shape's text, links the shape to cell A1, logs the shape name and linked cell for each sheet, and finally saves the updated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            try
            {
                // Load existing workbook if it exists; otherwise create a new one.
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from '{inputPath}'.");
                }
                else
                {
                    workbook = new Workbook();
                    // Ensure there are at least three worksheets.
                    while (workbook.Worksheets.Count < 3)
                    {
                        workbook.Worksheets.Add();
                    }

                    for (int i = 0; i < 3; i++)
                    {
                        Worksheet ws = workbook.Worksheets[i];
                        ws.Name = $"Sheet{i + 1}";
                        ws.Cells["A1"].PutValue($"Summary for {ws.Name}");
                        ws.Cells["B2"].PutValue(i * 10);
                    }
                    Console.WriteLine("Created a new workbook with sample data because input file was not found.");
                }

                // Iterate through all worksheets and add a linked shape.
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    try
                    {
                        const string summaryCellAddress = "A1";

                        // Ensure the summary cell has a value.
                        Cell summaryCell = worksheet.Cells[summaryCellAddress];
                        if (summaryCell.Value == null)
                        {
                            summaryCell.PutValue($"Summary for {worksheet.Name}");
                        }

                        // Add a rectangle auto shape.
                        Shape shape = worksheet.Shapes.AddAutoShape(
                            AutoShapeType.Rectangle, // shape type
                            2,                       // upper left row (zero‑based)
                            2,                       // upper left column (zero‑based)
                            0,                       // upper left row offset in pixels
                            0,                       // upper left column offset in pixels
                            100,                     // height in pixels
                            200);                    // width in pixels

                        // Set shape text and link it to the summary cell.
                        shape.Text = $"Link to {summaryCellAddress}";
                        shape.LinkedCell = $"${summaryCellAddress}";

                        // Log the successful addition.
                        Console.WriteLine($"Worksheet '{worksheet.Name}': added shape (Name='{shape.Name}') linked to cell {shape.LinkedCell}.");
                    }
                    catch (Exception wsEx)
                    {
                        Console.WriteLine($"Error processing worksheet '{worksheet.Name}': {wsEx.Message}");
                    }
                }

                // Save the modified workbook.
                try
                {
                    workbook.Save(outputPath);
                    Console.WriteLine($"Workbook saved to '{outputPath}'.");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"Error saving workbook: {saveEx.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
            }
        }
    }
}
