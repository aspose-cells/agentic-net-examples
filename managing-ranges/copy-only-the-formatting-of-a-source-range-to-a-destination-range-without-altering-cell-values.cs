// Title: Copy only formatting from one Excel range to another using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy range formatting without changing cell values | How to transfer cell styles between two ranges in an Excel workbook with Aspose.Cells | Copy only style from source range to destination range Aspose.Cells .NET | Preserve data while copying formatting between Excel ranges using Aspose.Cells | C# Aspose.Cells CopyStyle example for identical sized ranges
// Tags: Aspose.Cells CopyStyle method example | copy Excel range formatting C# | preserve cell values during style copy | identical sized ranges Aspose.Cells | transfer cell styles between ranges .NET

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

// The sample loads or creates an Excel workbook, defines matching source (A1:A5) and destination (C1:C5) ranges, verifies they have the same dimensions, and uses Aspose.Cells' CopyStyle method to copy only the formatting from the source range to the destination range while leaving the destination cell values unchanged, then saves the result to Output.xlsx.
class Program
{
    static void Main()
    {
        // Paths for input and output files
        const string inputPath = "Input.xlsx";
        const string outputPath = "Output.xlsx";

        Workbook workbook;

        // Load an existing workbook if it exists; otherwise create a sample workbook
        if (File.Exists(inputPath))
        {
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load \"{inputPath}\": {ex.Message}");
                return;
            }
        }
        else
        {
            // Create a new workbook with sample data and formatting
            workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate source range A1:A5 with values and distinct formatting
            for (int i = 0; i < 5; i++)
            {
                Cell srcCell = sheet.Cells[i, 0]; // Column A
                srcCell.PutValue($"Source {i + 1}");

                // Apply a unique style to each source cell
                Style srcStyle = workbook.CreateStyle();
                srcStyle.Font.Name = "Arial";
                srcStyle.Font.Size = 12 + i;
                srcStyle.Font.IsBold = (i % 2 == 0);
                srcStyle.ForegroundColor = i % 2 == 0 ? Color.LightYellow : Color.LightGreen;
                srcStyle.Pattern = BackgroundType.Solid;
                srcCell.SetStyle(srcStyle);
            }

            // Populate destination range C1:C5 with different values (no formatting)
            for (int i = 0; i < 5; i++)
            {
                Cell destCell = sheet.Cells[i, 2]; // Column C
                destCell.PutValue($"Dest {i + 1}");
            }

            Console.WriteLine("Created sample workbook with source and destination data.");
        }

        // Work with the first worksheet
        Worksheet worksheet = workbook.Worksheets[0];
        Cells cells = worksheet.Cells;

        // Define source and destination ranges (use fully qualified Aspose.Cells.Range to avoid ambiguity)
        Aspose.Cells.Range sourceRange = cells.CreateRange("A1:A5");
        Aspose.Cells.Range destinationRange = cells.CreateRange("C1:C5");

        // Verify that both ranges have the same size
        if (sourceRange.RowCount != destinationRange.RowCount ||
            sourceRange.ColumnCount != destinationRange.ColumnCount)
        {
            Console.WriteLine("Source and destination ranges must be of identical size.");
            return;
        }

        try
        {
            // Copy only the formatting (style) from source to destination.
            // This does NOT alter the cell values in the destination range.
            destinationRange.CopyStyle(sourceRange);
            Console.WriteLine($"Formatting copied from {sourceRange.Address} to {destinationRange.Address}.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during CopyStyle: {ex.Message}");
            return;
        }

        // Save the result
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}
