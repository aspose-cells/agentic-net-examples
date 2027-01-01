// Title: Align all worksheet shapes to the left edge of the printable area using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# move shapes to first printable column | set shape UpperLeftColumn based on worksheet PrintArea Aspose | align Excel shapes to printable area left edge programmatically | how to read PageSetup.PrintArea and position shapes in Aspose.Cells | C# example aligning multiple shapes to printable area in Excel workbook
// Tags: Aspose.Cells shape UpperLeftColumn alignment | worksheet printable area column extraction Aspose.Cells | C# align multiple Excel shapes programmatically | Aspose.Cells PageSetup PrintArea parsing | move Excel shapes to leftmost printable column

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AlignShapesToPrintableArea
{
    // The sample loads a workbook (or creates one with sample rectangles), reads the worksheet's PageSetup.PrintArea to find the leftmost printable column (defaulting to column A when undefined), converts the column letters to a zero‑based index, and then iterates through all shapes, setting each shape's UpperLeftColumn to that index so the shapes line up with the printable area's left edge before saving the file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks.
            string inputPath = "input.xlsx";
            string outputPath = "output_aligned.xlsx";

            Workbook workbook;

            // Load existing workbook if it exists; otherwise create a new one with sample shapes.
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "Demo";

                // Add three rectangles at different columns.
                ws.Shapes.AddRectangle(2, 2, 0, 0, 100, 50);
                ws.Shapes.AddRectangle(5, 5, 0, 0, 120, 60);
                ws.Shapes.AddRectangle(8, 8, 0, 0, 140, 70);

                Console.WriteLine("Created a new workbook with sample shapes.");
            }

            Worksheet worksheet = workbook.Worksheets[0];

            // Determine the leftmost column of the printable area.
            string printArea = worksheet.PageSetup.PrintArea;
            if (string.IsNullOrWhiteSpace(printArea))
            {
                printArea = "A1";
                Console.WriteLine("PrintArea not defined. Using default \"A1\" as left edge.");
            }
            else
            {
                Console.WriteLine($"PrintArea defined as \"{printArea}\".");
            }

            // Parse the first cell of the print area to obtain the start column index.
            int leftmostColumn = ParseLeftmostColumn(printArea);
            Console.WriteLine($"Leftmost printable column index: {leftmostColumn} (Excel column {CellReference.ColumnIndexToName(leftmostColumn)})");

            // Align each shape to the left edge.
            try
            {
                AlignShapesToColumn(worksheet.Shapes, leftmostColumn);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while aligning shapes: {ex.Message}");
            }

            // Save the modified workbook.
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with aligned shapes to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }

        private static void AlignShapesToColumn(ShapeCollection shapes, int targetColumn)
        {
            foreach (Shape shape in shapes)
            {
                // Directly set the left column of the shape.
                int originalColumn = shape.UpperLeftColumn;
                shape.UpperLeftColumn = targetColumn;

                Console.WriteLine($"Shape \"{shape.Name}\" (ID: {shape.Id}) moved from column {originalColumn} to {targetColumn}.");
            }
        }

        /// <summary>
        /// Parses a print area string (e.g., "B2:D10") and returns the zero‑based index of the first column.
        /// </summary>
        private static int ParseLeftmostColumn(string area)
        {
            try
            {
                // Extract the first cell before any ':'.
                string firstCell = area.Split(':')[0].Trim();

                // Match leading letters (column part).
                Match m = Regex.Match(firstCell, @"^[A-Z]+", RegexOptions.IgnoreCase);
                if (m.Success)
                {
                    string columnLetters = m.Value.ToUpperInvariant();
                    return ColumnNameToIndex(columnLetters);
                }
            }
            catch
            {
                // Ignore parsing errors and fall back to column 0.
            }

            return 0; // Default to column A.
        }

        /// <summary>
        /// Converts Excel column letters (e.g., "AB") to a zero‑based column index.
        /// </summary>
        private static int ColumnNameToIndex(string columnName)
        {
            int sum = 0;
            foreach (char c in columnName)
            {
                sum *= 26;
                sum += (c - 'A' + 1);
            }
            return sum - 1; // Zero‑based.
        }
    }

    /// <summary>
    /// Helper class to convert column indexes to Excel column letters.
    /// </summary>
    internal static class CellReference
    {
        public static string ColumnIndexToName(int columnIndex)
        {
            const string letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
            string result = string.Empty;
            int dividend = columnIndex + 1;

            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                result = letters[modulo] + result;
                dividend = (dividend - modulo) / 26;
            }

            return result;
        }
    }
}
