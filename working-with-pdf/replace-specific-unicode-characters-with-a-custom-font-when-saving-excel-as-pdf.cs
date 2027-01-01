using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ReplaceUnicodeWithCustomFont
{
    class Program
    {
        /// <summary>
        /// Demonstrates how to replace specific Unicode characters with a custom font
        /// when saving an Excel workbook to PDF using Aspose.Cells for .NET.
        /// </summary>
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.pdf";
            const string customFontName = "Arial Unicode MS";

            // Unicode characters that should be rendered with the custom font.
            var targetUnicodeChars = new HashSet<char> { '\u2603', '\u263A' };

            // Verify that the input workbook exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" was not found.");
                return;
            }

            try
            {
                // Load the workbook.
                var workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");

                // Iterate through all worksheets.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // Process only string cells.
                            if (cell.Type == CellValueType.IsString)
                            {
                                string text = cell.StringValue;
                                if (string.IsNullOrEmpty(text))
                                    continue;

                                // Scan the text for target Unicode characters.
                                for (int i = 0; i < text.Length; i++)
                                {
                                    char ch = text[i];
                                    if (targetUnicodeChars.Contains(ch))
                                    {
                                        // Apply the custom font to the specific character.
                                        cell.Characters(i, 1).Font.Name = customFontName;
                                        Console.WriteLine(
                                            $"Applied custom font to character U+{((int)ch):X4} at Sheet \"{sheet.Name}\", Cell {cell.Name}, Position {i}.");
                                    }
                                }
                            }
                        }
                    }
                }

                // Configure PDF save options.
                var pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,
                    // FontEmbeddingMode is not available in all versions; omitted for compatibility.
                    IsFontSubstitutionCharGranularity = true
                };

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as PDF.
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"PDF saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}