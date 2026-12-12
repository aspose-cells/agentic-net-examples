// Title: Unmerge header merged cells and apply thin black borders to each cell in an Excel workbook with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells unmerge merged header row and set thin black borders for printing | How to remove merged cells in the first row of an Excel file and apply individual borders using Aspose.Cells | Iterate over merged ranges in Aspose.Cells and apply cell style borders programmatically | Save Excel workbook after unmerging header cells and adding borders with Aspose.Cells .NET | Aspose.Cells .NET example to unmerge header range and apply thin borders to each cell
// Tags: unmerge header range Aspose.Cells | apply thin black borders to cells Aspose.Cells | process merged cells first row C# | set cell style borders Excel .NET | save workbook after modifying merged ranges Aspose.Cells

using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace UnmergeHeaderAndApplyBorders
{
    // The example loads an XLSX workbook, scans the first row for merged cells, unmerges each detected range, applies thin black borders to every cell that belonged to the original merged range, and saves the updated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            try
            {
                // Verify that the input file exists
                if (!File.Exists(inputPath))
                {
                    Console.Error.WriteLine($"Input file not found: {inputPath}");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Keep track of ranges already processed (use fully qualified Aspose.Cells.Range)
                var processedRanges = new HashSet<Aspose.Cells.Range>();

                // Iterate over columns in the first row
                for (int col = 0; col < cells.MaxColumn; col++)
                {
                    Cell cell = cells[0, col];
                    if (cell.IsMerged)
                    {
                        // Get the merged range that this cell belongs to
                        Aspose.Cells.Range mergedRange = cell.GetMergedRange();
                        if (mergedRange != null && !processedRanges.Contains(mergedRange))
                        {
                            processedRanges.Add(mergedRange);

                            // Unmerge the range
                            mergedRange.UnMerge();

                            // Apply thin black borders to each cell that was part of the merged range
                            int startRow = mergedRange.FirstRow;
                            int endRow = mergedRange.FirstRow + mergedRange.RowCount - 1;
                            int startCol = mergedRange.FirstColumn;
                            int endCol = mergedRange.FirstColumn + mergedRange.ColumnCount - 1;

                            for (int r = startRow; r <= endRow; r++)
                            {
                                for (int c = startCol; c <= endCol; c++)
                                {
                                    try
                                    {
                                        Cell targetCell = cells[r, c];
                                        Style style = targetCell.GetStyle();

                                        // Set thin black borders on all four sides
                                        style.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
                                        style.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
                                        style.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
                                        style.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;

                                        style.Borders[BorderType.TopBorder].Color = Color.Black;
                                        style.Borders[BorderType.BottomBorder].Color = Color.Black;
                                        style.Borders[BorderType.LeftBorder].Color = Color.Black;
                                        style.Borders[BorderType.RightBorder].Color = Color.Black;

                                        targetCell.SetStyle(style);
                                    }
                                    catch (Exception cellEx)
                                    {
                                        Console.Error.WriteLine($"Error applying border to cell [{r}, {c}]: {cellEx.Message}");
                                    }
                                }
                            }

                            Console.WriteLine($"Unmerged and applied borders to range: {mergedRange.RefersTo}");
                        }
                    }
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
