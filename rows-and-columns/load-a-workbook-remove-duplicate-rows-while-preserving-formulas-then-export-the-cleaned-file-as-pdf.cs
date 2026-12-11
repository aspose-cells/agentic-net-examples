// Title: C# example: Remove duplicate rows while preserving formulas and save Excel workbook as PDF using Aspose.Cells
// Common Searches: Aspose.Cells C# delete duplicate rows but keep cell formulas | How to export an Excel sheet to PDF after removing duplicate rows with Aspose.Cells | C# code to deduplicate rows in a workbook while preserving formulas using Aspose.Cells | Remove duplicate rows in .xlsx and generate PDF with Aspose.Cells .NET | Aspose.Cells recalculate formulas after row deletion before PDF conversion
// Tags: duplicate row removal Aspose.Cells | preserve formulas during row deletion Aspose.Cells | export workbook to PDF Aspose.Cells | hashset row deduplication C# | recalculate formulas Aspose.Cells after row delete

using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace RemoveDuplicateRowsAndExportPdf
{
    // The sample loads an Excel workbook, builds a composite key for each row that includes formula text when present, uses a HashSet to identify duplicate rows, deletes those rows in reverse order, recalculates all formulas, and finally saves the cleaned workbook as a PDF with PdfSaveOptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            const string inputPath = "input.xlsx";
            const string outputPdfPath = "cleaned_output.pdf";

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];

                // Determine the used range
                Cells cells = worksheet.Cells;
                int maxRow = cells.MaxDataRow;      // zero‑based index of last row with data
                int maxColumn = cells.MaxDataColumn; // zero‑based index of last column with data

                // HashSet to store a unique representation of each row
                HashSet<string> seenRows = new HashSet<string>();
                // List to keep indexes of rows that need to be removed
                List<int> rowsToDelete = new List<int>();

                // Iterate through each row
                for (int row = 0; row <= maxRow; row++)
                {
                    // Build a composite key for the current row
                    System.Text.StringBuilder rowKeyBuilder = new System.Text.StringBuilder();

                    for (int col = 0; col <= maxColumn; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell == null)
                        {
                            rowKeyBuilder.Append("|"); // placeholder for empty cell
                            continue;
                        }

                        // Preserve formulas: use the formula text if present, otherwise the value
                        if (!string.IsNullOrEmpty(cell.Formula))
                        {
                            rowKeyBuilder.Append(cell.Formula);
                        }
                        else
                        {
                            // Use the cell's displayed value to avoid type differences
                            rowKeyBuilder.Append(cell.Value?.ToString() ?? string.Empty);
                        }

                        rowKeyBuilder.Append("|"); // delimiter between columns
                    }

                    string rowKey = rowKeyBuilder.ToString();

                    // If the row has been seen before, mark it for deletion
                    if (seenRows.Contains(rowKey))
                    {
                        rowsToDelete.Add(row);
                    }
                    else
                    {
                        seenRows.Add(rowKey);
                    }
                }

                // Delete duplicate rows in reverse order to keep indexes valid
                for (int i = rowsToDelete.Count - 1; i >= 0; i--)
                {
                    int rowIndex = rowsToDelete[i];
                    cells.DeleteRows(rowIndex, 1);
                }

                // Re‑calculate formulas after row deletions
                workbook.CalculateFormula();

                // Save the cleaned workbook as PDF
                // Using default PDF save options; you can customize via PdfSaveOptions if needed
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example customizations (optional)
                    // Compliance = PdfCompliance.PdfA1b,
                    // OnePagePerSheet = true
                };

                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"Workbook processed successfully. Duplicates removed: {rowsToDelete.Count}");
                Console.WriteLine($"Cleaned PDF saved to: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
