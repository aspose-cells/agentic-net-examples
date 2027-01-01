using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace ExcelCommentsToPdfFootnotes
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string inputExcelPath = "input.xlsx";
            string outputPdfPath = "output.pdf";

            // Verify input file exists
            if (!File.Exists(inputExcelPath))
            {
                Console.WriteLine($"Error: Input file \"{inputExcelPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputExcelPath);

                // -----------------------------------------------------------------
                // 1. Gather comments per worksheet and append them as footnotes
                // -----------------------------------------------------------------
                for (int wsIndex = 0; wsIndex < workbook.Worksheets.Count; wsIndex++)
                {
                    Worksheet ws = workbook.Worksheets[wsIndex];
                    CommentCollection comments = ws.Comments;

                    if (comments == null || comments.Count == 0)
                        continue; // No comments on this sheet

                    // Build footnote text
                    List<string> commentLines = new List<string>();
                    foreach (Comment comment in comments)
                    {
                        // Convert row/column indexes to cell name (e.g., "A1")
                        string cellName = CellsHelper.CellIndexToName(comment.Row, comment.Column);
                        commentLines.Add($"{cellName}: {comment.Note}");
                    }
                    string footnoteText = string.Join(Environment.NewLine, commentLines);

                    // Determine where to place the footnote (first empty row after data)
                    int lastDataRow = ws.Cells.MaxDataRow;
                    int footnoteRow = (lastDataRow >= 0 ? lastDataRow + 2 : 1); // leave one empty row

                    // Determine the range to merge (cover all used columns)
                    int lastDataColumn = ws.Cells.MaxDataColumn;
                    int mergeColumnCount = lastDataColumn + 1; // number of columns to merge

                    // Create the cell for the footnote
                    Cell footnoteCell = ws.Cells[footnoteRow, 0];
                    footnoteCell.PutValue(footnoteText);

                    // Merge cells across the used width
                    if (mergeColumnCount > 0)
                    {
                        ws.Cells.CreateRange(footnoteRow, 0, 1, mergeColumnCount).Merge();
                    }

                    // Apply a style for smaller italic font
                    Style style = footnoteCell.GetStyle();
                    style.Font.Size = 9;
                    style.Font.IsItalic = true;
                    footnoteCell.SetStyle(style);
                }

                // -----------------------------------------------------------------
                // 2. Save workbook to PDF – one page per sheet
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true
                };

                // Ensure output directory exists
                string outputDir = Path.GetDirectoryName(outputPdfPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"Workbook with footnotes saved to PDF \"{outputPdfPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}