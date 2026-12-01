// Title: Create PDF pages with Excel cell comments as footnotes using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add Excel comment text as footnote on each PDF page | how to export worksheet comments to PDF footnotes with Aspose.Cells | Aspose.Cells .NET generate PDF with comments listed as footnotes | convert Excel comments to merged footnote rows before saving as PDF in C# | set OnePagePerSheet and include comments as footnotes using Aspose.Cells | extract cell address and comment for PDF footnote using Aspose.Cells API
// Tags: Aspose.Cells add footnote rows from comments | PDF footnote generation from Excel comments | C# merge cells for footnote span Aspose.Cells | OnePagePerSheet PDF save option Aspose.Cells | extract comment note with cell address Aspose.Cells | style italic gray footnote Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExcelCommentsToPdfFootnotes
{
    // The example loads an Excel workbook, collects each worksheet's cell comments, builds a formatted footnote string that includes cell addresses, inserts the footnote as an italic gray merged row after the last data row, and saves the workbook to PDF with one page per sheet using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputExcelPath = "input.xlsx";
            string outputPdfPath = "output.pdf";

            // Verify the input file exists
            if (!File.Exists(inputExcelPath))
            {
                Console.WriteLine($"Error: The file \"{inputExcelPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputExcelPath);

                // Process each worksheet to collect comments and add them as footnotes
                for (int sheetIndex = 0; sheetIndex < workbook.Worksheets.Count; sheetIndex++)
                {
                    Worksheet sheet = workbook.Worksheets[sheetIndex];
                    CommentCollection comments = sheet.Comments;

                    if (comments == null || comments.Count == 0)
                        continue; // No comments on this sheet

                    // Build a footnote string that lists each comment with its cell address
                    List<string> footnoteLines = new List<string>();
                    foreach (Comment comment in comments)
                    {
                        // Retrieve the cell name using the comment's row and column
                        string cellName = sheet.Cells[comment.Row, comment.Column].Name;
                        string note = comment.Note ?? string.Empty;
                        footnoteLines.Add($"{cellName}: {note}");
                    }

                    // Combine lines into a single footnote text (separate lines with line breaks)
                    string footnoteText = string.Join(Environment.NewLine, footnoteLines);

                    // Determine where to place the footnote – after the last used row
                    int lastRow = sheet.Cells.MaxDataRow;
                    int footnoteRow = lastRow + 2; // leave one empty row for visual separation

                    // Insert the footnote text into the first column of the footnote row
                    Cell footnoteCell = sheet.Cells[footnoteRow, 0];
                    footnoteCell.PutValue(footnoteText);

                    // Apply a simple style to make the footnote distinguishable
                    Style footnoteStyle = workbook.CreateStyle();
                    footnoteStyle.Font.IsItalic = true;
                    footnoteStyle.Font.Color = System.Drawing.Color.Gray;
                    footnoteStyle.IsTextWrapped = true;
                    footnoteCell.SetStyle(footnoteStyle);

                    // Optionally merge cells across the used columns to make the footnote span the width of the sheet
                    int lastColumn = sheet.Cells.MaxDataColumn;
                    if (lastColumn > 0)
                        sheet.Cells.Merge(footnoteRow, 0, 1, lastColumn + 1);
                }

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF successfully created at \"{outputPdfPath}\" with comments added as footnotes.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
