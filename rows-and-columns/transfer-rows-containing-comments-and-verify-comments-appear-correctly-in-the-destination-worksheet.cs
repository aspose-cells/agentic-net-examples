// Title: Transfer rows that contain comments and preserve comment author, note, and HTML note using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy rows with comments to another workbook | filter rows by comment presence and transfer them using Aspose.Cells | preserve Excel comment author and HTML note when moving rows with Aspose.Cells | verify transferred comments in destination worksheet Aspose.Cells C# | copy rows containing cell comments while retaining formatting Aspose.Cells .NET
// Tags: row comment transfer Aspose.Cells | cell comment migration .NET | retain comment author Aspose.Cells | comment-based row filtering C# | enumerate worksheet comments Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace TransferRowsWithComments
{
    // The example loads a source workbook, scans each row for any cell comment, and copies only those rows to a new worksheet. It duplicates cell values, formulas, and styles, then recreates each comment in the destination row, preserving the author, plain text note, and HTML note. After saving, it iterates through the destination worksheet's Comments collection and prints each comment’s location, author, and content for verification.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for source and destination workbooks
            string sourcePath = "source.xlsx";
            string destinationPath = "destination.xlsx";

            // Validate source file existence
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source file \"{sourcePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the source workbook
                Workbook srcWorkbook = new Workbook(sourcePath);
                Worksheet srcWorksheet = srcWorkbook.Worksheets[0]; // first worksheet

                // Create a new workbook for the destination
                Workbook destWorkbook = new Workbook();
                Worksheet destWorksheet = destWorkbook.Worksheets[0];
                destWorksheet.Name = "CommentsTransfer";

                // Determine the maximum used column in the source sheet
                int maxColumn = srcWorksheet.Cells.MaxDataColumn;

                // Destination row index starts at 0
                int destRowIndex = 0;

                // Iterate through each row in the source worksheet
                for (int srcRow = 0; srcRow <= srcWorksheet.Cells.MaxDataRow; srcRow++)
                {
                    bool rowHasComment = false;

                    // Check if the current row contains any comment
                    for (int col = 0; col <= maxColumn; col++)
                    {
                        if (srcWorksheet.Comments[srcRow, col] != null)
                        {
                            rowHasComment = true;
                            break;
                        }
                    }

                    // If the row does not contain a comment, skip it
                    if (!rowHasComment)
                        continue;

                    // ----- Copy cell data, formulas, styles, etc. -----
                    for (int col = 0; col <= maxColumn; col++)
                    {
                        Cell srcCell = srcWorksheet.Cells[srcRow, col];
                        Cell destCell = destWorksheet.Cells[destRowIndex, col];
                        srcCell.Copy(destCell);
                    }

                    // ----- Copy comments associated with this row -----
                    for (int col = 0; col <= maxColumn; col++)
                    {
                        Comment srcComment = srcWorksheet.Comments[srcRow, col];
                        if (srcComment != null)
                        {
                            // Add a new comment to the destination worksheet using cell name
                            string cellName = destWorksheet.Cells[destRowIndex, col].Name;
                            int commentIndex = destWorksheet.Comments.Add(cellName);
                            Comment destComment = destWorksheet.Comments[commentIndex];

                            // Transfer author, note and HTML note
                            destComment.Author = srcComment.Author;
                            destComment.Note = srcComment.Note;
                            if (!string.IsNullOrEmpty(srcComment.HtmlNote))
                            {
                                destComment.HtmlNote = srcComment.HtmlNote;
                            }
                        }
                    }

                    // Move to the next destination row
                    destRowIndex++;
                }

                // Save the destination workbook
                destWorkbook.Save(destinationPath);
                Console.WriteLine($"Rows with comments have been transferred and saved to \"{destinationPath}\".");

                // ----- Verification: list comments in the destination worksheet -----
                Console.WriteLine("\nVerification - Comments present in the destination worksheet:");
                foreach (Comment comment in destWorksheet.Comments)
                {
                    Console.WriteLine($"Row: {comment.Row + 1}, Column: {comment.Column + 1}, Author: {comment.Author}");
                    Console.WriteLine($"Note: {comment.Note}");
                    if (!string.IsNullOrEmpty(comment.HtmlNote))
                    {
                        Console.WriteLine($"HTML Note: {comment.HtmlNote}");
                    }
                    Console.WriteLine(new string('-', 40));
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
