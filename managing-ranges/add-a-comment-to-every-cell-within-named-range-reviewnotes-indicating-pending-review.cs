// Title: Add a hidden "Pending review" comment to each cell in the "ReviewNotes" named range using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add comment to every cell in a named range | How to set a hidden "Pending review" comment for a range in Excel with Aspose.Cells | C# code to add comments to cells defined by a named range using Aspose.Cells | Iterate through named range cells and add a comment with Aspose.Cells example | Add pending review note to cells in the ReviewNotes range via Aspose.Cells .NET
// Tags: Aspose.Cells add hidden comment to named range cells | C# iterate named range cells Aspose.Cells | Aspose.Cells comment.Note property set | Aspose.Cells save workbook after comment modification | Excel pending review comment Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

namespace ReviewNotesCommenter
{
    // The example loads an Excel workbook, retrieves the "ReviewNotes" named range, iterates over each cell in that range, adds (or replaces) a hidden comment with the note "Pending review", and saves the updated workbook to the specified output file.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: ReviewNotesCommenter <inputWorkbookPath> [outputWorkbookPath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length >= 2
                ? args[1]
                : "Reviewed_" + Path.GetFileName(inputPath);

            // Ensure the input file exists before attempting to load it
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Retrieve the named range "ReviewNotes"
                // Use GetRangeByName to obtain the Aspose.Cells.Range object
                Aspose.Cells.Range reviewRange = workbook.Worksheets.GetRangeByName("ReviewNotes");
                if (reviewRange == null)
                {
                    Console.WriteLine("Named range \"ReviewNotes\" was not found in the workbook.");
                    return;
                }

                // The range belongs to a specific worksheet
                Worksheet sheet = reviewRange.Worksheet;
                if (sheet == null)
                {
                    Console.WriteLine("Unable to determine the worksheet for the named range.");
                    return;
                }

                // Iterate through each cell in the range and add a comment
                for (int r = 0; r < reviewRange.RowCount; r++)
                {
                    for (int c = 0; c < reviewRange.ColumnCount; c++)
                    {
                        // Get the actual cell coordinates in the worksheet
                        int rowIndex = reviewRange.FirstRow + r;
                        int colIndex = reviewRange.FirstColumn + c;

                        // Convert cell coordinates to an A1 style address
                        string cellAddress = CellsHelper.CellIndexToName(rowIndex, colIndex);

                        // Add a comment (or replace existing one) to the cell
                        int commentIndex = sheet.Comments.Add(cellAddress);
                        Comment comment = sheet.Comments[commentIndex];
                        comment.Note = "Pending review";
                        comment.IsVisible = false; // Keep the comment hidden by default
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Comments added successfully. Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
