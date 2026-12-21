// Title: Add a visible “Pending review” comment to each cell in the named range "ReviewNotes" using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add a comment to every cell in a named range | How to insert reviewer notes into an Excel named range with Aspose.Cells | C# code to add visible comments to cells defined by a named range in a workbook | Iterate through a named range and attach comments using Aspose.Cells .NET | Save workbook after programmatically adding comments to a range with Aspose.Cells
// Tags: add comment to cells Aspose.Cells C# | named range comment insertion Aspose.Cells | visible cell comment Excel Aspose.Cells | iterate named range cells Aspose.Cells | save workbook after comment addition Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ReviewNotesCommenter
{
    // The example loads an Excel workbook, retrieves the named range "ReviewNotes", loops through each cell in that range, and adds a visible comment authored by "Reviewer" with the note "Pending review". After processing, the workbook is saved to a new file. The code includes checks for missing files, absent named ranges, comment insertion errors, and save failures.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" was not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Retrieve the named range "ReviewNotes"
                // Use GetRangeByName which is available across Aspose.Cells versions
                Aspose.Cells.Range reviewRange = workbook.Worksheets.GetRangeByName("ReviewNotes");
                if (reviewRange == null)
                {
                    Console.WriteLine("Named range \"ReviewNotes\" was not found in the workbook.");
                    return;
                }

                // The worksheet that contains the named range
                Worksheet ws = reviewRange.Worksheet;

                // Iterate over every cell in the range and add a comment
                for (int i = 0; i < reviewRange.RowCount; i++)
                {
                    for (int j = 0; j < reviewRange.ColumnCount; j++)
                    {
                        int row = reviewRange.FirstRow + i;
                        int column = reviewRange.FirstColumn + j;

                        try
                        {
                            // Add a comment to the cell (author: "Reviewer", note: "Pending review")
                            int commentIndex = ws.Comments.Add(row, column);
                            Comment comment = ws.Comments[commentIndex];
                            comment.Author = "Reviewer";
                            comment.Note = "Pending review";
                            comment.IsVisible = true; // make the comment visible by default
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Failed to add comment to cell ({row}, {column}): {ex.Message}");
                        }
                    }
                }

                // Save the modified workbook
                try
                {
                    workbook.Save(outputPath);
                    Console.WriteLine($"Comments added successfully. Workbook saved to \"{outputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
