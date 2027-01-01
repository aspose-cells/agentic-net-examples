// Title: Remove blank columns from the first worksheet of an Excel file using Aspose.Cells for .NET with DeleteOptions (UpdateReference disabled)
// Common Searches: Aspose.Cells C# delete blank columns in first worksheet without updating references | How to use DeleteOptions to remove empty columns from an Excel sheet in .NET | C# code to delete all blank columns in the first sheet of a workbook using Aspose.Cells | Remove empty columns from Excel file using Aspose.Cells DeleteBlankColumns method | Delete blank columns in Aspose.Cells while keeping formulas unchanged
// Tags: Aspose.Cells DeleteBlankColumns API | DeleteOptions UpdateReference false | first worksheet blank column removal | C# Excel blank column deletion | default DeleteOptions usage Aspose.Cells

using System;
using Aspose.Cells;

namespace DeleteBlankColumnsDemo
{
    // The example loads an Excel workbook, checks for at least one worksheet, selects the first worksheet, creates a DeleteOptions object with UpdateReference set to false, deletes all blank columns on that sheet using Cells.DeleteBlankColumns, and saves the modified workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook. Adjust the path as needed.
            const string inputPath = "input.xlsx";
            // Path where the result workbook will be saved.
            const string outputPath = "output.xlsx";

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Ensure the workbook contains at least one worksheet.
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("The workbook does not contain any worksheets.");
                    return;
                }

                // Get the first worksheet (index 0).
                Worksheet firstSheet = workbook.Worksheets[0];

                // Create DeleteOptions with the default settings.
                // We explicitly set UpdateReference to false to avoid updating formulas,
                // named ranges, etc., after the deletion.
                DeleteOptions deleteOptions = new DeleteOptions
                {
                    UpdateReference = false
                };

                // Delete all blank columns in the first worksheet using the options.
                // This method removes columns that contain no data in any cell.
                firstSheet.Cells.DeleteBlankColumns(deleteOptions);

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Blank columns removed successfully. Output saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
