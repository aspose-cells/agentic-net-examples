// Title: Create an Excel workbook, rename the default sheet, and add a new worksheet with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create workbook and add a second worksheet programmatically | how to rename the default worksheet when generating an Xlsx file with Aspose.Cells | saving a new Excel file with multiple sheets using Aspose.Cells .NET API | write text to cell A1 in two worksheets using Aspose.Cells in C# | list worksheet names after creating a workbook with Aspose.Cells
// Tags: create Excel workbook Aspose.Cells C# | add named worksheet Aspose.Cells .NET | rename default sheet Aspose.Cells API | write value to cell A1 Aspose.Cells | save workbook as Xlsx Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsCreateWorkbook
{
    // The example program creates a new Workbook (Xlsx), renames the default worksheet, adds a new worksheet called "NewWorksheet", writes text to cell A1 on both sheets, saves the file as CreatedWorkbook.xlsx, and prints the workbook’s worksheet count and names, with error handling.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is Xlsx)
                Workbook workbook = new Workbook();

                // Access the default worksheet (index 0) and rename it
                Worksheet defaultSheet = workbook.Worksheets[0];
                defaultSheet.Name = "DefaultSheet";

                // Add a new worksheet with a specific name
                Worksheet newSheet = workbook.Worksheets.Add("NewWorksheet");

                // Write sample data to both worksheets
                defaultSheet.Cells["A1"].PutValue("Hello from the default sheet");
                newSheet.Cells["A1"].PutValue("Hello from the new sheet");

                // Save the workbook to a file in the current directory
                string outputPath = "CreatedWorkbook.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                // Inform the user of success and list worksheets
                Console.WriteLine($"Workbook created and saved to: {outputPath}");
                Console.WriteLine($"Total worksheets: {workbook.Worksheets.Count}");
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Console.WriteLine($"Worksheet {i}: {workbook.Worksheets[i].Name}");
                }
            }
            catch (Exception ex)
            {
                // Report any errors that occur during workbook creation
                Console.Error.WriteLine($"Error creating workbook: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
