// Title: Reorder a worksheet within an Excel workbook and change its tab color using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells move worksheet to first tab and set tab color | How to change Excel sheet tab color after moving sheet with Aspose.Cells .NET | Programmatically reorder worksheets in a .xlsx file using Aspose.Cells and apply custom tab color | Aspose.Cells MoveTo method example for repositioning sheets and updating tab color in C# | Set LightBlue tab color for moved worksheet using Aspose.Cells for .NET
// Tags: Worksheet.MoveTo Aspose.Cells C# | set worksheet tab color Aspose.Cells | reorder Excel sheets programmatically .NET | change Excel sheet tab color using Aspose.Cells | move worksheet within same workbook Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

// The C# program loads an existing workbook (or creates one with sample sheets), selects the worksheet named "Sheet2" (or the second sheet as a fallback), moves it to the first tab position using the Worksheet.MoveTo method, changes its tab color to LightBlue, and saves the updated workbook as "output.xlsx" while handling potential errors.
class Program
{
    static void Main()
    {
        // Define input and output file paths
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        try
        {
            Workbook workbook;

            // Load existing workbook if it exists; otherwise create a new one with sample sheets
            if (File.Exists(inputPath))
            {
                Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                workbook = new Workbook(inputPath);
            }
            else
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook with sample worksheets.");
                workbook = new Workbook();

                // Add sample worksheets
                workbook.Worksheets[0].Name = "Sheet1";
                workbook.Worksheets.Add("Sheet2");
                workbook.Worksheets.Add("Sheet3");

                // Populate some data for demonstration
                workbook.Worksheets["Sheet1"].Cells["A1"].PutValue("Data in Sheet1");
                workbook.Worksheets["Sheet2"].Cells["A1"].PutValue("Data in Sheet2");
                workbook.Worksheets["Sheet3"].Cells["A1"].PutValue("Data in Sheet3");
            }

            // Ensure the workbook has at least two worksheets
            if (workbook.Worksheets.Count < 2)
            {
                Console.WriteLine("The workbook does not contain enough worksheets to perform the move operation.");
                return;
            }

            // Choose the worksheet to move (e.g., the sheet named "Sheet2")
            Worksheet sheetToMove = workbook.Worksheets["Sheet2"];
            if (sheetToMove == null)
            {
                // Fallback: use the second worksheet by index
                sheetToMove = workbook.Worksheets[1];
                Console.WriteLine($"Worksheet \"Sheet2\" not found. Using worksheet at index 1: \"{sheetToMove.Name}\".");
            }
            else
            {
                Console.WriteLine($"Found worksheet \"{sheetToMove.Name}\" to move.");
            }

            // Desired new position (0 = first tab)
            int newPosition = 0;

            // Move the worksheet to the new position
            Console.WriteLine($"Moving worksheet \"{sheetToMove.Name}\" from index {sheetToMove.Index} to index {newPosition}...");
            sheetToMove.MoveTo(newPosition);

            // Update the tab color of the moved worksheet
            Color newTabColor = Color.LightBlue;
            sheetToMove.TabColor = newTabColor;
            Console.WriteLine($"Set tab color of worksheet \"{sheetToMove.Name}\" to {newTabColor.Name}.");

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
