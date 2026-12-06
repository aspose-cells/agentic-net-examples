// Title: How to change the default date format of an Excel workbook to dd-mmm-yyyy using Aspose.Cells for .NET (C#)
// Common Searches: how to set a global date format for an Excel workbook using Aspose.Cells in C# | Aspose.Cells C# change default workbook style to dd-mmm-yyyy | set default number format to dd-mmm-yyyy with Aspose.Cells .NET | apply custom date format to all new cells in an Aspose.Cells workbook | C# example for modifying workbook DefaultStyle date pattern Aspose.Cells
// Tags: Aspose.Cells set default workbook date format | C# modify workbook DefaultStyle custom date | global Excel date pattern dd-mmm-yyyy Aspose | custom number format for dates Aspose.Cells | apply default style to all cells Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example loads an existing workbook or creates a new one, updates its DefaultStyle to use the custom number format "dd-mmm-yyyy", applies this style to a sample cell, and saves the workbook, demonstrating how to set a global date format for all cells with Aspose.Cells in C#.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Paths for input and output workbooks
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook;

            // Load existing workbook if it exists; otherwise create a new one
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine("Created a new workbook because the input file was not found.");
            }

            // Retrieve and modify the default style to use a custom date format
            Style defaultStyle = workbook.DefaultStyle;
            defaultStyle.Number = 0;               // Indicates a custom number format
            defaultStyle.Custom = "dd-mmm-yyyy";   // Desired date format
            workbook.DefaultStyle = defaultStyle;  // Apply the modified style

            // Demonstrate the format by inserting a date value into a cell
            Worksheet sheet = workbook.Worksheets[0];
            Cell cell = sheet.Cells["A1"];
            cell.PutValue(DateTime.Now);
            cell.SetStyle(defaultStyle); // Apply the custom style to the cell

            // Save the workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved with default date format \"dd-mmm-yyyy\" to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
