// Title: How to perform a backward search for the text "Error" in cells I1:I200 with Aspose.Cells for .NET
// Common Searches: C# find the last occurrence of 'Error' in column I using Aspose.Cells | Aspose.Cells reverse search within a specific range in Excel | search upwards for a value in Excel worksheet with FindOptions in .NET | how to locate a cell containing a string starting from the bottom of a range in Aspose.Cells | retrieve cell address of 'Error' by iterating cells in reverse order with Aspose.Cells C#
// Tags: Aspose.Cells backward text search in Excel column | FindOptions SearchDirection usage in Aspose.Cells | C# reverse iteration over worksheet cells | search range I1:I200 for specific value Aspose.Cells | locate last matching cell in Excel with Aspose.Cells API

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsFindBackwardDemo
{
    // The example loads an existing workbook or creates a new one, populates column I (cells I1 to I200) with sample data placing the word "Error" at a known row, then scans the column from the bottom upward to find the cell containing "Error" and prints its address, illustrating how to implement a backward search in a defined range using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xlsx";

            try
            {
                // Load existing workbook or create a sample one if the file is missing.
                Workbook workbook;
                if (File.Exists(inputFile))
                {
                    workbook = new Workbook(inputFile);
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    Cells c = ws.Cells;

                    // Populate I1:I200 with sample data; place "Error" at a known position.
                    for (int row = 0; row < 200; row++)
                    {
                        string value = (row == 150) ? "Error" : $"Value{row + 1}";
                        c[row, 8].PutValue(value); // Column I = index 8
                    }

                    workbook.Save(inputFile);
                }

                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Perform a backward search for "Error" in column I (rows 0‑199).
                Cell foundCell = null;
                for (int row = 199; row >= 0; row--)
                {
                    Cell cell = cells[row, 8]; // Column I
                    if (cell.Value != null && cell.Value.ToString() == "Error")
                    {
                        foundCell = cell;
                        break;
                    }
                }

                if (foundCell != null)
                {
                    Console.WriteLine($"Found \"Error\" at address: {foundCell.Name}");
                }
                else
                {
                    Console.WriteLine("The text \"Error\" was not found in the range I1:I200.");
                }
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
