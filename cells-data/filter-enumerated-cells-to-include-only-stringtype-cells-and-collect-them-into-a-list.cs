// Title: How to filter and collect only string‑type cells from an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# iterate over worksheet cells and select only text values | C# code to get list of cells with string data in an Excel file using Aspose.Cells | filter cells by CellValueType.IsString in Aspose.Cells .NET example | retrieve addresses of string‑type cells from a workbook with Aspose.Cells | enumerate all cells in a worksheet and collect string cells into List<Cell> Aspose.Cells
// Tags: filter string cells Aspose.Cells .NET | enumerate worksheet cells Aspose.Cells C# | CellValueType.IsString Aspose.Cells example | collect text cells into List<Cell> C# | retrieve cell addresses string values Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace FilterStringCellsDemo
{
    // The sample loads an Excel workbook, accesses the first worksheet, iterates through every cell, checks each cell's Type for CellValueType.IsString, adds matching cells to a List<Cell>, and then outputs the total examined cells, the count of string‑type cells, and each cell's address with its string value.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input workbook path
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

            // Verify that the file exists before attempting to load it
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Get the first worksheet (you can change the index as needed)
                Worksheet worksheet = workbook.Worksheets[0];

                // Access the Cells collection
                Cells cells = worksheet.Cells;

                // List to hold cells that contain string values
                List<Cell> stringCells = new List<Cell>();

                // Enumerate all cells in the worksheet
                foreach (Cell cell in cells)
                {
                    // Check if the cell's type is string
                    if (cell.Type == CellValueType.IsString)
                    {
                        stringCells.Add(cell);
                    }
                }

                // Output the results
                Console.WriteLine($"Total cells examined: {cells.Count}");
                Console.WriteLine($"String‑type cells found: {stringCells.Count}");

                if (stringCells.Count > 0)
                {
                    Console.WriteLine("Values of string‑type cells:");
                    foreach (Cell strCell in stringCells)
                    {
                        // Display address and value
                        Console.WriteLine($"{strCell.Name}: \"{strCell.StringValue}\"");
                    }
                }
                else
                {
                    Console.WriteLine("No string‑type cells were found in the worksheet.");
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
