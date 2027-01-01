// Title: How to set the width of column 3 in an Excel worksheet using Aspose.Cells Cells.SetColumnWidth (C#)
// Common Searches: C# Aspose.Cells set width of third column to 20 characters | How to use Cells.SetColumnWidth to change column size in an .xlsx file | Programmatically adjust column width by index with Aspose.Cells | Aspose.Cells example for setting column width in a worksheet | Set column width in Excel using Aspose.Cells C# API
// Tags: Aspose.Cells column width C# | Cells.SetColumnWidth method | zero based column index Aspose.Cells | save workbook after modifying column width | Excel column sizing with Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace SetColumnWidthDemo
{
    // The sample loads an existing workbook or creates a new one, accesses the first worksheet, and uses Cells.SetColumnWidth to set column 3 (zero‑based index 2) to a width of 20 characters, writes sample data to demonstrate the change, and saves the file as output.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Define file names
            const string inputFile = "input.xlsx";
            const string outputFile = "output.xlsx";

            // Create a workbook instance
            Workbook workbook = null;

            try
            {
                if (File.Exists(inputFile))
                {
                    // Load existing workbook
                    workbook = new Workbook(inputFile);
                    Console.WriteLine($"Loaded workbook from \"{inputFile}\".");
                }
                else
                {
                    // Create a new workbook if the input file does not exist
                    workbook = new Workbook();
                    Console.WriteLine($"Input file \"{inputFile}\" not found. Created a new workbook.");
                }

                // Access the first worksheet (index 0)
                Worksheet worksheet = workbook.Worksheets[0];

                // Access the Cells collection
                Cells cells = worksheet.Cells;

                // Column index is zero‑based. Column 3 => index 2.
                int columnIndex = 2;

                // Desired width in characters (0 – 255). Example: 20 characters.
                double columnWidth = 20.0;

                // Set the column width using the exact API signature:
                // public void SetColumnWidth(int column, double width)
                cells.SetColumnWidth(columnIndex, columnWidth);
                Console.WriteLine($"Set width of column {columnIndex + 1} to {columnWidth} characters.");

                // Optionally, put some data to visualize the width change
                cells[0, columnIndex].PutValue("Wide Column Header");
                cells[1, columnIndex].PutValue("Sample Data");

                // Save the workbook
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
