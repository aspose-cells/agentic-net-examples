using System;
using System.IO;
using Aspose.Cells;

namespace DetectEmptyWorksheets
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input Excel file path
            string filePath;
            if (args.Length > 0)
            {
                filePath = args[0];
            }
            else
            {
                Console.Write("Enter the full path to the Excel file: ");
                filePath = Console.ReadLine()?.Trim();
            }

            // Validate the file path
            if (string.IsNullOrEmpty(filePath) || !File.Exists(filePath))
            {
                Console.WriteLine($"Error: The file \"{filePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(filePath);
                WorksheetCollection worksheets = workbook.Worksheets;

                bool foundEmpty = false;

                // Iterate through each worksheet and check MaxDataRow / MaxDataColumn
                for (int i = 0; i < worksheets.Count; i++)
                {
                    Worksheet sheet = worksheets[i];
                    Cells cells = sheet.Cells;

                    int maxRow = cells.MaxDataRow;       // Returns -1 if no data rows
                    int maxCol = cells.MaxDataColumn;    // Returns -1 if no data columns

                    if (maxRow == -1 && maxCol == -1)
                    {
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" (index {i}) is EMPTY.");
                        foundEmpty = true;
                    }
                    else
                    {
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" (index {i}) contains data. MaxDataRow={maxRow}, MaxDataColumn={maxCol}");
                    }
                }

                if (!foundEmpty)
                {
                    Console.WriteLine("No empty worksheets were detected in the workbook.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
            }
        }
    }
}