using System;
using System.IO;
using Aspose.Cells;

namespace Example
{
    public class WorksheetSelector
    {
        public void SelectWorksheetAndGetCells()
        {
            try
            {
                string filePath = "input.xlsx";

                // Verify that the input file exists before loading
                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"File not found: {filePath}");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(filePath);

                // Select the worksheet by its name
                Worksheet worksheet = workbook.Worksheets["MySheet"];
                if (worksheet == null)
                {
                    Console.WriteLine("Worksheet 'MySheet' not found.");
                    return;
                }

                // Obtain the Cells collection
                Cells cells = worksheet.Cells;

                // Example usage: read the value of cell A1
                string a1Value = cells["A1"].StringValue;
                Console.WriteLine($"A1 value: {a1Value}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        // Entry point for the application
        public static void Main(string[] args)
        {
            WorksheetSelector selector = new WorksheetSelector();
            selector.SelectWorksheetAndGetCells();
        }
    }
}