using Aspose.Cells;
using Aspose.Cells.Tables;
using System;
using System.IO;

class Program
{
    static void Main()
    {
        try
        {
            string filePath = "input.xlsx";

            // Ensure the input file exists before loading
            if (!File.Exists(filePath))
            {
                Console.WriteLine($"File not found: {filePath}");
                return;
            }

            // Load the workbook from the file
            Workbook workbook = new Workbook(filePath);

            // Get the first worksheet (adjust index or name as needed)
            Worksheet worksheet = workbook.Worksheets[0];

            // Choose a cell that belongs to the table (e.g., A1)
            Cell cell = worksheet.Cells["A1"];

            // Retrieve the table (ListObject) that contains this cell
            ListObject table = cell.GetTable();

            if (table != null)
            {
                // Read the display name of the table
                string displayName = table.DisplayName;
                Console.WriteLine("Table Display Name: " + displayName);
            }
            else
            {
                Console.WriteLine("No table found for the specified cell.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}