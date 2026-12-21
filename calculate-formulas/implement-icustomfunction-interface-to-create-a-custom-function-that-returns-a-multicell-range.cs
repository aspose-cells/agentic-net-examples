using System;
using Aspose.Cells;

public class Program
{
    public static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Get the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Sample 2x2 data
            object[,] data = new object[,]
            {
                { 1, 2 },
                { 3, 4 }
            };

            // Populate cells manually (ImportArray overload for object[,] may not be available in older versions)
            int rows = data.GetLength(0);
            int cols = data.GetLength(1);
            for (int i = 0; i < rows; i++)
            {
                for (int j = 0; j < cols; j++)
                {
                    sheet.Cells[i, j].PutValue(data[i, j]);
                }
            }

            // Save the workbook
            string outputPath = "CustomFunctionMultiCellRange.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}