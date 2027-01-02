using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Define a two‑dimensional array of strings
            string[,] data = new string[,]
            {
                { "Short", "This is a longer piece of text that should wrap within the cell", "Another short" },
                { "Line1\nLine2", "Text with a very very long sentence that will definitely need wrapping to be fully visible", "End" },
                { "1234567890", "Mixed content: 12345 abcde FGHIJ", "Last cell" }
            };

            int rowCount = data.GetLength(0);
            int colCount = data.GetLength(1);

            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Populate the worksheet with the array values
            for (int i = 0; i < rowCount; i++)
            {
                for (int j = 0; j < colCount; j++)
                {
                    cells[i, j].PutValue(data[i, j]);
                }
            }

            // Create a style with text wrap enabled
            Style wrapStyle = workbook.CreateStyle();
            wrapStyle.IsTextWrapped = true;

            // Define a StyleFlag to apply all style attributes
            StyleFlag flag = new StyleFlag();
            flag.All = true;

            // Apply the wrap style to the entire used range
            cells.ApplyStyle(wrapStyle, flag);

            // Auto‑fit columns to see the effect more clearly (use Worksheet method)
            worksheet.AutoFitColumns(0, colCount - 1);

            // Save the workbook
            string outputPath = "WrappedTextDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'. All cells have text wrap enabled.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}