using System;
using System.Drawing;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // 1. Prepare a two‑dimensional array of strings.
            string[,] data = new string[,]
            {
                { "Product", "Category", "Price", "Quantity" },
                { "Apple",   "Fruit",    "0.50", "120" },
                { "Carrot",  "Vegetable","0.30", "200" },
                { "Bread",   "Bakery",   "1.20", "80" }
            };

            // 2. Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // 3. Import the array into the worksheet starting at cell A1 (row 0, column 0).
            //    The last parameter (false) means we are not inserting rows/columns, just writing values.
            worksheet.Cells.ImportTwoDimensionArray(data, 0, 0, false);

            // 4. Define a custom style for the header row.
            Style headerStyle = workbook.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.Font.Size = 14;
            headerStyle.Font.Color = Color.White;
            headerStyle.ForegroundColor = Color.DarkBlue;
            headerStyle.Pattern = BackgroundType.Solid;

            // 5. Create a StyleFlag indicating which style attributes to apply.
            //    Using All = true applies every attribute set in the style.
            StyleFlag flag = new StyleFlag { All = true };

            // 6. Apply the style to the first row (header).
            //    Create a range that covers the header row across all columns of the imported data.
            int headerColumns = data.GetLength(1);
            Aspose.Cells.Range headerRange = worksheet.Cells.CreateRange(0, 0, 1, headerColumns);
            headerRange.ApplyStyle(headerStyle, flag);

            // 7. Save the workbook to a file.
            string outputPath = "HeaderStyled.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}