using System;
using Aspose.Cells;

namespace AsposeCellsWrapExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Prepare a two‑dimensional array of strings.
                string[,] data = new string[,]
                {
                    { "Header 1", "Header 2", "Header 3" },
                    { "Short", "This is a longer piece of text that should wrap inside the cell.", "Medium length" },
                    { "Another short", "Another very long text that will definitely need wrapping to be fully visible.", "End" }
                };

                // 2. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 3. Import the array into the worksheet starting at cell A1 (row 0, column 0).
                //    The ImportTwoDimensionArray method expects an object[,] array.
                object[,] objData = new object[data.GetLength(0), data.GetLength(1)];
                for (int i = 0; i < data.GetLength(0); i++)
                {
                    for (int j = 0; j < data.GetLength(1); j++)
                    {
                        objData[i, j] = data[i, j];
                    }
                }

                // false = do not shift existing cells.
                worksheet.Cells.ImportTwoDimensionArray(objData, 0, 0, false);

                // 4. Create a style that enables text wrapping.
                Style wrapStyle = workbook.CreateStyle();
                wrapStyle.IsTextWrapped = true;

                // 5. Define a StyleFlag that tells Aspose.Cells to apply only the wrap setting.
                StyleFlag flag = new StyleFlag
                {
                    WrapText = true
                };

                // 6. Apply the wrap style to the whole used range.
                int totalRows = data.GetLength(0);
                int totalCols = data.GetLength(1);
                Aspose.Cells.Range usedRange = worksheet.Cells.CreateRange(0, 0, totalRows, totalCols);
                usedRange.ApplyStyle(wrapStyle, flag);

                // 7. Optionally, auto‑fit columns so the wrapped text can be seen clearly.
                worksheet.AutoFitColumns();

                // 8. Save the workbook.
                string outputPath = "WrappedTextExample.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}