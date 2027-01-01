// Title: Import a 2D Boolean array into an Aspose.Cells worksheet and display checkmarks for true values with a custom number format (C#)
// Common Searches: C# Aspose.Cells import bool[,] array into worksheet | show check mark for true cells using custom number format in Aspose.Cells | apply style with custom number format to a range in Aspose.Cells C# | create checkmark symbols for boolean values in Excel using Aspose.Cells | save workbook with boolean checkmarks as .xlsx using Aspose.Cells
// Tags: boolean array import Aspose.Cells C# | custom number format checkmark Aspose.Cells | styleflag numberformat application Aspose.Cells | create range apply style Aspose.Cells | save workbook xlsx Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;

// The example defines a two‑dimensional bool[,] array, creates a new Workbook, writes each boolean value to cells, builds a Style with the custom number format "✔;;" to render a check‑mark for true values, applies this style to the entire imported range using a StyleFlag that enables only the number format, and saves the result as BooleanCheckmarks.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // 1. Define a two‑dimensional boolean array.
            bool[,] boolData = new bool[,]
            {
                { true,  false, true,  false },
                { false, true,  false, true  },
                { true,  true,  false, false }
            };

            // 2. Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // 3. Import the boolean array into the worksheet.
            int rows = boolData.GetLength(0);
            int cols = boolData.GetLength(1);
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    sheet.Cells[r, c].PutValue(boolData[r, c]);
                }
            }

            // 4. Create a style that shows a check‑mark for TRUE values.
            //    The custom number format "✔;;" displays a check‑mark for non‑zero (TRUE) values
            //    and nothing for zero (FALSE) values.
            Style checkStyle = workbook.CreateStyle();
            checkStyle.Custom = "✔;;";

            // 5. Apply the style to the imported range.
            //    Use a StyleFlag to indicate that only the number format should be applied.
            StyleFlag flag = new StyleFlag();
            flag.NumberFormat = true;
            sheet.Cells.CreateRange(0, 0, rows, cols).ApplyStyle(checkStyle, flag);

            // 6. Save the workbook.
            string outputPath = "BooleanCheckmarks.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
