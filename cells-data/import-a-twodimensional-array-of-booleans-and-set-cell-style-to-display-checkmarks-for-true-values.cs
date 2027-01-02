using System;
using Aspose.Cells;

namespace BooleanCheckmarkDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Sample two‑dimensional boolean array
            bool[,] boolData = new bool[,]
            {
                { true,  false, true  },
                { false, true,  false },
                { true,  true,  false }
            };

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Create a style that displays a checkmark (✔) for true values.
            // The custom number format "✔;" shows a checkmark for non‑zero (true) values
            // and nothing for zero (false) values.
            Style checkStyle = workbook.CreateStyle();
            checkStyle.Custom = "✔;";

            // Optionally set the font to a common font that supports the checkmark glyph
            checkStyle.Font.Name = "Arial";

            // Populate the worksheet with the boolean data and apply the style to true cells
            int rows = boolData.GetLength(0);
            int cols = boolData.GetLength(1);

            for (int i = 0; i < rows; i++)
            {
                for (int j = 0; j < cols; j++)
                {
                    // Put the boolean value into the cell
                    worksheet.Cells[i, j].PutValue(boolData[i, j]);

                    // Apply the checkmark style only when the value is true
                    if (boolData[i, j])
                    {
                        worksheet.Cells[i, j].SetStyle(checkStyle);
                    }
                }
            }

            // Auto‑fit columns for better visibility
            worksheet.AutoFitColumns();

            // Save the workbook
            string outputPath = "BooleanCheckmarks.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to '{outputPath}'. True values are displayed as checkmarks.");
        }
    }
}