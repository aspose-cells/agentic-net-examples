using System;
using System.Collections;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsImportGuidList
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Prepare an ArrayList of GUID strings (uppercase)
                ArrayList guidList = new ArrayList();
                for (int i = 0; i < 5; i++)
                {
                    string guidString = Guid.NewGuid().ToString().ToUpper();
                    guidList.Add(guidString);
                }

                // Import the ArrayList into the worksheet starting at cell A1
                cells.ImportArrayList(guidList, 0, 0, false);
                int importedRows = guidList.Count;
                Console.WriteLine($"Imported {importedRows} rows of GUIDs.");

                // Create a style for the imported cells
                Style style = workbook.CreateStyle();
                style.Font.Size = 12;
                style.Font.Color = Color.DarkBlue;
                style.Font.IsBold = true;

                // Apply the style to the range containing the GUIDs
                StyleFlag flag = new StyleFlag { Font = true };
                cells.CreateRange(0, 0, importedRows, 1).ApplyStyle(style, flag);

                // Auto-fit the column width
                worksheet.AutoFitColumn(0);

                // Save the workbook
                string outputPath = "GuidList.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}