using System;
using System.IO;
using Aspose.Cells;

namespace IconSetConditionalFormattingDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate the range C3:C12 with sample numeric values
                for (int row = 2; row <= 11; row++) // rows 3 to 12 (zero‑based)
                {
                    cells[row, 2].PutValue(row - 1); // incremental values
                }

                // Add a new conditional formatting collection to the worksheet
                int cfIndex = sheet.ConditionalFormattings.Add();
                FormatConditionCollection cfCollection = sheet.ConditionalFormattings[cfIndex];

                // Define the cell area C3:C12 (zero‑based indices)
                CellArea area = new CellArea
                {
                    StartRow = 2,   // row 3
                    EndRow = 11,    // row 12
                    StartColumn = 2, // column C
                    EndColumn = 2
                };
                cfCollection.AddArea(area);

                // Add an Icon Set condition
                int conditionIndex = cfCollection.AddCondition(FormatConditionType.IconSet);
                FormatCondition condition = cfCollection[conditionIndex];

                // Hide the numeric values and show only the icons
                condition.IconSet.ShowValue = false;

                // Save the workbook
                string outputPath = "IconSetDemo.xlsx";

                // Ensure the output directory exists (handles cases where only a file name is provided)
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}