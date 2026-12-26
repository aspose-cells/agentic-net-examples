using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Get the cells collection
            Cells cells = worksheet.Cells;

            // Set the header text in the first cell of the range
            string headerText = "Report Header";
            cells["A1"].PutValue(headerText);

            // Create a range that spans columns A to D in row 1 and merge it
            Aspose.Cells.Range headerRange = cells.CreateRange("A1", "D1");
            headerRange.Merge();

            // Create a style with bold font and centered alignment
            Style style = workbook.CreateStyle();
            style.Font.IsBold = true;
            style.HorizontalAlignment = TextAlignmentType.Center;

            // Define which style attributes to apply
            StyleFlag flag = new StyleFlag
            {
                FontBold = true,
                HorizontalAlignment = true
            };

            // Apply the style to the merged range
            headerRange.ApplyStyle(style, flag);

            // Determine output path and ensure directory exists
            string outputPath = "HeaderMerged.xlsx";
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}