// Title: Auto‑fit row height for merged cells containing wrapped text using AutoFitterOptions in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# auto fit rows that contain merged cells with wrapped text | How to use AutoFitterOptions.AutoFitMergedCellsType EachLine in Aspose.Cells | Set maximum row height while auto‑fitting rows with Aspose.Cells .NET | AutoFitRows OnlyAuto option to affect only rows without explicit height | Auto‑fit rows after merging cells A2:B3 using Aspose.Cells
// Tags: AutoFitterOptions EachLine merged cells | Worksheet.AutoFitRows wrapped text handling | AutoFitMergedCellsType configuration Aspose.Cells | MaxRowHeight limit for auto‑fit rows | OnlyAuto option for selective row auto‑fit

using System;
using System.IO;
using Aspose.Cells;

// The example creates a workbook, merges cells A2:B3, applies a wrapped‑text style, configures AutoFitterOptions (EachLine, Paragraph, OnlyAuto, MaxRowHeight), calls Worksheet.AutoFitRows with these options, optionally auto‑fits columns, and saves the workbook as an XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Populate cells with sample data
            sheet.Cells["A1"].PutValue("Short text");
            sheet.Cells["A2"].PutValue("This is a longer text that will need to wrap and be displayed in a merged cell.");
            sheet.Cells["A3"].PutValue("Another line with\nline break to test height.");

            // Merge cells A2:B3 (rows 1-2, columns 0-1)
            // Parameters: firstRow, firstColumn, totalRows, totalColumns
            sheet.Cells.Merge(1, 0, 2, 2);

            // Apply wrap text style to the merged cell area
            Style wrapStyle = workbook.CreateStyle();
            wrapStyle.IsTextWrapped = true;
            sheet.Cells["A2"].SetStyle(wrapStyle);

            // Configure AutoFitterOptions to handle merged cells
            AutoFitterOptions options = new AutoFitterOptions
            {
                // EachLine treats each line of merged cell text separately for height calculation
                AutoFitMergedCellsType = AutoFitMergedCellsType.EachLine,
                // Paragraph ensures wrapped text is considered as a paragraph
                AutoFitWrappedTextType = AutoFitWrappedTextType.Paragraph,
                // OnlyAuto = true limits autofit to rows without a custom height
                OnlyAuto = true,
                // Optional: limit maximum row height to avoid excessively tall rows
                MaxRowHeight = 200
            };

            // AutoFit all rows using the configured options
            sheet.AutoFitRows(options);

            // AutoFit columns for better visibility (optional)
            sheet.AutoFitColumns();

            // Save the workbook to the desktop
            string outputPath = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
                "AutoFitRowsMergedDemo.xlsx");

            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine("Workbook successfully saved to: " + outputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
