using System;
using Aspose.Cells;

namespace HyperlinkInternalExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the default first worksheet (source sheet)
                Worksheet sourceSheet = workbook.Worksheets[0];
                sourceSheet.Name = "SourceSheet";

                // Add a second worksheet (target sheet) and put some data in A1
                int targetIndex = workbook.Worksheets.Add();
                Worksheet targetSheet = workbook.Worksheets[targetIndex];
                targetSheet.Name = "TargetSheet";
                targetSheet.Cells["A1"].PutValue("Destination Cell");

                // Add a hyperlink in the source sheet that points to cell A1 of the target sheet
                // Hyperlink address uses the internal Excel address format: SheetName!CellReference
                // The Add method parameters: firstRow, firstColumn, totalRows, totalColumns, address
                // Here we place the hyperlink in cell B2 (row index 1, column index 1)
                sourceSheet.Hyperlinks.Add(1, 1, 1, 1, "TargetSheet!A1");

                // Optional: set a friendly display text for the hyperlink
                sourceSheet.Cells["B2"].PutValue("Go to Target A1");

                // Save the workbook
                string outputPath = "HyperlinkInternal.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Hyperlink in 'SourceSheet'!B2 points to 'TargetSheet'!A1.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}