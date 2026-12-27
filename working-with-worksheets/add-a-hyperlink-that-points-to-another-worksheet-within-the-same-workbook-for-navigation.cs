using System;
using Aspose.Cells;

namespace InternalHyperlinkDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Access the default first worksheet and rename it to "Sheet1"
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "Sheet1";

                // Add a second worksheet and name it "Sheet2"
                int sheet2Index = workbook.Worksheets.Add();
                Worksheet sheet2 = workbook.Worksheets[sheet2Index];
                sheet2.Name = "Sheet2";

                // Put some sample text in both sheets
                sheet1.Cells["A1"].PutValue("Go to Sheet2");
                sheet2.Cells["A1"].PutValue("Back to Sheet1");

                // -------------------------------------------------
                // Add an internal hyperlink in Sheet1!A1 that points to Sheet2!A1
                // Hyperlinks.Add(row, column, totalRows, totalColumns, address)
                // Row/column are zero‑based indexes.
                // -------------------------------------------------
                // Sheet1!A1 is row 0, column 0, covering 1 row and 1 column.
                // The address for an internal link uses the sheet name followed by an exclamation mark.
                sheet1.Hyperlinks.Add(0, 0, 1, 1, "Sheet2!A1");

                // Add a return hyperlink in Sheet2!A1 that points back to Sheet1!A1
                sheet2.Hyperlinks.Add(0, 0, 1, 1, "Sheet1!A1");

                // Save the workbook to a file
                string outputPath = "InternalHyperlinkDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Hyperlink in Sheet1!A1 points to Sheet2!A1.");
                Console.WriteLine("Hyperlink in Sheet2!A1 points back to Sheet1!A1.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}