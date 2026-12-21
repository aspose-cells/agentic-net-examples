using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

class Program
{
    static void Main()
    {
        try
        {
            // Initialize a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Fill some sample data into a range (A1:C10)
            for (int row = 0; row < 10; row++)
            {
                for (int col = 0; col < 3; col++)
                {
                    sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            // Convert the filled range to a table (ListObject)
            int firstRow = 0;
            int firstColumn = 0;
            int totalRows = 10;
            int totalColumns = 3;

            // Add a ListObject; the last parameter indicates that the range has a header row
            int listObjectIndex = sheet.ListObjects.Add(firstRow, firstColumn, totalRows, totalColumns, true);
            ListObject table = sheet.ListObjects[listObjectIndex];
            table.ShowHeaderRow = true;
            // Use the correct property name for the total row visibility
            table.ShowTotals = false;
            table.TableStyleType = TableStyleType.TableStyleMedium2;

            // Define file paths
            string xlsxPath = "OriginalWorkbook.xlsx";
            string odsPath = "ConvertedWorkbook.ods";

            // Save the workbook in original XLSX format
            try
            {
                workbook.Save(xlsxPath, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save XLSX file: {ex.Message}");
                return;
            }

            // Save the same workbook in ODS format
            try
            {
                workbook.Save(odsPath, SaveFormat.Ods);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save ODS file: {ex.Message}");
                return;
            }

            // Get file sizes (ensure files exist before accessing)
            long xlsxSize = File.Exists(xlsxPath) ? new FileInfo(xlsxPath).Length : 0;
            long odsSize = File.Exists(odsPath) ? new FileInfo(odsPath).Length : 0;

            // Output size information and reduction percentage
            Console.WriteLine($"XLSX file size: {xlsxSize} bytes");
            Console.WriteLine($"ODS file size: {odsSize} bytes");

            if (xlsxSize > 0)
            {
                double reduction = ((double)(xlsxSize - odsSize) / xlsxSize) * 100;
                Console.WriteLine($"File size reduction: {reduction:F2}%");
            }
            else
            {
                Console.WriteLine("Original XLSX file size is zero; cannot compute reduction.");
            }
        }
        catch (Exception ex)
        {
            // Log any unexpected errors
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}