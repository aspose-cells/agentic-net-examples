using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Paths for input and output workbooks
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook;

            // Load existing workbook if it exists; otherwise create a sample workbook
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
            }
            else
            {
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];

                // Header row 1
                ws.Cells["A1"].PutValue("ID");
                ws.Cells["B1"].PutValue("Name");
                ws.Cells["C1"].PutValue("Score");
                ws.Cells["A1"].GetStyle().Font.IsBold = true;
                ws.Cells["B1"].GetStyle().Font.IsBold = true;
                ws.Cells["C1"].GetStyle().Font.IsBold = true;

                // Header row 2 (sub‑header)
                ws.Cells["A2"].PutValue("(auto)");
                ws.Cells["B2"].PutValue("(auto)");
                ws.Cells["C2"].PutValue("(auto)");
                ws.Cells["A2"].GetStyle().Font.IsBold = true;
                ws.Cells["B2"].GetStyle().Font.IsBold = true;
                ws.Cells["C2"].GetStyle().Font.IsBold = true;

                // Header row 3 (description)
                ws.Cells["A3"].PutValue("Unique identifier");
                ws.Cells["B3"].PutValue("Full name");
                ws.Cells["C3"].PutValue("Test result");
                ws.Cells["A3"].GetStyle().Font.IsBold = true;
                ws.Cells["B3"].GetStyle().Font.IsBold = true;
                ws.Cells["C3"].GetStyle().Font.IsBold = true;

                // Data rows start at row 4
                ws.Cells["A4"].PutValue(1);
                ws.Cells["B4"].PutValue("Alice");
                ws.Cells["C4"].PutValue(85);

                ws.Cells["A5"].PutValue(2);
                ws.Cells["B5"].PutValue("Bob");
                ws.Cells["C5"].PutValue(92);

                // Save the sample file so the user can see it
                workbook.Save(inputPath);
            }

            // Work with the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Determine the number of header rows.
            // A row is considered a header row if its first cell is not blank.
            // Counting stops at the first completely empty first cell.
            int headerRowCount = 0;
            int maxRowsToCheck = cells.MaxDataRow + 1; // include the last used row

            for (int row = 0; row <= maxRowsToCheck; row++)
            {
                Cell cell = cells[row, 0];
                // A cell is blank when its type is Null (no value)
                if (cell == null || cell.Type == CellValueType.IsNull)
                    break;

                headerRowCount++;
            }

            Console.WriteLine($"Detected header rows to freeze: {headerRowCount}");

            // Apply FreezePanes if any header rows were detected
            if (headerRowCount > 0)
            {
                // Freeze rows just below the header block; no column freeze
                worksheet.FreezePanes(headerRowCount, 0, headerRowCount, 0);
                Console.WriteLine($"Applied FreezePanes at row index {headerRowCount} (freezing {headerRowCount} rows).");
            }
            else
            {
                Console.WriteLine("No header rows detected; no freeze applied.");
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}