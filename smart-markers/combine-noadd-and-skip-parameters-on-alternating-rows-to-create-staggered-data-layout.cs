// Title: Create a staggered Excel layout by writing CSV rows with blank rows using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells write CSV data to Excel with a blank row between each record | How to insert empty rows between data rows when exporting CSV to XLSX using Aspose.Cells | Aspose.Cells staggered row layout example in C# | Using Aspose.Cells to create alternating rows from CSV in a .NET application | Generate Excel file with header style and spaced rows from CSV using Aspose.Cells C#
// Tags: Aspose.Cells CSV to Excel staggered rows | blank row insertion Aspose.Cells C# | header formatting Aspose.Cells workbook | auto-fit column widths Aspose.Cells | alternating row export Aspose.Cells

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

// The example reads a CSV file, writes its header to the first Excel row, then writes each data record to every other row, leaving a blank row between records. It applies bold gray styling to the header, auto‑fits columns, and saves the workbook as an XLSX file using Aspose.Cells for C#.
class Program
{
    static void Main()
    {
        try
        {
            // Path to the source CSV file (you can replace this with your own file)
            string csvPath = "data.csv";

            // Ensure the CSV file exists; create a sample if it does not
            if (!File.Exists(csvPath))
            {
                File.WriteAllLines(csvPath, new[]
                {
                    "Id,Name,Score",
                    "1,Alpha,85",
                    "2,Beta,90",
                    "3,Gamma,78",
                    "4,Delta,92",
                    "5,Epsilon,88"
                });
                Console.WriteLine($"Sample CSV created at '{Path.GetFullPath(csvPath)}'.");
            }

            // Read all lines from the CSV
            string[] csvLines = File.ReadAllLines(csvPath);
            if (csvLines.Length == 0)
            {
                Console.WriteLine("CSV file is empty. Exiting.");
                return;
            }

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "StaggeredData";

            // Access the Cells collection
            Cells cells = sheet.Cells;

            // Write CSV data to the worksheet with alternating (staggered) rows.
            // Row 0 (Excel row 1) will contain the header.
            // For each subsequent data row we write it to rowIndex = (dataRowIndex * 2) + 1,
            // leaving a blank row between each data entry.
            for (int i = 0; i < csvLines.Length; i++)
            {
                string[] fields = csvLines[i].Split(',');

                // Header stays at row 0; data rows are staggered
                int targetRow = i == 0 ? 0 : (i - 1) * 2 + 1;

                for (int col = 0; col < fields.Length; col++)
                {
                    cells[targetRow, col].PutValue(fields[col]);
                }
            }

            // Apply a simple style to the header row
            Style headerStyle = workbook.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = Color.LightGray;
            headerStyle.Pattern = BackgroundType.Solid;
            StyleFlag headerFlag = new StyleFlag { Font = true, CellShading = true };

            // Determine number of columns from the header line
            int columnCount = csvLines[0].Split(',').Length;

            // Create a range covering the header row and apply the style
            Aspose.Cells.Range headerRange = sheet.Cells.CreateRange(0, 0, 1, columnCount);
            headerRange.ApplyStyle(headerStyle, headerFlag);

            // Auto‑fit columns for better appearance
            sheet.AutoFitColumns();

            // Save the workbook
            string outputPath = "StaggeredData.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
