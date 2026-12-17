// Title: Copy formatting from a template row to generated rows using Aspose.Cells CopyStyle in C#
// Common Searches: C# Aspose.Cells copy row style to multiple rows example | How to use Range.CopyStyle to inherit formatting from a template worksheet in .NET | Apply template row formatting to data rows using Aspose.Cells CopyStyle method | Aspose.Cells copy style from source range to destination range C# code sample | Generate Excel report with consistent row formatting using Aspose.Cells CopyStyle
// Tags: Range.CopyStyle Aspose.Cells C# | inherit row formatting Excel Aspose.Cells | template workbook style copying .NET | apply cell style to generated records | auto-fit columns Aspose.Cells after copying style

using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace CopyStyleDemo
{
    // The example loads a template workbook (or creates one), defines a source range (A2:D2) whose style serves as a template, writes a list of records to subsequent rows, copies the source style to each destination row with destRange.CopyStyle(sourceRange), auto‑fits the columns, and saves the resulting workbook.
    class Program
    {
        static void Main(string[] args)
        {
            const string templatePath = "Template.xlsx";
            const string outputPath = "Result.xlsx";

            Workbook workbook = null;

            // Load the template workbook or create a default one if it does not exist.
            if (File.Exists(templatePath))
            {
                try
                {
                    workbook = new Workbook(templatePath);
                    Console.WriteLine($"Loaded template workbook from \"{templatePath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load template workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                Console.WriteLine($"Template file \"{templatePath}\" not found. Creating a default template.");
                workbook = CreateDefaultTemplate();
                try
                {
                    workbook.Save(templatePath);
                    Console.WriteLine($"Default template saved as \"{templatePath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save default template: {ex.Message}");
                    return;
                }
            }

            // Ensure there is at least one worksheet.
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Define the source style range (first data row). We'll assume A2:D2 contains the style we want to copy.
            const string sourceRangeAddress = "A2:D2";
            Aspose.Cells.Range sourceRange = cells.CreateRange(sourceRangeAddress);

            // If the source range has no custom style, apply a sample style.
            if (!HasCustomStyle(sourceRange))
            {
                Console.WriteLine("Source range has no custom style. Applying a sample style to the source range.");
                Style sampleStyle = workbook.CreateStyle();
                sampleStyle.Font.Name = "Calibri";
                sampleStyle.Font.Size = 12;
                sampleStyle.Font.IsBold = true;
                sampleStyle.ForegroundColor = Color.LightYellow;
                sampleStyle.Pattern = BackgroundType.Solid;
                sourceRange.SetStyle(sampleStyle);
            }

            // Sample data to be written as generated records.
            List<string[]> records = new List<string[]>
            {
                new [] { "John Doe", "Sales", "5000", "2023-01-15" },
                new [] { "Jane Smith", "Marketing", "6200", "2023-01-16" },
                new [] { "Bob Johnson", "IT", "7200", "2023-01-17" }
            };

            // Starting row for generated data (row index is 0‑based). We'll start after the source row.
            int startRowIndex = sourceRange.FirstRow + 1; // e.g., row 3 (index 2) if source is row 2.

            for (int i = 0; i < records.Count; i++)
            {
                int currentRow = startRowIndex + i;

                // Write data into columns A‑D.
                for (int col = 0; col < records[i].Length; col++)
                {
                    cells[currentRow, col].PutValue(records[i][col]);
                }

                // Define destination range for the current row.
                string destRangeAddress = $"A{currentRow + 1}:D{currentRow + 1}";
                Aspose.Cells.Range destRange = cells.CreateRange(destRangeAddress);

                // Copy style from source range to destination range.
                try
                {
                    destRange.CopyStyle(sourceRange);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to copy style to range {destRangeAddress}: {ex.Message}");
                }
            }

            // Auto‑fit columns for better appearance.
            for (int col = 0; col < 4; col++)
            {
                sheet.AutoFitColumn(col);
            }

            // Save the result workbook.
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Result workbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save result workbook: {ex.Message}");
            }
        }

        private static Workbook CreateDefaultTemplate()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Header row (A1:D1)
            string[] headers = { "Name", "Department", "Salary", "HireDate" };
            for (int col = 0; col < headers.Length; col++)
            {
                cells[0, col].PutValue(headers[col]);
            }

            // Apply a distinct style to the header row.
            Aspose.Cells.Range headerRange = cells.CreateRange("A1:D1");
            Style headerStyle = wb.CreateStyle();
            headerStyle.Font.Name = "Arial";
            headerStyle.Font.Size = 14;
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = Color.LightBlue;
            headerStyle.Pattern = BackgroundType.Solid;
            headerRange.SetStyle(headerStyle);

            // Empty data row (A2:D2) – this row will be used as the source style for copying.
            // Apply the same style as header to demonstrate inheritance.
            Aspose.Cells.Range dataStyleSource = cells.CreateRange("A2:D2");
            dataStyleSource.SetStyle(headerStyle);

            return wb;
        }

        private static bool HasCustomStyle(Aspose.Cells.Range range)
        {
            foreach (Cell cell in range)
            {
                // If the cell's style differs from the default style, we consider it custom.
                if (cell.GetStyle().Pattern != BackgroundType.None ||
                    cell.GetStyle().Font.IsBold ||
                    cell.GetStyle().ForegroundColor != Color.Empty)
                {
                    return true;
                }
            }
            return false;
        }
    }
}
