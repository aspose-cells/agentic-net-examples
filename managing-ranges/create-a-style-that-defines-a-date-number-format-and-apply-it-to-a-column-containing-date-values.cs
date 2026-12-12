// Title: Create a date style and apply it to an entire column using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set date number format for an entire column | apply built‑in date format 14 to column A with Aspose.Cells .NET | create and assign a custom date style to an Excel column using Aspose.Cells API | format whole worksheet column as date without changing cell values in C# | use SetStyle to format a column as date in Aspose.Cells
// Tags: Aspose.Cells column date formatting | C# Aspose.Cells set column style | Aspose.Cells built‑in number format 14 | Aspose.Cells custom date style | Aspose.Cells SetStyle column example

using System;
using Aspose.Cells;

// The example creates a new Workbook, populates column A with DateTime values, defines a Style using the built‑in date number format (14) or a custom format, applies the style to the entire first column via SetStyle, and saves the workbook as an XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a new workbook and get the first worksheet.
            using (Workbook workbook = new Workbook())
            {
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Populate column A (index 0) with some date values.
                // We'll put dates in rows 1 through 5 (zero‑based indices 0‑4).
                DateTime[] dates = new DateTime[]
                {
                    new DateTime(2023, 1, 15),
                    new DateTime(2023, 2, 20),
                    new DateTime(2023, 3, 25),
                    new DateTime(2023, 4, 30),
                    DateTime.Today
                };

                for (int i = 0; i < dates.Length; i++)
                {
                    // Cells[row, column] uses zero‑based indexes.
                    worksheet.Cells[i, 0].PutValue(dates[i]);
                }

                // 3. Create a style that defines a date number format.
                // Built‑in number format 14 corresponds to "m/d/yy".
                // You can also use a custom format like "dd‑mm‑yyyy".
                Style dateStyle = workbook.CreateStyle();
                dateStyle.Number = 14;                     // Built‑in date format
                // Alternatively, for a custom format uncomment the next line:
                // dateStyle.Custom = "dd‑mm‑yyyy";

                // 4. Apply the style to the entire first column (column A).
                // Column objects are accessed via worksheet.Cells.Columns[index].
                // SetStyle applies the style to the column without affecting existing cell values.
                worksheet.Cells.Columns[0].SetStyle(dateStyle);

                // 5. Save the workbook to a file.
                string outputPath = "DateStyleExample.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while creating the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
