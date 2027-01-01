// Title: Create a green‑to‑yellow horizontal gradient fill for progress cells in an Excel worksheet using Aspose.Cells for .NET
// Common Searches: how to apply a green to yellow horizontal gradient to a column of cells with Aspose.Cells C# | Aspose.Cells set two‑color gradient style for progress percentages in Excel | C# code to add horizontal gradient fill to Excel cells using Aspose.Cells API | format progress column with gradient colors in .NET using Aspose.Cells | apply two‑color gradient background to an Excel range programmatically in C#
// Tags: SetTwoColorGradient Aspose.Cells C# | horizontal gradient cell style .NET | progress column gradient formatting Excel | apply two‑color gradient fill Aspose.Cells | Excel cell background gradient Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;   // Required for GradientStyleType

// The example loads or creates a workbook, ensures a "Progress" worksheet exists, iterates through the progress values in column B, and uses Style.SetTwoColorGradient with GradientStyleType.Horizontal to apply a green‑to‑yellow gradient background to each cell before saving the result.
class Program
{
    static void Main()
    {
        // Paths for input and output workbooks.
        string inputPath = "ProgressData.xlsx";
        string outputPath = "ProgressData_Gradient.xlsx";

        Workbook workbook = null;

        try
        {
            // Load existing workbook if it exists; otherwise create a sample workbook.
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Progress";

                // Header
                sheet.Cells["A1"].PutValue("Task");
                sheet.Cells["B1"].PutValue("Progress (%)");

                // Sample data
                string[] tasks = { "Design", "Development", "Testing", "Deployment" };
                int[] progresses = { 20, 45, 70, 90 };

                for (int i = 0; i < tasks.Length; i++)
                {
                    sheet.Cells[i + 2, 0].PutValue(tasks[i]);          // Column A
                    sheet.Cells[i + 2, 1].PutValue(progresses[i]);    // Column B
                }

                workbook.Save(inputPath);
                Console.WriteLine($"Created sample workbook \"{inputPath}\".");
            }

            // Get the worksheet named "Progress".
            Worksheet progressSheet = workbook.Worksheets["Progress"];
            if (progressSheet == null)
            {
                Console.WriteLine("Worksheet named \"Progress\" not found. Exiting.");
                return;
            }

            // Determine the last used row.
            int lastRow = progressSheet.Cells.MaxDataRow;
            if (lastRow < 1)
            {
                Console.WriteLine("No data rows found in the worksheet. Exiting.");
                return;
            }

            // Apply a green‑to‑yellow horizontal gradient to each progress cell.
            for (int row = 1; row <= lastRow; row++) // Row index is zero‑based; row 1 = second row.
            {
                Cell progressCell = progressSheet.Cells[row, 1]; // Column B

                if (progressCell.Type == CellValueType.IsNull)
                    continue;

                Style style = progressCell.GetStyle();

                // Set two‑color gradient: green → yellow, horizontal.
                style.SetTwoColorGradient(Color.Green, Color.Yellow, GradientStyleType.Horizontal, 1);
                style.IsGradient = true;

                progressCell.SetStyle(style);
            }

            // Save the modified workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Gradient applied and workbook saved as \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
