// Title: How to programmatically change a column chart to a line chart and export the workbook as PDF using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# change column chart to line chart before PDF export | convert Excel column chart to line chart with Aspose.Cells .NET | replace chart type programmatically Aspose.Cells C# example | export workbook to PDF after updating chart type using Aspose.Cells | iterate worksheets and modify chart types Aspose.Cells C#
// Tags: Aspose.Cells chart type conversion C# | column to line chart Aspose.Cells | Aspose.Cells PDF export after chart update | modify Excel chart programmatically .NET | Aspose.Cells workbook chart iteration

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

// The sample loads an Excel workbook, loops through each worksheet's charts, changes any chart of type Column to a Line chart, and then saves the workbook as a PDF. If the input file is missing, it creates a sample workbook containing a column chart before performing the conversion.
class Program
{
    static void Main(string[] args)
    {
        // Define input and output file paths
        string inputPath = "input.xlsx";
        string outputPath = "output.pdf";

        try
        {
            // Ensure the input workbook exists; if not, create a sample workbook with a column chart
            if (!File.Exists(inputPath))
            {
                CreateSampleWorkbookWithColumnChart(inputPath);
                Console.WriteLine($"Sample workbook created at '{inputPath}'.");
            }

            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Console.WriteLine($"Workbook '{inputPath}' loaded successfully.");

            // Iterate through all worksheets and their charts
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                int chartCount = sheet.Charts.Count;
                if (chartCount == 0)
                {
                    continue;
                }

                Console.WriteLine($"Worksheet '{sheet.Name}' contains {chartCount} chart(s).");

                for (int i = 0; i < chartCount; i++)
                {
                    Chart chart = sheet.Charts[i];
                    Console.WriteLine($" - Original Chart[{i}] Type: {chart.Type}");

                    // Change only column charts to line charts
                    if (chart.Type == ChartType.Column)
                    {
                        chart.Type = ChartType.Line;
                        Console.WriteLine($"   -> Chart[{i}] type changed to Line.");
                    }
                    else
                    {
                        Console.WriteLine($"   -> Chart[{i}] is not a Column chart; no change applied.");
                    }
                }
            }

            // Save the workbook as PDF
            workbook.Save(outputPath, SaveFormat.Pdf);
            Console.WriteLine($"Workbook saved as PDF to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }

    /// <param name="filePath">The full path where the workbook will be saved.</param>
    private static void CreateSampleWorkbookWithColumnChart(string filePath)
    {
        // Create a new workbook and get the first worksheet
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];
        ws.Name = "Data";

        // Populate sample data
        ws.Cells["A1"].PutValue("Month");
        ws.Cells["B1"].PutValue("Sales");
        string[] months = { "Jan", "Feb", "Mar", "Apr", "May", "Jun" };
        double[] sales = { 1200, 1500, 1800, 1600, 2000, 2100 };

        for (int i = 0; i < months.Length; i++)
        {
            ws.Cells[i + 1, 0].PutValue(months[i]);   // Column A
            ws.Cells[i + 1, 1].PutValue(sales[i]);   // Column B
        }

        // Add a Column chart
        int chartIndex = ws.Charts.Add(ChartType.Column, 8, 0, 20, 10);
        Chart chart = ws.Charts[chartIndex];
        chart.Title.Text = "Monthly Sales (Column Chart)";
        chart.NSeries.Add("B2:B7", true);
        chart.NSeries.CategoryData = "A2:A7";

        // Save the workbook
        wb.Save(filePath, SaveFormat.Xlsx);
    }
}
