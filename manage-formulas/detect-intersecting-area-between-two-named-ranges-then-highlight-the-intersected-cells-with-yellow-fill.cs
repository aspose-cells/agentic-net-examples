using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = "output.xlsx";

        try
        {
            Workbook workbook;
            Worksheet sheet;

            // Load existing workbook or create a new one with sample data and named ranges
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                sheet = workbook.Worksheets[0];
                Console.WriteLine($"Loaded workbook \"{inputPath}\".");
            }
            else
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                workbook = new Workbook();
                sheet = workbook.Worksheets[0];

                // Populate sample data
                sheet.Cells["A1"].PutValue("Header1");
                sheet.Cells["B1"].PutValue("Header2");
                sheet.Cells["C1"].PutValue("Header3");
                for (int i = 2; i <= 6; i++)
                {
                    sheet.Cells[$"A{i}"].PutValue(i - 1);
                    sheet.Cells[$"B{i}"].PutValue((i - 1) * 10);
                    sheet.Cells[$"C{i}"].PutValue((i - 1) * 100);
                }

                // Define two named ranges that partially overlap
                // Older Aspose.Cells versions require adding the name first, then setting RefersTo
                int idx1 = workbook.Worksheets.Names.Add("Range1");
                Name rangeName1 = workbook.Worksheets.Names[idx1];
                rangeName1.RefersTo = $"{sheet.Name}!B2:D4";

                int idx2 = workbook.Worksheets.Names.Add("Range2");
                Name rangeName2 = workbook.Worksheets.Names[idx2];
                rangeName2.RefersTo = $"{sheet.Name}!C3:E5";

                // Save the sample workbook so the user can inspect it if desired
                workbook.Save(inputPath);
                Console.WriteLine($"Sample workbook saved as \"{inputPath}\".");
            }

            // Retrieve the named ranges from the workbook (named ranges are workbook‑wide)
            Name name1 = workbook.Worksheets.Names["Range1"];
            Name name2 = workbook.Worksheets.Names["Range2"];

            if (name1 == null || name2 == null)
            {
                Console.WriteLine("One or both named ranges (Range1, Range2) are missing.");
                return;
            }

            // Convert the named ranges to Range objects
            Aspose.Cells.Range range1 = sheet.Cells.CreateRange(name1.RefersTo);
            Aspose.Cells.Range range2 = sheet.Cells.CreateRange(name2.RefersTo);

            Console.WriteLine($"Range1 address: {range1.RefersTo}");
            Console.WriteLine($"Range2 address: {range2.RefersTo}");

            // Compute the intersection
            Aspose.Cells.Range intersect = range1.Intersect(range2);

            if (intersect == null || intersect.RowCount == 0 || intersect.ColumnCount == 0)
            {
                Console.WriteLine("The two named ranges do not intersect.");
            }
            else
            {
                Console.WriteLine($"Intersection address: {intersect.RefersTo}");

                // Create a style with yellow fill
                Style yellowStyle = workbook.CreateStyle();
                yellowStyle.ForegroundColor = Color.Yellow;
                yellowStyle.Pattern = BackgroundType.Solid;

                // Apply the style to the intersected cells
                StyleFlag flag = new StyleFlag { All = true };
                intersect.ApplyStyle(yellowStyle, flag);

                Console.WriteLine("Intersection highlighted with yellow fill.");
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Result saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}