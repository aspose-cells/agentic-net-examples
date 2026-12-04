// Title: Set a solid blue page background for an ODS worksheet with Aspose.Cells for .NET and save the file
// Common Searches: C# Aspose.Cells how to set a solid blue page background in an ODS file | example of using OdsPageBackground to apply color to ODS worksheet in .NET | save workbook as ODS with custom page background using Aspose.Cells | Aspose.Cells ODSPageBackground Type property set to Color in C# | apply solid color background to ODS page setup with Aspose.Cells API | create ODS file with blue page background programmatically in C#
// Tags: Aspose.Cells OdsPageBackground solid color | C# set ODS worksheet page background color | save workbook as ODS with custom background | PageSetup ODSPageBackground Type Color | Aspose.Cells ODS file generation with background | apply blue background to ODS page using Aspose.Cells | Aspose.Cells .NET ODS page background example

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Ods;

namespace OdsPageBackgroundDemo
{
    // The example creates a new Workbook, adds sample data, accesses the first worksheet's PageSetup, configures the OdsPageBackground to a solid blue color, and saves the workbook as an ODS file that retains the custom page background.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (in memory)
                Workbook workbook = new Workbook();

                // Get the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Optionally put some data so the ODS file is not empty
                sheet.Cells["A1"].PutValue("Sample Data");
                sheet.Cells["B2"].PutValue(123);

                // Access the PageSetup of the worksheet
                PageSetup pageSetup = sheet.PageSetup;

                // Access the ODS page background object
                OdsPageBackground odsBackground = pageSetup.ODSPageBackground;

                // Set the background type to solid color
                odsBackground.Type = OdsPageBackgroundType.Color;

                // Apply a solid blue color
                odsBackground.Color = Color.Blue;

                // Save the workbook as an ODS file
                string outputPath = "OdsPageBackgroundBlue.ods";
                workbook.Save(outputPath, SaveFormat.Ods);

                Console.WriteLine($"ODS file saved successfully with a solid blue background: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the ODS file:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
