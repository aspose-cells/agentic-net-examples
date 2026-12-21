// Title: Measure and compare workbook load performance with default vs custom GlobalizationSettings in Aspose.Cells for .NET (C#)
// Common Searches: how to benchmark Aspose.Cells workbook loading time with custom GlobalizationSettings in C# | performance impact of applying GlobalizationSettings before loading an Excel file using Aspose.Cells .NET | compare default and custom localization settings load speed in Aspose.Cells | measure .xlsx load latency when overriding boolean and error strings with Aspose.Cells | C# code to time Excel workbook load using Aspose.Cells GlobalizationSettings
// Tags: Aspose.Cells workbook load performance | custom GlobalizationSettings latency measurement | C# Aspose.Cells localization benchmark | Excel file loading time Aspose.Cells .NET | override boolean error strings performance Aspose.Cells

using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

namespace GlobalizationSettingsPerformanceDemo
{
    // Custom globalization settings that override boolean and error string representations
    // The example creates a simple sample.xlsx workbook if needed, then loads it twice: first with the default GlobalizationSettings and second after assigning a custom GlobalizationSettings that changes boolean and error string representations. Stopwatch records the elapsed milliseconds for each load, prints the default and custom string values, and displays the load times and their ratio, allowing developers to assess the performance impact of custom globalization settings in Aspose.Cells for .NET.
    public class CustomGlobalizationSettings : GlobalizationSettings
    {
        public override string GetBooleanValueString(bool bv)
        {
            // Example: Russian words for true/false
            return bv ? "ИСТИНА" : "ЛОЖЬ";
        }

        public override string GetErrorValueString(string err)
        {
            // Translate a few common Excel error strings
            return err switch
            {
                "#NAME?" => "#ИМЯ?",
                "#DIV/0!" => "#ДЕЛ/0!",
                "#REF!" => "#ССЫЛКА!",
                "#VALUE!" => "#ЗНАЧ!",
                "#N/A" => "#Н/Д",
                "#NUM!" => "#ЧИСЛО!",
                "#NULL!" => "#ПУСТО!",
                _ => base.GetErrorValueString(err)
            };
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            const string sampleFile = "sample.xlsx";

            // Ensure a sample workbook exists; if not, create a simple one.
            if (!File.Exists(sampleFile))
            {
                try
                {
                    var wb = new Workbook();
                    var cells = wb.Worksheets[0].Cells;

                    // Populate with a few different data types
                    cells["A1"].PutValue("Boolean");
                    cells["B1"].PutValue(true);               // true
                    cells["A2"].PutValue("Number");
                    cells["B2"].PutValue(12345.678);
                    cells["A3"].PutValue("Error");
                    cells["B3"].PutValue("#DIV/0!");           // error string

                    wb.Save(sampleFile, SaveFormat.Xlsx);
                    Console.WriteLine($"Created sample workbook '{sampleFile}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
                    return;
                }
            }

            // Measure loading time without custom globalization settings
            long defaultLoadMs;
            try
            {
                if (!File.Exists(sampleFile))
                    throw new FileNotFoundException($"File '{sampleFile}' not found.");

                var swDefault = Stopwatch.StartNew();
                var wbDefault = new Workbook(sampleFile);
                swDefault.Stop();
                defaultLoadMs = swDefault.ElapsedMilliseconds;

                // Demonstrate default string conversion for the boolean cell
                string defaultBoolString = wbDefault.Worksheets[0].Cells["B1"].StringValue;
                Console.WriteLine($"Default boolean string representation: {defaultBoolString}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook with default settings: {ex.Message}");
                return;
            }

            // Measure loading time with custom globalization settings applied after loading
            long customLoadMs;
            try
            {
                if (!File.Exists(sampleFile))
                    throw new FileNotFoundException($"File '{sampleFile}' not found.");

                var swCustom = Stopwatch.StartNew();
                var wbCustom = new Workbook(sampleFile);
                swCustom.Stop();
                customLoadMs = swCustom.ElapsedMilliseconds;

                // Apply custom globalization settings
                wbCustom.Settings.GlobalizationSettings = new CustomGlobalizationSettings();

                // Demonstrate custom string conversion for the boolean cell
                string customBoolString = wbCustom.Worksheets[0].Cells["B1"].StringValue;
                Console.WriteLine($"Custom boolean string representation: {customBoolString}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook with custom globalization settings: {ex.Message}");
                return;
            }

            // Output the performance comparison
            Console.WriteLine();
            Console.WriteLine("Performance Comparison:");
            Console.WriteLine($"- Default load time : {defaultLoadMs} ms");
            Console.WriteLine($"- Custom GlobalizationSettings load time : {customLoadMs} ms");

            // Simple ratio analysis
            if (customLoadMs > 0)
            {
                double ratio = (double)defaultLoadMs / customLoadMs;
                Console.WriteLine($"- Ratio (Default / Custom) : {ratio:F2}");
            }

            Console.WriteLine("\nPress any key to exit...");
            Console.ReadKey();
        }
    }
}
