using System;
using System.IO;
using System.Reflection;
using Aspose.Cells;

namespace PowerQueryNamedRangeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DataSheet";

                // 2. Populate sample data in the worksheet.
                Cells cells = worksheet.Cells;
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Price");
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(1.20);
                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(0.80);
                cells["A4"].PutValue("Cherry");
                cells["B4"].PutValue(2.50);

                // 3. Define a named range that covers the data (A1:B4).
                int nameIndex = workbook.Worksheets.Names.Add("MyRange");
                Name namedRange = workbook.Worksheets.Names[nameIndex];
                // RefersTo must be a formula string starting with '='.
                namedRange.RefersTo = "=DataSheet!$A$1:$B$4";

                Console.WriteLine("Named range 'MyRange' created referring to DataSheet!$A$1:$B$4.");

                // 4. Build the Power Query M code that uses the named range as its source.
                // Excel.CurrentWorkbook() returns a table of all named ranges; we select the one named "MyRange".
                string powerQueryMCode = "let Source = Excel.CurrentWorkbook(){[Name=\"MyRange\"]}[Content] in Source";

                // 5. Add the Power Query to the workbook's DataMashup using reflection
                // (AddPowerQuery and RefreshPowerQuery may not be available in older versions).
                try
                {
                    object dataMashup = workbook.DataMashup;
                    Type dmType = dataMashup.GetType();

                    MethodInfo addMethod = dmType.GetMethod("AddPowerQuery", new[] { typeof(string), typeof(string) });
                    MethodInfo refreshMethod = dmType.GetMethod("RefreshPowerQuery", new[] { typeof(string) });

                    if (addMethod != null && refreshMethod != null)
                    {
                        addMethod.Invoke(dataMashup, new object[] { "MyQuery", powerQueryMCode });
                        Console.WriteLine("Power Query 'MyQuery' added with M code referencing the named range.");

                        refreshMethod.Invoke(dataMashup, new object[] { "MyQuery" });
                        Console.WriteLine("Power Query 'MyQuery' refreshed. Result worksheet should be added.");
                    }
                    else
                    {
                        Console.WriteLine("Power Query APIs are not available in the current Aspose.Cells version.");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine("An error occurred while handling Power Query operations:");
                    Console.WriteLine(ex.Message);
                }

                // 6. Save the workbook to verify the operation.
                string outputPath = "PowerQueryNamedRange.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}