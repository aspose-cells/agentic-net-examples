using System;
using System.IO;
using System.Xml;
using Aspose.Cells;

namespace FreezePaneFromXml
{
    class Program
    {
        // Expected XML format:
        // <FreezeConfig>
        //   <FreezeRow>2</FreezeRow>          <!-- Number of rows to freeze -->
        //   <FreezeColumn>3</FreezeColumn>    <!-- Number of columns to freeze -->
        // </FreezeConfig>
        static void Main(string[] args)
        {
            string configPath = "freezeConfig.xml";
            string inputWorkbookPath = "input.xlsx";
            string outputWorkbookPath = "output.xlsx";

            try
            {
                // -------------------------------------------------
                // 1. Load or create the workbook to be processed.
                // -------------------------------------------------
                Workbook workbook;
                if (File.Exists(inputWorkbookPath))
                {
                    workbook = new Workbook(inputWorkbookPath);
                    Console.WriteLine($"Loaded workbook from '{inputWorkbookPath}'.");
                }
                else
                {
                    // Create a simple workbook with sample data.
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "Sheet1";

                    for (int r = 0; r < 10; r++)
                    {
                        for (int c = 0; c < 10; c++)
                        {
                            ws.Cells[r, c].PutValue($"R{r + 1}C{c + 1}");
                        }
                    }

                    Console.WriteLine($"Created a new workbook because '{inputWorkbookPath}' was not found.");
                }

                // -------------------------------------------------
                // 2. Read freeze settings from the XML configuration.
                // -------------------------------------------------
                if (!File.Exists(configPath))
                {
                    Console.WriteLine($"Configuration file '{configPath}' not found.");
                    return;
                }

                int freezeRows = 0;
                int freezeColumns = 0;

                try
                {
                    XmlDocument xmlDoc = new XmlDocument();
                    xmlDoc.Load(configPath);

                    XmlNode rowNode = xmlDoc.SelectSingleNode("/FreezeConfig/FreezeRow");
                    XmlNode colNode = xmlDoc.SelectSingleNode("/FreezeConfig/FreezeColumn");

                    if (rowNode == null || colNode == null)
                    {
                        Console.WriteLine("Invalid configuration format. Expected <FreezeRow> and <FreezeColumn> elements.");
                        return;
                    }

                    if (!int.TryParse(rowNode.InnerText.Trim(), out freezeRows) || freezeRows < 0)
                    {
                        Console.WriteLine("Invalid FreezeRow value. It must be a non‑negative integer.");
                        return;
                    }

                    if (!int.TryParse(colNode.InnerText.Trim(), out freezeColumns) || freezeColumns < 0)
                    {
                        Console.WriteLine("Invalid FreezeColumn value. It must be a non‑negative integer.");
                        return;
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Error reading XML configuration:");
                    Console.WriteLine(ex.Message);
                    return;
                }

                Console.WriteLine($"Freeze settings read from XML: Rows={freezeRows}, Columns={freezeColumns}");

                // -------------------------------------------------
                // 3. Apply freeze panes to the first worksheet.
                // -------------------------------------------------
                Worksheet targetSheet = workbook.Worksheets[0];

                // Freeze the specified number of rows and columns.
                // The overload (totalRows, totalColumns, row, column) freezes rows above 'row' and columns left of 'column'.
                targetSheet.FreezePanes(freezeRows, freezeColumns, freezeRows, freezeColumns);
                Console.WriteLine($"Applied FreezePanes to worksheet '{targetSheet.Name}'.");

                // -------------------------------------------------
                // 4. Save the modified workbook.
                // -------------------------------------------------
                workbook.Save(outputWorkbookPath);
                Console.WriteLine($"Workbook saved with freeze panes applied to '{outputWorkbookPath}'.");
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