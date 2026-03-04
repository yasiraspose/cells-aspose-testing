using System;
using Aspose.Cells;

namespace AsposeCellsExamples
{
    public class ConvertXlsxToXpsDemo
    {
        public static void Main()
        {
            // Path to the source XLSX file
            string sourcePath = "input.xlsx";
            // Desired path for the output XPS file
            string destPath = "output.xps";

            // Load the workbook
            Workbook workbook = new Workbook(sourcePath);

            // Save the workbook as XPS
            workbook.Save(destPath, SaveFormat.Xps);

            Console.WriteLine("Conversion from XLSX to XPS completed successfully.");
        }
    }
}