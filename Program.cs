using System;
using System.IO;
using System.Linq;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.XSSF.Streaming;
using NPOI.XSSF.UserModel;

namespace XlsToXlsxConverter
{
    class Program
    {
        static void Main(string[] args)
        {
            // Проверяем аргументы командной строки
            if (args.Length == 0)
            {
                Console.WriteLine("Использование: XlsToXlsxConverter.exe \"C:\\git\\xlsToxlsx\\471 от 12.01 Юлия.xls");
                return;
            }

            int successCount = 0;
            int errorCount = 0;

            foreach (string inputPath in args)
            {
                try
                {
                    ConvertSingleFile(inputPath);
                    successCount++;
                    Console.WriteLine($"Успешно сконвертировано: {inputPath}");
                }
                catch (Exception ex)
                {
                    errorCount++;
                    Console.WriteLine($"Ошибка конвертации {inputPath}: {ex.Message}");
                }
            }

            Console.WriteLine($"\nИтог: {successCount} успешно, {errorCount} с ошибками.");
        }

        static void ConvertSingleFile(string inputPath)
        {
            // Проверяем существование файла
            if (!File.Exists(inputPath))
                throw new FileNotFoundException($"Файл не найден: {inputPath}");

            // Проверяем расширение
            if (!inputPath.EndsWith(".xls", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("Файл должен иметь расширение .xls");

            string outputPath = Path.ChangeExtension(inputPath, ".xlsx");

            // Проверяем, существует ли целевой файл и спрашиваем перезапись
            if (File.Exists(outputPath))
            {
                Console.Write($"Файл {outputPath} уже существует. Перезаписать? (y/n): ");
                if (Console.ReadLine()?.ToLower() != "y")
                    throw new IOException("Конвертация отменена пользователем.");
            }

            // Читаем XLS файл как HSSFWorkbook (.xls - Excel 97-2003)
            //using (var fs = new FileStream(inputPath, FileMode.Open, FileAccess.Read))
            using (var fsIn = new FileStream(inputPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 64 * 1024, true))
            {
                HSSFWorkbook hssfWorkbook;
                try
                {
                    hssfWorkbook = new HSSFWorkbook(fsIn);
                }
                catch (Exception ex)
                {
                    throw new InvalidDataException($"Невозможно прочитать XLS файл (возможно поврежден или не XLS формат): {ex.Message}", ex);
                }

                // Создаем новый XSSFWorkbook (.xlsx - Excel 2007+)
                using (var xssfWorkbook = new SXSSFWorkbook(100))
                {
                    // Копируем все листы
                    for (int i = 0; i < hssfWorkbook.NumberOfSheets; i++)
                    {
                        //ISheet srcSheet = hssfWorkbook.GetSheetAt(i);
                        //XSSFSheet destSheet = (XSSFSheet)xssfWorkbook.CreateSheet(srcSheet.SheetName);
                        var src = hssfWorkbook.GetSheetAt(i);
                        var dest = xssfWorkbook.CreateSheet(src.SheetName);
                        CopySheet(src, dest, hssfWorkbook, xssfWorkbook);

                       // CopySheet(srcSheet, destSheet, hssfWorkbook, xssfWorkbook);
                    }

                    // Сохраняем XLSX файл
                    using (var fsOut = new FileStream(outputPath, FileMode.Create, FileAccess.Write,
     FileShare.None, bufferSize: 128 * 1024, useAsync: true))
                    {
                        xssfWorkbook.Write(fsOut);
                    }
                    xssfWorkbook.Dispose();
                }
            }

            Console.WriteLine($"  -> {outputPath}");
        }

        static void CopySheet(ISheet srcSheet, ISheet destSheet, IWorkbook srcWorkbook, IWorkbook destWorkbook)
        {
            // Копируем настройки листа
            destSheet.IsSelected = srcSheet.IsSelected;
            destSheet.DefaultColumnWidth = srcSheet.DefaultColumnWidth;
           // destSheet.DefaultRowHeightInPoints = srcSheet.DefaultRowHeightInPoints;

            // Копируем строки 
            for (int rowIdx = 0; rowIdx <= srcSheet.LastRowNum; rowIdx++)
            {
                IRow srcRow = srcSheet.GetRow(rowIdx);
                if (srcRow == null) continue;

                IRow destRow = destSheet.CreateRow(rowIdx);
                destRow.Height = srcRow.Height;

                // Копируем ячейки строки
                for (int cellIdx = 0; cellIdx < srcRow.LastCellNum; cellIdx++)
                {
                    ICell srcCell = srcRow.GetCell(cellIdx);
                    if (srcCell == null) continue;

                    ICell destCell = destRow.CreateCell(cellIdx);

                    // Копируем значение
                    CopyCellValue(srcCell, destCell);

                    static ICellStyle CopyCellStyle(ICellStyle srcStyle, IWorkbook srcWorkbook, IWorkbook destWorkbook)
                    {
                        ICellStyle destStyle = destWorkbook.CreateCellStyle();

                        destStyle.Alignment = srcStyle.Alignment;
                        destStyle.VerticalAlignment = srcStyle.VerticalAlignment;
                        destStyle.WrapText = srcStyle.WrapText;
                        destStyle.Rotation = srcStyle.Rotation;
                        destStyle.Indention = srcStyle.Indention;
                        destStyle.BorderTop = srcStyle.BorderTop;
                        destStyle.BorderBottom = srcStyle.BorderBottom;
                        destStyle.BorderLeft = srcStyle.BorderLeft;
                        destStyle.BorderRight = srcStyle.BorderRight;
                        destStyle.TopBorderColor = srcStyle.TopBorderColor;
                        destStyle.BottomBorderColor = srcStyle.BottomBorderColor;
                        destStyle.LeftBorderColor = srcStyle.LeftBorderColor;
                        destStyle.RightBorderColor = srcStyle.RightBorderColor;

                        // Заливка
                        destStyle.FillForegroundColor = srcStyle.FillForegroundColor;
                        destStyle.FillBackgroundColor = srcStyle.FillBackgroundColor;
                        destStyle.FillPattern = srcStyle.FillPattern;

                        destStyle.DataFormat = srcStyle.DataFormat;

                        destStyle.IsHidden = srcStyle.IsHidden;
                        destStyle.IsLocked = srcStyle.IsLocked;

                        // Шрифт
                        if (srcStyle.FontIndex >= 0)
                        {
                            IFont srcFont = srcWorkbook.GetFontAt(srcStyle.FontIndex);
                            IFont destFont = destWorkbook.CreateFont();

                            destFont.FontHeightInPoints = srcFont.FontHeightInPoints;
                            destFont.FontName = srcFont.FontName;
                            destFont.IsBold = srcFont.IsBold;
                            destFont.IsItalic = srcFont.IsItalic;
                            destFont.IsStrikeout = srcFont.IsStrikeout;
                            destFont.Color = srcFont.Color;
                            destFont.TypeOffset = srcFont.TypeOffset;
                            destFont.Underline = srcFont.Underline;
                            destFont.Charset = srcFont.Charset;

                            destStyle.SetFont(destFont);
                        }

                        return destStyle;
                    }
                    // Копируем ширину колонок
                    for (int col = 0; col < srcSheet.PhysicalNumberOfRows; col++)
                    {
                        destSheet.SetColumnWidth(col, srcSheet.GetColumnWidth(col));
                    }
                    // Авторазмер колонок
                    //destSheet.AutoSizeColumn(0);
                }
            }

            // Копируем объединенные ячейки
            foreach (var mergedRegion in srcSheet.MergedRegions)
            {
                destSheet.AddMergedRegion(mergedRegion);
            }
            Console.WriteLine($"  Лист '{destSheet.SheetName}' скопирован ({srcSheet.PhysicalNumberOfRows} строк)");
        }

        // Копирует значение ячейки (включая формулы)
        static void CopyCellValue(ICell srcCell, ICell destCell)
        {
            switch (srcCell.CellType)
            {
                case CellType.String:
                    destCell.SetCellValue(srcCell.StringCellValue ?? string.Empty);
                    break;
                case CellType.Numeric:
                    if (DateUtil.IsCellDateFormatted(srcCell))
                    {
                        DateTime? dateValue = srcCell.DateCellValue;
                        if (dateValue.HasValue)
                        {
                            destCell.SetCellValue(dateValue.Value);
                        }
                    }
                    else
                    {
                        destCell.SetCellValue(srcCell.NumericCellValue);
                    }
                    break;
                case CellType.Boolean:
                    destCell.SetCellValue(srcCell.BooleanCellValue);
                    break;
                case CellType.Formula:
                    destCell.SetCellFormula(srcCell.CellFormula);
                    break;
                case CellType.Blank:
                case CellType.Error:
                    break;
                default:
                    destCell.SetCellValue(srcCell.ToString() ?? string.Empty);
                    break;
            }
        }
    }
}
