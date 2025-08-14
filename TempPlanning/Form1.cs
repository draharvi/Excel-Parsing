using Microsoft.Office.Interop.Excel;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection.Emit;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Web;
using System.Windows.Forms;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using Action = System.Action;
using Excel = Microsoft.Office.Interop.Excel;

namespace TempPlanning
{
    public partial class Form1 : Form
    {
        string FolderPath = @"Y:\Дирекция по НИР и ОКР\Проекты ТЕМП\Планирование\1. Оперативные планы проектов";
        string SheetName2 = "План ОАКБ \"ТЕМП\"";
        string SheetName = "Оперативный план-отчет";
        string File1 = @"Y:\Дирекция по НИР и ОКР\Проекты ТЕМП\Планирование\3. Оперативные планы ОАКБ Темп\Оперативный план ОАКБ «Темп»_(гггг_мм_дд).xlsx";
        string[] FileNames;
        string[] FileNames2;
        string[] files2;
        string[] files1;
        bool isData2 = true;
        Color standardWhite = Color.White;
        bool Flag = false;
        bool NameCh;
        bool FlagPunkt = false;
        string FileSavePerfom = @"Y:\Дирекция по НИР и ОКР\Проекты ТЕМП\Планирование\4. Отчёт ОАКБ Темп\Оперативный план ОАКБ «Темп»_(гггг_мм_дд).xlsx";
        string FilePathPerfom = @"Y:\Дирекция по НИР и ОКР\Проекты ТЕМП\Планирование\2. Оперативные отчёты исполнителей";
        string FamilyPerfom;
        int RowCountProgress, StartPositionProgress;
        public Form1()
        {
            InitializeComponent();
        }
        private void btnCreateFile_Click(object sender, EventArgs e)
        {
            backgroundWorker1.RunWorkerAsync();
            btnCreateFile.Enabled = false;
        }
        private void backgroundWorker1_DoWork(object sender, DoWorkEventArgs e)
        {
            Create_Excel_File();
        }

        private void backgroundWorker1_ProgressChanged(object sender, ProgressChangedEventArgs e)
        {
            progressBar1.Value = e.ProgressPercentage;
            label4.Text = progressBar1.Value.ToString() + "%";
            if(progressBar1.Value == 100)
            {
                label2.Text = "Файлы считаны, идет подготовка документа...";
            }
        }

        private void backgroundWorker1_RunWorkerCompleted(object sender, RunWorkerCompletedEventArgs e)
        {
            progressBar1.Value = 0;
            label2.Text = "Файл создан...";
            btnCreateFile.Enabled = true;
        }
        private void Create_Excel_File()
        {
            if (Directory.Exists(FolderPath))
            {
                files2 = Directory.GetFiles(FolderPath);
                FileNames = new string[files2.Length];
                int i = 0;
                foreach (string file in files2)
                {
                    string FileName = Path.GetFileName(file);
                    UpdateTextBox(FileName, tBoxFileNames);
                    FileNames[i] = FileName;
                    i++;
                }
            }
            else
            {
                MessageBox.Show("Указанная папка не существует", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            Excel.Application excelapp = new Excel.Application();
            Excel.Workbook workbook = excelapp.Workbooks.Open(File1);
            Excel.Worksheet worksheet = workbook.Sheets[SheetName2];
            int row = 7, col = 1; // начальная позиция записи в файл ПЛАН ТЕМП
            
            //Считывание с файлов и запись в один EXCEL файл
            for (int j = 0; j < files2.Length; j++)
            {
                string Numaration = files2[j];
                string[] num = Numaration.Split('_');
                int Count_j = Convert.ToInt32(num[0].Substring(num[0].Length - 1, 1));
                UpdateLabel($"Считывается {j + 1} файл", label2);
                backgroundWorker1.ReportProgress ((int)(((j + 1) * 100)/ files2.Length));
                //int count = 0, count2 = 1;
                Flag = false;
                FlagPunkt = false;
                Excel.Application excelApp = new Excel.Application();
                Excel.Workbook SorseWorkbook = excelApp.Workbooks.Open(files2[j]);
                Excel.Worksheet SourseWorksheet = SorseWorkbook.Sheets[SheetName];
                try
                {
                    {
                        Excel.Range range = worksheet.get_Range($"B{row}");
                        range.Merge();
                        range.Font.Size = 16;
                        range.Font.Bold = true;
                        range.Interior.Color = System.Drawing.Color.LightGray.ToArgb();
                        worksheet.Cells[row++, col+1] = FileNames[j];
                    }
                    Excel.Range usedRange = SourseWorksheet.UsedRange;
                    int rowCount = usedRange.Rows.Count;
                    int colCount = usedRange.Columns.Count;
                    //Чтение файла
                    for (int i = 3; i < rowCount + 4; i++) // добавил +4 потому что очень странно подсчитыавала количество строк
                    {
                        NameCh = false;
                        Excel.Range cell = SourseWorksheet.Cells[i, 3];
                        Color cellColor = ColorTranslator.FromOle((int)cell.Interior.Color);
                        bool isDifferent = cellColor.Equals(standardWhite);
                        string pattern3 = @"Наименование$";
                        string NameCheck = SourseWorksheet.Cells[i, 2].Text;
                        if(Regex.Match(NameCheck, pattern3).Success)
                        {
                            NameCh = true;
                        }
                        else
                        {
                            NameCh = false; 
                        }
                        if (isDifferent == false && NameCh == false)
                        {
                            Excel.Range range = worksheet.get_Range($"B{row}");
                            range.Font.Bold = true;
                            worksheet.Cells[row, col++] = SourseWorksheet.Cells[i, 1].Text;
                            worksheet.Cells[row, col++] = SourseWorksheet.Cells[i, 2].Text;
                            row++; col = 1;
                            FlagPunkt = true;
                        } 
                        else
                        {
                            string pattern = @"^\d{1,2}\.\d{2}\.\d{4}";
                            string pattern2 = @"100";
                            string Family = SourseWorksheet.Cells[i, 5].Text;
                            string data = SourseWorksheet.Cells[i, 4].Text;
                            string gotov = SourseWorksheet.Cells[i, 6].Text;
                            if (data != null && data != "" && Family != null && Family != "")
                            {
                                int m = 0;
                                string[] part = data.Split(' ', '\n');
                                if (part[m] == "")
                                {
                                    while (part[m] == "")
                                    {
                                        m++;
                                    }
                                }
                                if (Regex.Match(part[m], pattern).Success)
                                {
                                    if (part[part.Length - 1] == "г." || part[part.Length - 1] == "г")
                                    {
                                        data = part[part.Length - 2];
                                        isData2 = true;
                                    }
                                    else
                                    {
                                        data = part[part.Length - 1];
                                        isData2 = true;
                                    }
                                    if(Regex.Match(gotov, pattern2).Success)
                                    {
                                        isData2 = false;
                                    }
                                    else
                                    {
                                        isData2 = true;
                                    }
                                }
                                else
                                {
                                    isData2 = false;
                                }
                                if (isData2 == true)
                                {
                                    //string number2;
                                    //if ((Regex.Match(Family, "Грязнов").Success) || (Regex.Match(Family, "Абрамов").Success) || (Regex.Match(Family, "Добрянский").Success) || (Regex.Match(Family, "Денисенко").Success) || (Regex.Match(Family, "Полищук").Success) || (Regex.Match(Family, "Шипицын").Success) || (Regex.Match(Family, "Некрасов").Success) || (Regex.Match(Family, "Михайлов").Success) || (Regex.Match(Family, "Михайлова").Success) || (Regex.Match(Family, "Сучков").Success) || (Regex.Match(Family, "Рамзаев").Success) || (Regex.Match(Family, "Сафонов").Success) || (Regex.IsMatch(Family, "Афонина")))
                                    //{
                                        string Numerations = SourseWorksheet.Cells[i, 1].Text;
                                        Numerations = Numerations.Replace(',', '.');
                                        worksheet.Cells[row, col++] = Numerations;
                                        worksheet.Cells[row, col++] = SourseWorksheet.Cells[i, 2].Text;
                                        worksheet.Cells[row, col++] = SourseWorksheet.Cells[i, 3].Text;
                                        worksheet.Cells[row, col++] = data; 
                                        worksheet.Cells[row, col++] = SourseWorksheet.Cells[i, 5].Text;
                                        worksheet.Cells[row, col++] = SourseWorksheet.Cells[i, 6].Text;
                                        worksheet.Cells[row, col++] = SourseWorksheet.Cells[i, 7].Text;
                                        //worksheet.Cells[row, col++] = SourseWorksheet.Cells[i, 9].Text;
                                        //worksheet.Cells[row, col++] = SourseWorksheet.Cells[i, 10].Text;
                                        //worksheet.Cells[row, col++] = SourseWorksheet.Cells[i, 11].Text;
                                        row++; col = 1;
                                    //}
                                }
                            }
                        }
                        isData2 = false;                      
                    }                   
                }
                catch
                {                   
                    {
                        SorseWorkbook.Close(false); // Закрываем рабочую книгу, без сохранения изменений
                        excelApp.Quit();
                        // Освобождение COM-объектов
                        ReleaseCOMObject(SourseWorksheet);
                        ReleaseCOMObject(SorseWorkbook);
                        ReleaseCOMObject(excelApp);
                        Flag = true;
                    }
                    MessageBox.Show("Ошибка при считывании файла\nПрограмма завершена\n", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                {
                    if (Flag == false)
                    {
                        SorseWorkbook.Close(false); // Закрываем рабочую книгу, без сохранения изменений
                        excelApp.Quit();
                        // Освобождение COM-объектов
                        ReleaseCOMObject(SourseWorksheet);
                        ReleaseCOMObject(SorseWorkbook);
                        ReleaseCOMObject(excelApp);
                    }
                }
            }
            UpdateTextBox("Идет заполнение сетки...", tBoxFileNames);
            ApplyBordersToAllCells2(worksheet);
            UpdateTextBox("Документ подготавливайтся...", tBoxFileNames);
            //Запись шаблона руководителей 
            row += 1;
            Excel.Range range1 = worksheet.get_Range($"A{row}", $"B{row}");
            range1.Merge();
            worksheet.Cells[row, 1] = "Ответственный за выполнение плана\r\nНачальник ОАКБ \"Темп\"\r\n____________ К.С. Гадяцкий\r\n\"____\" ____________ 2025 г.";
            range1 = worksheet.get_Range($"E{row}", $"G{row}");
            range1.Merge();
            worksheet.Cells[row, 5] = "Ответственный за выполнение плана\r\nНачальник ОАКБ \"Темп\"\r\n____________ К.С. Гадяцкий\r\n\"____\" ____________ 2025 г.";
            worksheet.Rows[row].RowHeight = 90;
            
            //row += 2;
            //range1 = worksheet.get_Range($"A{row}", $"B{row}");
            //range1.Merge();
            //worksheet.Cells[row, 1] = "СОГЛАСОВАНО\r\nИ.О. главного конструктора САУ\r\n_______________ А.В. Шипицын\r\n\"_____\" ____________ 2024 г.";
            //range1 = worksheet.get_Range($"E{row}", $"G{row}");
            //range1.Merge();
            //worksheet.Cells[row, 5] = "СОГЛАСОВАНО\r\nИ.О. главного конструктора САУ\r\n_______________ А.В. Шипицын\r\n\"_____\" ____________ 2024 г.";
            //worksheet.Rows[row].RowHeight = 90;
            
            //row += 2;
            //range1 = worksheet.get_Range($"A{row}", $"B{row}");
            //range1.Merge();
            //range1.Font.Bold = true;
            //worksheet.Cells[row, 1] = "ПЛАН";
            //range1 = worksheet.get_Range($"G{row}");
            //range1.Font.Bold = true;
            //worksheet.Cells[row, 7] = "ОТЧЕТ";
            
            //row += 2;
            //range1 = worksheet.get_Range($"A{row}", $"G{row}");
            //range1.Merge();
            //range1.Font.Bold = true;          
            //worksheet.Cells[row, 1] = "Лист согласования плана-отчёта ОАКБ \"Темп\"\r\n________________ 20____ г.";
            //worksheet.Rows[row].RowHeight = 36;
            
            //row += 2;
            //range1 = worksheet.get_Range($"A{row}", $"B{row}");
            //range1.Merge();
            //worksheet.Cells[row, 1] = "Зам. генерального конструктора";
            //worksheet.Cells[row, 3] = "И.В. Осипов";
            //range1 = worksheet.get_Range($"E{row}", $"F{row}");
            //range1.Merge();
            //worksheet.Cells[row, 5] = "Зам. генерального конструктора";
            //worksheet.Cells[row, 7] = "И.В. Осипов";
            
            //row += 2;
            //range1 = worksheet.get_Range($"A{row}", $"B{row}");
            //range1.Merge();
            //worksheet.Cells[row, 1] = "Зам. генерального конструктора";
            //worksheet.Cells[row, 3] = "А.И. Щипанов";
            //range1 = worksheet.get_Range($"E{row}", $"F{row}");
            //range1.Merge();
            //worksheet.Cells[row, 5] = "Зам. генерального конструктора";
            //worksheet.Cells[row, 7] = "А.И. Щипанов";
            
            //row += 2;
            //range1 = worksheet.get_Range($"A{row}", $"B{row}");
            //range1.Merge();
            //worksheet.Cells[row, 1] = "Главный конструктор";
            //worksheet.Cells[row, 3] = "П.В. Волков";
            //range1 = worksheet.get_Range($"E{row}", $"F{row}");
            //range1.Merge();
            //worksheet.Cells[row, 5] = "Главный конструктор";
            //worksheet.Cells[row, 7] = "П.В. Волков";
            
            //row += 2;
            //range1 = worksheet.get_Range($"A{row}", $"B{row}");
            //range1.Merge();
            //worksheet.Cells[row, 1] = "Главный конструктор";
            //worksheet.Cells[row, 3] = "В.А. Васневский";
            //range1 = worksheet.get_Range($"E{row}", $"F{row}");
            //range1.Merge();
            //worksheet.Cells[row, 5] = "Главный конструктор";
            //worksheet.Cells[row, 7] = "В.А. Васневский";
            
            //row += 2;
            //range1 = worksheet.get_Range($"A{row}", $"B{row}");
            //range1.Merge();
            //worksheet.Cells[row, 1] = "Начальник ОКБ";
            //worksheet.Cells[row, 3] = "М.В. Жук";
            //range1 = worksheet.get_Range($"E{row}", $"F{row}");
            //range1.Merge();
            //worksheet.Cells[row, 5] = "Начальник ОКБ";
            //worksheet.Cells[row, 7] = "М.В. Жук";
           
            //row += 2;
            //range1 = worksheet.get_Range($"A{row}", $"B{row}");
            //range1.Merge();
            //worksheet.Cells[row, 1] = "Начальник УЭССЛИ";
            //worksheet.Cells[row, 3] = "С.А. Якушин";
            //range1 = worksheet.get_Range($"E{row}", $"F{row}");
            //range1.Merge();
            //worksheet.Cells[row, 5] = "Начальник УЭССЛИ";
            //worksheet.Cells[row, 7] = "С.А. Якушин";
            
            try
            {
                {
                    excelapp.DisplayAlerts = false;
                    excelapp.AlertBeforeOverwriting = false;
                    Excel.Range usedRange = worksheet.UsedRange;
                    usedRange.WrapText = true;
                    worksheet.Columns[1].ColumnWidth = 12;
                    worksheet.Columns[2].ColumnWidth = 60;
                    worksheet.Columns[3].ColumnWidth = 11;
                    worksheet.Columns[4].ColumnWidth = 12;
                    worksheet.Columns[5].ColumnWidth = 16;
                    worksheet.Columns[6].ColumnWidth = 10;
                    worksheet.Columns[7].ColumnWidth = 20;
                    worksheet.Columns[8].ColumnWidth = 0;
                    worksheet.Columns[9].ColumnWidth = 0;
                    worksheet.Columns[10].ColumnWidth = 0;
                    worksheet.Columns[11].ColumnWidth = 0;
                    workbook.SaveAs(File1);
                    excelapp.Quit();
                    ReleaseCOMObject(worksheet);
                    ReleaseCOMObject(workbook);
                    ReleaseCOMObject(excelapp);
                }

            }
            catch
            {
                {
                    excelapp.Quit();
                    ReleaseCOMObject(worksheet);
                    ReleaseCOMObject(workbook);
                    ReleaseCOMObject(excelapp);
                }
            }
            UpdateTextBox("Файл готов!", tBoxFileNames);
            UpdateLabel($"", label2);
            UpdateLabel($"", label4);
        }
        private void ReleaseCOMObject(object obj)
        {
            try
            {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(obj);
                obj = null;
            }
            catch (Exception ex)
            {
                obj = null;
                Console.WriteLine("Exception Occurred while releasing object " + ex.ToString());
            }
            finally
            {
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }
        private void ApplyBordersToAllCells2(Excel.Worksheet worksheet)
        {
            Excel.Range usedRange = worksheet.UsedRange;
            int rowCount = usedRange.Rows.Count;
            int colCount = usedRange.Columns.Count;
            StartPositionProgress = ((rowCount - 4) + 11);
            RowCountProgress = rowCount + 1;
            for (int i = 5; i < rowCount + 1; i++)
            {
                backgroundWorker1.ReportProgress((int)(((i - 4) * 100) / ((rowCount - 4))));          
                for (int j = 1; j < colCount + 1; j++)
                {
                    Excel.Range cell = worksheet.Cells[i, j];
                    cell.Borders[Excel.XlBordersIndex.xlEdgeBottom].LineStyle = Excel.XlLineStyle.xlContinuous;
                    cell.Borders[Excel.XlBordersIndex.xlEdgeLeft].LineStyle = Excel.XlLineStyle.xlContinuous;
                    cell.Borders[Excel.XlBordersIndex.xlEdgeRight].LineStyle = Excel.XlLineStyle.xlContinuous;
                    cell.Borders[Excel.XlBordersIndex.xlEdgeTop].LineStyle = Excel.XlLineStyle.xlContinuous;
                    if(j == 1 || j == 2 || j == 8 || j == 9)
                    {
                        cell.HorizontalAlignment = Excel.XlHAlign.xlHAlignLeft;
                        cell.VerticalAlignment = Excel.XlHAlign.xlHAlignCenter;
                    }
                    else
                    {
                        cell.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;
                        cell.VerticalAlignment = Excel.XlHAlign.xlHAlignCenter;
                    }                   
                }
            }
        }
        private void button1_Click(object sender, EventArgs e)
        {
            label2.Text = "";
            label4.Text = "";
            label3.Text = "";
            progressBar1.Value = 0;
            btnCreateFile.Enabled = false;
            tBoxFileNames.Text = "";
            bool FlagClouse = false;
            if (Directory.Exists(FolderPath))
            {
                files1 = Directory.GetFiles(FilePathPerfom);
                FileNames2 = new string[files1.Length];
                int i = 0;
                foreach (string file in files1)
                {
                    string FileName = Path.GetFileName(file);
                    tBoxFileNames.Text += FileName + Environment.NewLine;
                    FileNames2[i] = FileName;
                    i++;
                }
            }
            else
            {
                MessageBox.Show("Указанная папка не существует", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }           
            Excel.Application excelapp = new Excel.Application();
            Excel.Workbook workbook = excelapp.Workbooks.Open(FileSavePerfom);
            Excel.Worksheet worksheet = workbook.Sheets[SheetName2];
            int row = 7, col = 1; // начальная позиция записи в файл сводного отчета
            Excel.Application excelApp = new Excel.Application();
            Excel.Workbook SorseWorkbook = excelApp.Workbooks.Open(File1);
            Excel.Worksheet SourseWorksheet = SorseWorkbook.Sheets[SheetName2];
            try
            {
                Excel.Range usedRange = SourseWorksheet.UsedRange;
                int rowCount = usedRange.Rows.Count;
                int colCount = usedRange.Columns.Count;
                progressBar1.Minimum = 0;
                progressBar1.Maximum = 100;
                progressBar1.Step = (rowCount - 7) / 100;
                for (int i = 7; i < rowCount; i++)
                {
                    progressBar1.PerformStep();
                    label4.Text = progressBar1.Value.ToString() + "%";
                    string ExcelFamily = SourseWorksheet.Cells[i, 5].Text;
                    Excel.Range cell = SourseWorksheet.Cells[i, 2];
                    Color cellColor = ColorTranslator.FromOle((int)cell.Interior.Color);
                    bool isDifferent = cellColor.Equals(standardWhite);
                    if (isDifferent == false)
                    {
                        Excel.Range range = worksheet.get_Range($"B{row}");
                        range.Merge();
                        range.Font.Size = 16;
                        range.Font.Bold = true;
                        range.Interior.Color = System.Drawing.Color.LightGray.ToArgb();
                        worksheet.Cells[row++, col + 1] = SourseWorksheet.Cells[i, 2].Text;
                    }
                    else
                    {
                        for(int j = 0; j < files1.Length; j++)
                        {
                            FamilyPerfom = files1[j];
                            string[] part = FamilyPerfom.Split('_');
                            string FinishFamily = part[1];
                            if ((Regex.Match(ExcelFamily, FinishFamily).Success))
                            {
                                worksheet.Cells[row, col++] = SourseWorksheet.Cells[i, 1].Text;
                                worksheet.Cells[row, col++] = SourseWorksheet.Cells[i, 2].Text;
                                worksheet.Cells[row, col++] = SourseWorksheet.Cells[i, 3].Text;
                                worksheet.Cells[row, col++] = SourseWorksheet.Cells[i, 4].Text;
                                worksheet.Cells[row, col++] = SourseWorksheet.Cells[i, 5].Text;
                                worksheet.Cells[row, col++] = SourseWorksheet.Cells[i, 6].Text;
                                worksheet.Cells[row, col++] = SourseWorksheet.Cells[i, 7].Text;
                                worksheet.Cells[row, col++] = SourseWorksheet.Cells[i, 8].Text;
                                worksheet.Cells[row, col++] = SourseWorksheet.Cells[i, 9].Text;
                                worksheet.Cells[row, col++] = SourseWorksheet.Cells[i, 10].Text;
                                row++; col = 1;
                                break;
                            }
                        }                       
                    }
                }
            }
            catch
            {
                {
                    //Закрыть Excel файл с которого я считывал
                    SorseWorkbook.Close(false); // Закрываем рабочую книгу, без сохранения изменений
                    excelApp.Quit();
                    ReleaseCOMObject(SourseWorksheet);
                    ReleaseCOMObject(SorseWorkbook);
                    ReleaseCOMObject(excelApp);
                    FlagClouse = true;
                }
            }
            if (FlagClouse == false)
            {
                SorseWorkbook.Close(false); // Закрываем рабочую книгу, без сохранения изменений
                excelApp.Quit();
                ReleaseCOMObject(SourseWorksheet);
                ReleaseCOMObject(SorseWorkbook);
                ReleaseCOMObject(excelApp);
            }
            tBoxFileNames.Text += "Идет заполнение сетки.." + Environment.NewLine;
            ApplyBordersToAllCells2(worksheet);
            tBoxFileNames.Text += "Идет запись шаблона руководителей.." + Environment.NewLine;
            //Запись шаблона руководителей 
            row += 1;
            Excel.Range range1 = worksheet.get_Range($"A{row}", $"B{row}");
            range1.Merge();
            worksheet.Cells[row, 1] = "Ответственный за выполнение плана\r\nНачальник ОАКБ \"Темп\"\r\n____________ К.С. Гадяцкий\r\n\"____\" ____________ 2024 г.";
            range1 = worksheet.get_Range($"E{row}", $"G{row}");
            range1.Merge();
            worksheet.Cells[row, 5] = "Ответственный за выполнение плана\r\nНачальник ОАКБ \"Темп\"\r\n____________ К.С. Гадяцкий\r\n\"____\" ____________ 2024 г.";
            worksheet.Rows[row].RowHeight = 90;

            row += 2;
            range1 = worksheet.get_Range($"A{row}", $"B{row}");
            range1.Merge();
            worksheet.Cells[row, 1] = "СОГЛАСОВАНО\r\nИ.О. главного конструктора САУ\r\n_______________ А.В. Шипицын\r\n\"_____\" ____________ 2024 г.";
            range1 = worksheet.get_Range($"E{row}", $"G{row}");
            range1.Merge();
            worksheet.Cells[row, 5] = "СОГЛАСОВАНО\r\nИ.О. главного конструктора САУ\r\n_______________ А.В. Шипицын\r\n\"_____\" ____________ 2024 г.";
            worksheet.Rows[row].RowHeight = 90;

            row += 2;
            range1 = worksheet.get_Range($"A{row}", $"B{row}");
            range1.Merge();
            range1.Font.Bold = true;
            worksheet.Cells[row, 1] = "ПЛАН";
            range1 = worksheet.get_Range($"G{row}");
            range1.Font.Bold = true;
            worksheet.Cells[row, 7] = "ОТЧЕТ";

            row += 2;
            range1 = worksheet.get_Range($"A{row}", $"G{row}");
            range1.Merge();
            range1.Font.Bold = true;
            worksheet.Cells[row, 1] = "Лист согласования плана-отчёта ОАКБ \"Темп\"\r\n________________ 20____ г.";
            worksheet.Rows[row].RowHeight = 36;

            row += 2;
            range1 = worksheet.get_Range($"A{row}", $"B{row}");
            range1.Merge();
            worksheet.Cells[row, 1] = "Зам. генерального конструктора";
            worksheet.Cells[row, 3] = "И.В. Осипов";
            range1 = worksheet.get_Range($"E{row}", $"F{row}");
            range1.Merge();
            worksheet.Cells[row, 5] = "Зам. генерального конструктора";
            worksheet.Cells[row, 7] = "И.В. Осипов";

            row += 2;
            range1 = worksheet.get_Range($"A{row}", $"B{row}");
            range1.Merge();
            worksheet.Cells[row, 1] = "Зам. генерального конструктора";
            worksheet.Cells[row, 3] = "А.И. Щипанов";
            range1 = worksheet.get_Range($"E{row}", $"F{row}");
            range1.Merge();
            worksheet.Cells[row, 5] = "Зам. генерального конструктора";
            worksheet.Cells[row, 7] = "А.И. Щипанов";

            row += 2;
            range1 = worksheet.get_Range($"A{row}", $"B{row}");
            range1.Merge();
            worksheet.Cells[row, 1] = "Главный конструктор";
            worksheet.Cells[row, 3] = "П.В. Волков";
            range1 = worksheet.get_Range($"E{row}", $"F{row}");
            range1.Merge();
            worksheet.Cells[row, 5] = "Главный конструктор";
            worksheet.Cells[row, 7] = "П.В. Волков";

            row += 2;
            range1 = worksheet.get_Range($"A{row}", $"B{row}");
            range1.Merge();
            worksheet.Cells[row, 1] = "Главный конструктор";
            worksheet.Cells[row, 3] = "В.А. Васневский";
            range1 = worksheet.get_Range($"E{row}", $"F{row}");
            range1.Merge();
            worksheet.Cells[row, 5] = "Главный конструктор";
            worksheet.Cells[row, 7] = "В.А. Васневский";

            row += 2;
            range1 = worksheet.get_Range($"A{row}", $"B{row}");
            range1.Merge();
            worksheet.Cells[row, 1] = "Начальник ОКБ";
            worksheet.Cells[row, 3] = "М.В. Жук";
            range1 = worksheet.get_Range($"E{row}", $"F{row}");
            range1.Merge();
            worksheet.Cells[row, 5] = "Начальник ОКБ";
            worksheet.Cells[row, 7] = "М.В. Жук";

            row += 2;
            range1 = worksheet.get_Range($"A{row}", $"B{row}");
            range1.Merge();
            worksheet.Cells[row, 1] = "Начальник УЭССЛИ";
            worksheet.Cells[row, 3] = "С.А. Якушин";
            range1 = worksheet.get_Range($"E{row}", $"F{row}");
            range1.Merge();
            worksheet.Cells[row, 5] = "Начальник УЭССЛИ";
            worksheet.Cells[row, 7] = "С.А. Якушин";
            try
            {
                {
                    excelapp.DisplayAlerts = false;
                    excelapp.AlertBeforeOverwriting = false;
                    Excel.Range usedRange = worksheet.UsedRange;
                    usedRange.WrapText = true;
                    workbook.SaveAs(FileSavePerfom);
                    excelapp.Quit();
                    ReleaseCOMObject(worksheet);
                    ReleaseCOMObject(workbook);
                    ReleaseCOMObject(excelapp);
                }
            }
            catch
            {
                {
                    excelapp.Quit();
                    ReleaseCOMObject(worksheet);
                    ReleaseCOMObject(workbook);
                    ReleaseCOMObject(excelapp);
                }
            }
            tBoxFileNames.Text += "Файл готов.." + Environment.NewLine;
            label4.Text = "";
            progressBar1.Value = 0;
            btnCreateFile.Enabled = true;
        }
        private void UpdateLabel(string text, System.Windows.Forms.Label label)
        {
            if (label.InvokeRequired) // Если вызов не в UI потоке
            {
                label.Invoke(new Action(() => label.Text = text));
            }
            else
            {
                label.Text = text;
            }
        }
        private void UpdateTextBox(string text, System.Windows.Forms.TextBox textBox)
        {
            if (textBox.InvokeRequired) // Если вызов не в UI потоке
            {
                textBox.Invoke(new Action(() => textBox.Text += text + Environment.NewLine));
            }
            else
            {
                textBox.Text = text + Environment.NewLine;
            }
        }
    }
}
