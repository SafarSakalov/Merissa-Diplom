using System;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;
using ClosedXML.Excel;
using Xceed.Words.NET;
using System.Collections.Generic;
using System.IO;
using System.Diagnostics;

namespace Merissa
{
    public partial class MainWindow : Window
    {
        private MerissaDataBaseEntities dbContext;
        private string currentTable = "";
        private int? selectedId = null;
        private object selectedItem = null;
        private Users currentUser;

        public MainWindow() : this(null) { }

        public MainWindow(Users user)
        {
            InitializeComponent();
            currentUser = user;

            try
            {
                dbContext = new MerissaDataBaseEntities();
                dbContext.Configuration.LazyLoadingEnabled = true;

                CheckConnection();
                LoadStatusFilter();
                BtnObjects_Click(null, null);

                if (currentUser != null)
                {
                    StatusText.Text = $"✨ {currentUser.full_name} ({currentUser.role})";
                }
            }
            catch (Exception ex)
            {
                StatusText.Text = $"❌ Ошибка: {ex.Message}";
                MessageBox.Show($"Ошибка инициализации: {ex.Message}", "Ошибка");
            }
        }

        private void CheckConnection()
        {
            try
            {
                var test = dbContext.Statuses.FirstOrDefault();
                if (currentUser == null)
                    StatusText.Text = "✨ Система готова к работе";
            }
            catch (Exception)
            {
                StatusText.Text = "❌ Ошибка подключения к БД";
                MessageBox.Show("Ошибка подключения к базе данных!", "Ошибка");
            }
        }

        private void LoadStatusFilter()
        {
            try
            {
                var statuses = dbContext.Statuses.Select(s => new { Id = s.status_id, Text = s.status_name }).ToList();
                statuses.Insert(0, new { Id = 0, Text = "Все статусы" });
                FilterStatus.ItemsSource = statuses;
                FilterStatus.SelectedIndex = 0;
            }
            catch (Exception)
            {
                FilterPanel.Visibility = Visibility.Collapsed;
            }
        }

        private void BtnObjects_Click(object sender, RoutedEventArgs e)
        {
            currentTable = "Objects";
            TitleIcon.Text = "📋";
            TitleText.Text = "Объекты недвижимости";
            FilterPanel.Visibility = Visibility.Visible;
            LoadObjects();
        }

        private void BtnInspections_Click(object sender, RoutedEventArgs e)
        {
            currentTable = "Inspections";
            TitleIcon.Text = "🔍";
            TitleText.Text = "Технические осмотры";
            FilterPanel.Visibility = Visibility.Collapsed;
            LoadInspections();
        }

        private void BtnDefects_Click(object sender, RoutedEventArgs e)
        {
            currentTable = "Defects";
            TitleIcon.Text = "⚠️";
            TitleText.Text = "Дефекты и неисправности";
            FilterPanel.Visibility = Visibility.Collapsed;
            LoadDefects();
        }

        private void BtnRepairs_Click(object sender, RoutedEventArgs e)
        {
            currentTable = "Repairs";
            TitleIcon.Text = "🔧";
            TitleText.Text = "Ремонтные работы";
            FilterPanel.Visibility = Visibility.Collapsed;
            LoadRepairs();
        }

        private void BtnReports_Click(object sender, RoutedEventArgs e)
        {
            currentTable = "Reports";
            TitleIcon.Text = "📊";
            TitleText.Text = "Отчёты и аналитика";
            FilterPanel.Visibility = Visibility.Collapsed;
            ShowReportsMenu();
        }

        private void BtnEmployees_Click(object sender, RoutedEventArgs e)
        {
            currentTable = "Employees";
            TitleIcon.Text = "👥";
            TitleText.Text = "Сотрудники";
            FilterPanel.Visibility = Visibility.Collapsed;
            LoadEmployees();
        }

        private void BtnCard_Click(object sender, RoutedEventArgs e)
        {
            if (selectedId == null)
            {
                MessageBox.Show("Выберите объект для просмотра", "Внимание");
                return;
            }

            if (currentTable == "Objects")
            {
                var cardWindow = new ObjectCardWindow(dbContext, selectedId.Value);
                cardWindow.Owner = this;
                cardWindow.ShowDialog();
            }
            else
            {
                MessageBox.Show("Карточка доступна только для объектов недвижимости", "Информация");
            }
        }

        private void BtnExit_Click(object sender, RoutedEventArgs e)
        {
            var result = MessageBox.Show("Вы уверены, что хотите выйти?", "Выход",
                MessageBoxButton.YesNo, MessageBoxImage.Question);

            if (result == MessageBoxResult.Yes)
            {
                Application.Current.Shutdown();
            }
        }

        // ========== ЗАГРУЗКА ДАННЫХ ==========

        private void LoadObjects()
        {
            try
            {
                var query = from o in dbContext.Objects
                            join s in dbContext.Statuses on o.status_id equals s.status_id
                            select new
                            {

                                Кадастровый_номер = o.cad_num,
                                Адрес = o.address,
                                Площадь = o.total_area,
                                Этаж = o.floor,
                                Категория = o.category,
                                Статус = s.status_name,
                                status_id = o.status_id
                            };

                if (FilterStatus.SelectedIndex > 0 && FilterStatus.SelectedItem != null)
                {
                    int statusId = (int)FilterStatus.SelectedValue.GetType().GetProperty("Id").GetValue(FilterStatus.SelectedItem, null);
                    query = query.Where(x => x.status_id == statusId);
                }

                if (!string.IsNullOrWhiteSpace(SearchBox.Text))
                {
                    string search = SearchBox.Text.ToLower();
                    query = query.Where(x => x.Адрес.ToLower().Contains(search) ||
                                            x.Кадастровый_номер.ToLower().Contains(search) ||
                                            x.Категория.ToLower().Contains(search));
                }

                var result = query.Select(x => new
                {
     
                    x.Кадастровый_номер,
                    x.Адрес,
                    x.Площадь,
                    x.Этаж,
                    x.Категория,
                    x.Статус
                }).ToList();

                MainDataGrid.ItemsSource = result;
                RecordCountText.Text = $"Записей: {result.Count}";
                MainDataGrid.AutoGenerateColumns = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка: {ex.Message}", "Ошибка");
            }
        }

        private void LoadInspections()
        {
            try
            {
                var inspections = from i in dbContext.Inspections
                                  join o in dbContext.Objects on i.object_id equals o.object_id
                                  join e in dbContext.Employees on i.employee_id equals e.employee_id
                                  select new
                                  {

                                      Объект = o.address,
                                      Дата = i.inspection_date,
                                      Инспектор = e.full_name,
                                      Заключение = i.conclusion
                                  };

                if (!string.IsNullOrWhiteSpace(SearchBox.Text))
                {
                    string search = SearchBox.Text.ToLower();
                    inspections = inspections.Where(x => x.Объект.ToLower().Contains(search) ||
                                                         x.Инспектор.ToLower().Contains(search));
                }

                var rawData = inspections.ToList();
                var result = rawData.Select(x => new
                {

                    x.Объект,
                    Дата = x.Дата.ToString("dd.MM.yyyy"),
                    x.Инспектор,
                    x.Заключение
                }).ToList();

                MainDataGrid.ItemsSource = result;
                RecordCountText.Text = $"Записей: {result.Count}";
                MainDataGrid.AutoGenerateColumns = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка: {ex.Message}", "Ошибка");
            }
        }

        private void LoadDefects()
        {
            try
            {
                var defects = from d in dbContext.Defects
                              join i in dbContext.Inspections on d.inspection_id equals i.inspection_id
                              join o in dbContext.Objects on i.object_id equals o.object_id
                              select new
                              {

                                  Объект = o.address,
                                  Описание = d.description,
                                  Критичность = d.severity,
                                  Устранён = d.is_fixed
                              };

                if (!string.IsNullOrWhiteSpace(SearchBox.Text))
                {
                    string search = SearchBox.Text.ToLower();
                    defects = defects.Where(x => x.Объект.ToLower().Contains(search) ||
                                                 x.Описание.ToLower().Contains(search));
                }

                var rawData = defects.ToList();
                var result = rawData.Select(x => new
                {

                    x.Объект,
                    x.Описание,
                    x.Критичность,
                    Устранён = x.Устранён == true ? "Да" : "Нет"
                }).ToList();

                MainDataGrid.ItemsSource = result;
                RecordCountText.Text = $"Записей: {result.Count}";
                MainDataGrid.AutoGenerateColumns = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка: {ex.Message}", "Ошибка");
            }
        }

        private void LoadRepairs()
        {
            try
            {
                var repairs = from r in dbContext.Repairs
                              join o in dbContext.Objects on r.object_id equals o.object_id
                              select new
                              {

                                  Объект = o.address,
                                  Начало = r.start_date,
                                  Окончание = r.end_date,
                                  Тип = r.repair_type,
                                  Стоимость = r.cost,
                                  Подрядчик = r.contractor
                              };

                if (!string.IsNullOrWhiteSpace(SearchBox.Text))
                {
                    string search = SearchBox.Text.ToLower();
                    repairs = repairs.Where(x => x.Объект.ToLower().Contains(search) ||
                                                 x.Тип.ToLower().Contains(search));
                }

                var rawData = repairs.ToList();
                var result = rawData.Select(x => new
                {

                    x.Объект,
                    Начало = x.Начало.ToString("dd.MM.yyyy"),
                    Окончание = x.Окончание.HasValue ? x.Окончание.Value.ToString("dd.MM.yyyy") : "не завершён",
                    x.Тип,
                    Стоимость = x.Стоимость.HasValue ? $"{x.Стоимость.Value:N2} ₽" : "—",
                    x.Подрядчик
                }).ToList();

                MainDataGrid.ItemsSource = result;
                RecordCountText.Text = $"Записей: {result.Count}";
                MainDataGrid.AutoGenerateColumns = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка: {ex.Message}", "Ошибка");
            }
        }

        private void LoadEmployees()
        {
            try
            {
                var employees = from e in dbContext.Employees
                                select new
                                {
                                    employee_id = e.employee_id,
                                    ФИО = e.full_name,
                                    Должность = e.position
                                };

                if (!string.IsNullOrWhiteSpace(SearchBox.Text))
                {
                    string search = SearchBox.Text.ToLower();
                    employees = employees.Where(x => x.ФИО.ToLower().Contains(search));
                }

                var result = employees.Select(x => new
                {
                    x.employee_id,
                    x.ФИО,
                    x.Должность
                }).ToList();

                MainDataGrid.ItemsSource = result;
                RecordCountText.Text = $"Записей: {result.Count}";
                MainDataGrid.AutoGenerateColumns = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка: {ex.Message}", "Ошибка");
            }
        }

        // ========== МЕНЮ ОТЧЁТОВ ==========

        private void ShowReportsMenu()
        {
            var reportWindow = new Window
            {
                Title = "📊 Отчёты и аналитика",
                Width = 550,
                Height = 650,
                WindowStartupLocation = WindowStartupLocation.CenterOwner,
                Owner = this,
                Background = System.Windows.Media.Brushes.White
            };

            var scrollViewer = new ScrollViewer
            {
                VerticalScrollBarVisibility = ScrollBarVisibility.Auto
            };

            var stackPanel = new StackPanel { Margin = new Thickness(20, 20, 20, 20) };

            stackPanel.Children.Add(new TextBlock
            {
                Text = "Выберите тип отчёта:",
                FontSize = 16,
                FontWeight = FontWeights.Bold,
                Margin = new Thickness(0, 0, 0, 20)
            });

            AddReportButton(stackPanel, "🏢 Отчёт по объектам недвижимости", ExportObjectsReport);
            AddReportButton(stackPanel, "🔍 Отчёт по техническим осмотрам", ExportInspectionsReport);
            AddReportButton(stackPanel, "⚠️ Дефектная ведомость", ExportDefectsReport);
            AddReportButton(stackPanel, "🔧 Отчёт по ремонтным работам", ExportRepairsReport);
            AddReportButton(stackPanel, "💰 Финансовый отчёт по ремонтам", ExportRepairsFinanceReport);
            AddReportButton(stackPanel, "📈 Статистика и диаграммы", () => OpenStatisticsWindow(reportWindow));
            AddReportButton(stackPanel, "📑 Полный отчёт (Word)", ExportFullReportWord);
            AddReportButton(stackPanel, "📄 Отчёт по аренде помещений", ExportRentalReport);
            AddReportButton(stackPanel, "🚨 Отчёт по аварийным объектам", ExportEmergencyReport);
            AddReportButton(stackPanel, "👥 Отчёт по сотрудникам", ExportEmployeesReport);

            scrollViewer.Content = stackPanel;
            reportWindow.Content = scrollViewer;
            reportWindow.ShowDialog();
        }

        private void AddReportButton(StackPanel panel, string text, Action action)
        {
            var btn = new Button
            {
                Content = text,
                Height = 40,
                Margin = new Thickness(0, 5, 0, 5),
                Background = System.Windows.Media.Brushes.LightBlue,
                FontWeight = FontWeights.Bold
            };
            btn.Click += (s, e) => { action(); (Window.GetWindow(btn) as Window)?.Close(); };
            panel.Children.Add(btn);
        }

        private void OpenStatisticsWindow(Window reportWindow)
        {
            var statsWindow = new StatisticsWindow(dbContext);
            statsWindow.Owner = this;
            statsWindow.ShowDialog();
            reportWindow.Close();
        }

        // ========== ЭКСПОРТЫ ОТЧЁТОВ ==========

        private void ExportObjectsReport()
        {
            try
            {
                var data = from o in dbContext.Objects
                           join s in dbContext.Statuses on o.status_id equals s.status_id
                           select new
                           {
                               Кадастровый_номер = o.cad_num,
                               Адрес = o.address,
                               Площадь_м2 = o.total_area,
                               Этаж = o.floor != null ? o.floor.ToString() : "-",
                               Категория = o.category,
                               Статус = s.status_name
                           };
                ExportToExcel(data.ToList(), "Объекты_недвижимости", "РЕЕСТР ОБЪЕКТОВ НЕДВИЖИМОСТИ");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка: {ex.Message}", "Ошибка");
            }
        }

        private void ExportInspectionsReport()
        {
            try
            {
                var data = from i in dbContext.Inspections
                           join o in dbContext.Objects on i.object_id equals o.object_id
                           join e in dbContext.Employees on i.employee_id equals e.employee_id
                           select new
                           {
                               Объект = o.address,
                               Дата = i.inspection_date,
                               Инспектор = e.full_name,
                               Заключение = i.conclusion
                           };
                var rawData = data.ToList();
                var result = rawData.Select(x => new
                {
                    x.Объект,
                    Дата = x.Дата.ToString("dd.MM.yyyy"),
                    x.Инспектор,
                    x.Заключение
                }).ToList();
                ExportToExcel(result, "Технические_осмотры", "ЖУРНАЛ ТЕХНИЧЕСКИХ ОСМОТРОВ");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка: {ex.Message}", "Ошибка");
            }
        }

        private void ExportDefectsReport()
        {
            try
            {
                var data = from d in dbContext.Defects
                           join i in dbContext.Inspections on d.inspection_id equals i.inspection_id
                           join o in dbContext.Objects on i.object_id equals o.object_id
                           where d.is_fixed != true
                           select new
                           {
                               Объект = o.address,
                               Дата_выявления = i.inspection_date,
                               Дефект = d.description,
                               Критичность = d.severity
                           };
                var rawData = data.ToList();
                var result = rawData.Select(x => new
                {
                    x.Объект,
                    Дата_выявления = x.Дата_выявления.ToString("dd.MM.yyyy"),
                    x.Дефект,
                    x.Критичность
                }).ToList();
                ExportToExcel(result, "Дефектная_ведомость", "ДЕФЕКТНАЯ ВЕДОМОСТЬ");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка: {ex.Message}", "Ошибка");
            }
        }

        private void ExportRepairsReport()
        {
            try
            {
                var data = from r in dbContext.Repairs
                           join o in dbContext.Objects on r.object_id equals o.object_id
                           select new
                           {
                               Объект = o.address,
                               Начало = r.start_date,
                               Окончание = r.end_date,
                               Тип = r.repair_type,
                               Стоимость = r.cost != null ? r.cost.Value : 0,
                               Подрядчик = r.contractor ?? "-"
                           };
                var rawData = data.ToList();
                var result = rawData.Select(x => new
                {
                    x.Объект,
                    Начало = x.Начало.ToString("dd.MM.yyyy"),
                    Окончание = x.Окончание.HasValue ? x.Окончание.Value.ToString("dd.MM.yyyy") : "не завершён",
                    x.Тип,
                    Стоимость_руб = $"{x.Стоимость:N2}",
                    x.Подрядчик
                }).ToList();
                ExportToExcel(result, "Ремонтные_работы", "РЕЕСТР РЕМОНТНЫХ РАБОТ");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка: {ex.Message}", "Ошибка");
            }
        }

        private void ExportRepairsFinanceReport()
        {
            try
            {
                var finance = from r in dbContext.Repairs
                              join o in dbContext.Objects on r.object_id equals o.object_id
                              group r by new { o.address, r.repair_type } into g
                              select new
                              {
                                  Объект = g.Key.address,
                                  Тип_ремонта = g.Key.repair_type,
                                  Количество_ремонтов = g.Count(),
                                  Общая_стоимость = g.Sum(x => x.cost) ?? 0
                              };
                var result = finance.ToList().Select(x => new
                {
                    x.Объект,
                    x.Тип_ремонта,
                    x.Количество_ремонтов,
                    Общая_стоимость_руб = $"{x.Общая_стоимость:N2}"
                }).ToList();
                ExportToExcel(result, "Финансовый_отчёт", "ФИНАНСОВЫЙ ОТЧЁТ ПО РЕМОНТАМ");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка: {ex.Message}", "Ошибка");
            }
        }

        private void ExportRentalReport()
        {
            try
            {
                var data = from o in dbContext.Objects
                           join s in dbContext.Statuses on o.status_id equals s.status_id
                           select new
                           {
                               Адрес = o.address,
                               Площадь_м2 = o.total_area,
                               Статус = s.status_name,
                               Состояние = s.status_name.Contains("Аварийное") ? "Аварийное" :
                                           s.status_name.Contains("Ремонт") ? "Требует ремонта" : "Нормальное",
                               Доступность_аренды = s.status_name.Contains("Свободно") ? "Свободно" :
                                                   s.status_name.Contains("Забронировано") ? "Забронировано" : "Недоступно"
                           };
                var result = data.ToList();
                ExportToExcel(result, "Отчёт_по_аренде", "ОТЧЁТ ПО АРЕНДЕ ПОМЕЩЕНИЙ");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка: {ex.Message}", "Ошибка");
            }
        }

        private void ExportEmergencyReport()
        {
            try
            {
                var data = from o in dbContext.Objects
                           join s in dbContext.Statuses on o.status_id equals s.status_id
                           where s.status_name.Contains("Аварийное")
                           select new
                           {
                               Адрес = o.address,
                               Площадь_м2 = o.total_area,
                               Категория = o.category,
                               Статус = s.status_name,
                               Рекомендации = "Требуется срочный капитальный ремонт"
                           };
                var result = data.ToList();
                ExportToExcel(result, "Аварийные_объекты", "РЕЕСТР АВАРИЙНЫХ ОБЪЕКТОВ");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка: {ex.Message}", "Ошибка");
            }
        }

        private void ExportEmployeesReport()
        {
            try
            {
                var data = from e in dbContext.Employees
                           select new
                           {
                               ФИО = e.full_name,
                               Должность = e.position ?? "-"
                           };
                ExportToExcel(data.ToList(), "Сотрудники", "РЕЕСТР СОТРУДНИКОВ");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка: {ex.Message}", "Ошибка");
            }
        }

        // ========== ОБЩИЙ МЕТОД ЭКСПОРТА В EXCEL ==========

        private void ExportToExcel<T>(List<T> data, string fileName, string title)
        {
            if (data == null || data.Count == 0)
            {
                MessageBox.Show("Нет данных для экспорта!", "Предупреждение");
                return;
            }

            var saveDialog = new SaveFileDialog
            {
                Filter = "Excel files (*.xlsx)|*.xlsx",
                FileName = $"{fileName}_{DateTime.Now:yyyyMMdd_HHmmss}",
                InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Desktop)
            };

            if (saveDialog.ShowDialog() == true)
            {
                using (var workbook = new XLWorkbook())
                {
                    var ws = workbook.Worksheets.Add(fileName);

                    int currentRow = 1;

                    ws.Range(currentRow, 1, currentRow, 8).Merge();
                    ws.Cell(currentRow, 1).Value = "ОБЩЕСТВО С ОГРАНИЧЕННОЙ ОТВЕТСТВЕННОСТЬЮ «МЕРИССА»";
                    ws.Cell(currentRow, 1).Style.Font.Bold = true;
                    ws.Cell(currentRow, 1).Style.Font.FontSize = 14;
                    ws.Cell(currentRow, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    ws.Row(currentRow).Height = 30;
                    currentRow++;

                    ws.Range(currentRow, 1, currentRow, 8).Merge();
                    ws.Cell(currentRow, 1).Value = title.ToUpper();
                    ws.Cell(currentRow, 1).Style.Font.Bold = true;
                    ws.Cell(currentRow, 1).Style.Font.FontSize = 16;
                    ws.Cell(currentRow, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    ws.Row(currentRow).Height = 25;
                    currentRow++;

                    ws.Range(currentRow, 1, currentRow, 8).Merge();
                    ws.Cell(currentRow, 1).Value = $"г. Нальчик | {DateTime.Now:dd.MM.yyyy}";
                    ws.Cell(currentRow, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    currentRow += 2;

                    var properties = data[0].GetType().GetProperties();
                    for (int i = 0; i < properties.Length; i++)
                    {
                        ws.Cell(currentRow, i + 1).Value = properties[i].Name;
                        ws.Cell(currentRow, i + 1).Style.Font.Bold = true;
                        ws.Cell(currentRow, i + 1).Style.Fill.BackgroundColor = XLColor.LightGray;
                        ws.Cell(currentRow, i + 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                        ws.Cell(currentRow, i + 1).Style.Border.BottomBorder = XLBorderStyleValues.Thin;
                        ws.Cell(currentRow, i + 1).Style.Border.TopBorder = XLBorderStyleValues.Thin;
                    }
                    currentRow++;

                    int rowIndex = currentRow;
                    foreach (var item in data)
                    {
                        for (int i = 0; i < properties.Length; i++)
                        {
                            var value = properties[i].GetValue(item);
                            ws.Cell(rowIndex, i + 1).Value = value?.ToString() ?? "";
                            ws.Cell(rowIndex, i + 1).Style.Border.BottomBorder = XLBorderStyleValues.Thin;
                        }
                        rowIndex++;
                    }

                    rowIndex += 2;
                    ws.Cell(rowIndex, 1).Value = "Руководитель организации";
                    ws.Cell(rowIndex, 1).Style.Font.Bold = true;
                    ws.Cell(rowIndex, 6).Value = "__________________ Узеев А.А.";
                    rowIndex++;

                    ws.Cell(rowIndex, 1).Value = "Главный бухгалтер";
                    ws.Cell(rowIndex, 1).Style.Font.Bold = true;
                    ws.Cell(rowIndex, 6).Value = "__________________";
                    rowIndex++;

                    ws.Cell(rowIndex, 1).Value = $"Дата: {DateTime.Now:dd.MM.yyyy}";
                    ws.Cell(rowIndex, 6).Value = "М.П.";
                    ws.Cell(rowIndex, 6).Style.Font.Bold = true;

                    ws.Columns().AdjustToContents();
                    workbook.SaveAs(saveDialog.FileName);
                }

                MessageBox.Show($"Отчёт \"{title}\" сохранён на рабочем столе!", "Успех");

                try
                {
                    Process.Start(new ProcessStartInfo(saveDialog.FileName) { UseShellExecute = true });
                }
                catch { }
            }
        }

        // ========== WORD ОТЧЁТ ==========

        private void ExportFullReportWord()
        {
            try
            {
                var saveDialog = new SaveFileDialog
                {
                    Filter = "Word files (*.docx)|*.docx",
                    FileName = $"Годовой_отчёт_{DateTime.Now:yyyy}_недвижимость",
                    InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Desktop)
                };

                if (saveDialog.ShowDialog() == true)
                {
                    using (var document = DocX.Create(saveDialog.FileName))
                    {
                        document.SetDefaultFont(new Xceed.Document.NET.Font("Times New Roman"), 12);

                        document.InsertParagraph("");
                        document.InsertParagraph("");
                        document.InsertParagraph("");
                        document.InsertParagraph("");
                        document.InsertParagraph("");
                        document.InsertParagraph("");

                        document.InsertParagraph("ГОДОВОЙ ОТЧЁТ").FontSize(20).Bold();
                        document.InsertParagraph("об объектах недвижимости").FontSize(14);
                        document.InsertParagraph("");
                        document.InsertParagraph("");
                        document.InsertParagraph("Общество с ограниченной ответственностью").FontSize(11);
                        document.InsertParagraph("«МЕРИССА»").FontSize(16).Bold();
                        document.InsertParagraph("");
                        document.InsertParagraph("");
                        document.InsertParagraph("");
                        document.InsertParagraph("");
                        document.InsertParagraph("");
                        document.InsertParagraph("");
                        document.InsertParagraph("");
                        document.InsertParagraph($"г. Нальчик, {DateTime.Now:dd.MM.yyyy}");
                        document.InsertParagraph("");
                        document.InsertParagraph("");
                        document.InsertParagraph("");

                        document.InsertParagraph("1. ВВЕДЕНИЕ").FontSize(14).Bold();
                        document.InsertParagraph("");
                        document.InsertParagraph($"Настоящий отчёт подготовлен на основании данных информационной системы управления недвижимостью ООО «Мерисса» по состоянию на {DateTime.Now:dd.MM.yyyy}.");
                        document.InsertParagraph("");
                        document.InsertParagraph("Отчёт содержит следующие разделы:");
                        document.InsertParagraph("   - общая статистика по объектам недвижимости;");
                        document.InsertParagraph("   - распределение объектов по статусам;");
                        document.InsertParagraph("   - реестр объектов недвижимости;");
                        document.InsertParagraph("   - информация о техническом состоянии;");
                        document.InsertParagraph("   - аналитика по ремонтным работам;");
                        document.InsertParagraph("   - данные об аренде помещений.");
                        document.InsertParagraph("");

                        document.InsertParagraph("2. ОБЩАЯ СТАТИСТИКА").FontSize(14).Bold();
                        document.InsertParagraph("");

                        var totalObjects = dbContext.Objects.Count();
                        var totalInspections = dbContext.Inspections.Count();
                        var totalDefects = dbContext.Defects.Count();
                        var totalRepairs = dbContext.Repairs.Count();
                        var totalCost = dbContext.Repairs.Sum(x => x.cost) ?? 0;
                        var fixedDefects = dbContext.Defects.Count(x => x.is_fixed == true);
                        var openDefects = totalDefects - fixedDefects;

                        document.InsertParagraph($"   - Всего объектов: {totalObjects}");
                        document.InsertParagraph($"   - Проведено осмотров: {totalInspections}");
                        document.InsertParagraph($"   - Выявлено дефектов: {totalDefects}");
                        document.InsertParagraph($"   - Из них устранено: {fixedDefects}");
                        document.InsertParagraph($"   - Требуют устранения: {openDefects}");
                        document.InsertParagraph($"   - Выполнено ремонтов: {totalRepairs}");
                        document.InsertParagraph($"   - Общая стоимость ремонтов: {totalCost:N2} ₽");
                        document.InsertParagraph("");

                        document.InsertParagraph("3. РАСПРЕДЕЛЕНИЕ ПО СТАТУСАМ").FontSize(14).Bold();
                        document.InsertParagraph("");

                        var statusGroups = from o in dbContext.Objects
                                           group o by o.Statuses.status_name into g
                                           select new { Статус = g.Key, Количество = g.Count() };

                        foreach (var s in statusGroups)
                        {
                            document.InsertParagraph($"   - {s.Статус}: {s.Количество} объектов");
                        }
                        document.InsertParagraph("");

                        document.InsertParagraph("4. РЕЕСТР ОБЪЕКТОВ НЕДВИЖИМОСТИ").FontSize(14).Bold();
                        document.InsertParagraph("");

                        var objects = from o in dbContext.Objects
                                      join s in dbContext.Statuses on o.status_id equals s.status_id
                                      select new { o.address, o.total_area, o.category, s.status_name };

                        int num = 1;
                        foreach (var obj in objects)
                        {
                            document.InsertParagraph($"{num}. {obj.address}");
                            document.InsertParagraph($"   Площадь: {obj.total_area} м²");
                            document.InsertParagraph($"   Категория: {obj.category}");
                            document.InsertParagraph($"   Статус: {obj.status_name}");
                            document.InsertParagraph("");
                            num++;
                        }

                        if (totalDefects > 0)
                        {
                            document.InsertParagraph("5. ТЕХНИЧЕСКОЕ СОСТОЯНИЕ").FontSize(14).Bold();
                            document.InsertParagraph("");

                            var criticalDefects = dbContext.Defects.Count(x => x.severity == "критическая" && x.is_fixed != true);
                            var mediumDefects = dbContext.Defects.Count(x => x.severity == "средняя" && x.is_fixed != true);
                            var minorDefects = dbContext.Defects.Count(x => x.severity == "незначительная" && x.is_fixed != true);

                            document.InsertParagraph($"   - Критические дефекты: {criticalDefects}");
                            document.InsertParagraph($"   - Дефекты средней тяжести: {mediumDefects}");
                            document.InsertParagraph($"   - Незначительные дефекты: {minorDefects}");

                            if (criticalDefects > 0)
                            {
                                document.InsertParagraph("");
                                document.InsertParagraph("   Перечень критических дефектов:");
                                var criticalList = from d in dbContext.Defects
                                                   join i in dbContext.Inspections on d.inspection_id equals i.inspection_id
                                                   join o in dbContext.Objects on i.object_id equals o.object_id
                                                   where d.severity == "критическая" && d.is_fixed != true
                                                   select new { o.address, d.description };

                                foreach (var d in criticalList)
                                {
                                    document.InsertParagraph($"      - {d.address}: {d.description}");
                                }
                            }
                            document.InsertParagraph("");
                        }

                        if (totalRepairs > 0)
                        {
                            document.InsertParagraph("6. РЕМОНТНЫЕ РАБОТЫ").FontSize(14).Bold();
                            document.InsertParagraph("");

                            var repairsByType = from r in dbContext.Repairs
                                                group r by r.repair_type into g
                                                select new { Тип = g.Key, Количество = g.Count(), Сумма = g.Sum(x => x.cost) ?? 0 };

                            foreach (var r in repairsByType)
                            {
                                document.InsertParagraph($"   - {r.Тип} ремонт: выполнено {r.Количество} работ на сумму {r.Сумма:N2} ₽");
                            }
                            document.InsertParagraph("");

                            document.InsertParagraph("   Детальный перечень выполненных работ:");
                            var repairsDetail = from r in dbContext.Repairs
                                                join o in dbContext.Objects on r.object_id equals o.object_id
                                                orderby r.start_date descending
                                                select new { o.address, r.start_date, r.repair_type, r.cost };

                            int repNum = 1;
                            foreach (var r in repairsDetail)
                            {
                                string costStr = r.cost.HasValue ? $"{r.cost.Value:N2} ₽" : "0.00 ₽";
                                document.InsertParagraph($"      {repNum}. {r.address}");
                                document.InsertParagraph($"         Дата: {r.start_date:dd.MM.yyyy}, Тип: {r.repair_type}, Стоимость: {costStr}");
                                repNum++;
                            }
                            document.InsertParagraph("");
                        }

                        document.InsertParagraph("7. АРЕНДА ПОМЕЩЕНИЙ").FontSize(14).Bold();
                        document.InsertParagraph("");

                        var freeCount = dbContext.Objects.Count(x => x.Statuses.status_name.Contains("Свободно"));
                        var bookedCount = dbContext.Objects.Count(x => x.Statuses.status_name.Contains("Забронировано"));
                        var busyCount = totalObjects - freeCount - bookedCount;

                        document.InsertParagraph($"   - Свободные помещения: {freeCount}");
                        document.InsertParagraph($"   - Забронированные: {bookedCount}");
                        document.InsertParagraph($"   - Занятые: {busyCount}");
                        document.InsertParagraph("");

                        if (freeCount > 0)
                        {
                            document.InsertParagraph("   Свободные помещения (доступны для аренды):");
                            var freeObjects = from o in dbContext.Objects
                                              join s in dbContext.Statuses on o.status_id equals s.status_id
                                              where s.status_name.Contains("Свободно")
                                              select o.address;
                            foreach (var addr in freeObjects)
                            {
                                document.InsertParagraph($"      - {addr}");
                            }
                        }
                        document.InsertParagraph("");

                        document.InsertParagraph("8. ЗАКЛЮЧЕНИЕ").FontSize(14).Bold();
                        document.InsertParagraph("");
                        document.InsertParagraph($"По состоянию на {DateTime.Now:dd.MM.yyyy} в управлении ООО «Мерисса» находится {totalObjects} объектов недвижимости.");
                        document.InsertParagraph("");
                        document.InsertParagraph($"За отчётный период проведено {totalInspections} технических осмотров, выявлено {totalDefects} дефектов, из которых устранено {fixedDefects}. Выполнено ремонтных работ на общую сумму {totalCost:N2} ₽.");
                        document.InsertParagraph("");
                        document.InsertParagraph("Рекомендации:");
                        document.InsertParagraph("   1. Провести внеплановые осмотры аварийных объектов.");
                        document.InsertParagraph("   2. Активизировать работу по сдаче в аренду свободных помещений.");
                        document.InsertParagraph("   3. Продолжить плановые ремонтные работы согласно утверждённому графику.");
                        document.InsertParagraph("");

                        document.InsertParagraph("");
                        document.InsertParagraph("");
                        document.InsertParagraph("Руководитель организации");
                        document.InsertParagraph("");
                        document.InsertParagraph("__________________ Узеев А.А.");
                        document.InsertParagraph("");
                        document.InsertParagraph("");
                        document.InsertParagraph("Главный бухгалтер");
                        document.InsertParagraph("");
                        document.InsertParagraph("__________________");
                        document.InsertParagraph("");
                        document.InsertParagraph("");
                        document.InsertParagraph("М.П.");
                        document.InsertParagraph("");
                        document.InsertParagraph($"Дата: {DateTime.Now:dd.MM.yyyy}");

                        document.Save();
                    }

                    MessageBox.Show($"Годовой отчёт сохранён на рабочем столе!\n{saveDialog.FileName}", "Успех");

                    try
                    {
                        Process.Start(new ProcessStartInfo(saveDialog.FileName) { UseShellExecute = true });
                    }
                    catch { }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка: {ex.Message}", "Ошибка");
            }
        }

        // ========== КНОПКИ ДЕЙСТВИЙ ==========

        private void BtnAdd_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrEmpty(currentTable))
            {
                MessageBox.Show("Выберите раздел для добавления данных", "Внимание");
                return;
            }

            switch (currentTable)
            {
                case "Objects":
                    var addObjectDialog = new AddObjectDialog(dbContext);
                    addObjectDialog.Owner = this;
                    if (addObjectDialog.ShowDialog() == true) LoadObjects();
                    break;
                case "Inspections":
                    var addInspectionDialog = new AddInspectionDialog(dbContext);
                    addInspectionDialog.Owner = this;
                    if (addInspectionDialog.ShowDialog() == true) LoadInspections();
                    break;
                case "Repairs":
                    var addRepairDialog = new AddRepairDialog(dbContext);
                    addRepairDialog.Owner = this;
                    if (addRepairDialog.ShowDialog() == true) LoadRepairs();
                    break;
                case "Employees":
                    var addEmployeeDialog = new AddEmployeeDialog(dbContext);
                    addEmployeeDialog.Owner = this;
                    if (addEmployeeDialog.ShowDialog() == true) LoadEmployees();
                    break;
                default:
                    MessageBox.Show($"Добавление в раздел \"{TitleText.Text}\" временно недоступно", "Информация");
                    break;
            }
        }

        private void BtnEdit_Click(object sender, RoutedEventArgs e)
        {
            if (selectedId == null)
            {
                MessageBox.Show("Выберите запись для редактирования", "Внимание", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            switch (currentTable)
            {
                case "Objects":
                    var editObjectDialog = new EditObjectDialog(dbContext, selectedId.Value);
                    editObjectDialog.Owner = this;
                    if (editObjectDialog.ShowDialog() == true) LoadObjects();
                    break;
                case "Inspections":
                    var editInspectionDialog = new EditInspectionDialog(dbContext, selectedId.Value);
                    editInspectionDialog.Owner = this;
                    if (editInspectionDialog.ShowDialog() == true) LoadInspections();
                    break;
                case "Repairs":
                    var editRepairDialog = new EditRepairDialog(dbContext, selectedId.Value);
                    editRepairDialog.Owner = this;
                    if (editRepairDialog.ShowDialog() == true) LoadRepairs();
                    break;
                case "Defects":
                    var editDefectDialog = new EditDefectDialog(dbContext, selectedId.Value);
                    editDefectDialog.Owner = this;
                    if (editDefectDialog.ShowDialog() == true) LoadDefects();
                    break;
                case "Employees":
                    var editEmployeeDialog = new EditEmployeeDialog(dbContext, selectedId.Value);
                    editEmployeeDialog.Owner = this;
                    if (editEmployeeDialog.ShowDialog() == true) LoadEmployees();
                    break;
                default:
                    MessageBox.Show($"Редактирование в разделе \"{TitleText.Text}\" временно недоступно", "Информация");
                    break;
            }
        }

        private void BtnDelete_Click(object sender, RoutedEventArgs e)
        {
            if (selectedId == null)
            {
                MessageBox.Show("Выберите запись для удаления", "Внимание", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            var result = MessageBox.Show($"Удалить выбранную запись (ID: {selectedId})?", "Подтверждение",
                MessageBoxButton.YesNo, MessageBoxImage.Question);

            if (result == MessageBoxResult.Yes)
            {
                try
                {
                    switch (currentTable)
                    {
                        case "Objects":
                            var obj = dbContext.Objects.Find(selectedId);
                            if (obj != null)
                            {
                                dbContext.Objects.Remove(obj);
                                dbContext.SaveChanges();
                                LoadObjects();
                                MessageBox.Show("Объект удалён!", "Успех");
                            }
                            break;
                        case "Inspections":
                            var insp = dbContext.Inspections.Find(selectedId);
                            if (insp != null)
                            {
                                dbContext.Inspections.Remove(insp);
                                dbContext.SaveChanges();
                                LoadInspections();
                                MessageBox.Show("Осмотр удалён!", "Успех");
                            }
                            break;
                        case "Repairs":
                            var rep = dbContext.Repairs.Find(selectedId);
                            if (rep != null)
                            {
                                dbContext.Repairs.Remove(rep);
                                dbContext.SaveChanges();
                                LoadRepairs();
                                MessageBox.Show("Ремонт удалён!", "Успех");
                            }
                            break;
                        case "Defects":
                            var defect = dbContext.Defects.Find(selectedId);
                            if (defect != null)
                            {
                                dbContext.Defects.Remove(defect);
                                dbContext.SaveChanges();
                                LoadDefects();
                                MessageBox.Show("Дефект удалён!", "Успех");
                            }
                            break;
                        case "Employees":
                            var emp = dbContext.Employees.Find(selectedId);
                            if (emp != null)
                            {
                                dbContext.Employees.Remove(emp);
                                dbContext.SaveChanges();
                                LoadEmployees();
                                MessageBox.Show("Сотрудник удалён!", "Успех");
                            }
                            break;
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ошибка удаления: {ex.Message}", "Ошибка");
                }
            }
        }

        private void BtnRefresh_Click(object sender, RoutedEventArgs e)
        {
            RefreshCurrentView();
        }

        private void RefreshCurrentView()
        {
            switch (currentTable)
            {
                case "Objects": LoadObjects(); break;
                case "Inspections": LoadInspections(); break;
                case "Defects": LoadDefects(); break;
                case "Repairs": LoadRepairs(); break;
                case "Employees": LoadEmployees(); break;
            }
        }

        private void BtnExportExcel_Click(object sender, RoutedEventArgs e)
        {
            switch (currentTable)
            {
                case "Objects": ExportObjectsReport(); break;
                case "Inspections": ExportInspectionsReport(); break;
                case "Defects": ExportDefectsReport(); break;
                case "Repairs": ExportRepairsReport(); break;
                case "Employees": ExportEmployeesReport(); break;
                default:
                    ExportCurrentDataToExcel();
                    break;
            }
        }

        private void ExportCurrentDataToExcel()
        {
            try
            {
                if (MainDataGrid.ItemsSource == null)
                {
                    MessageBox.Show("Нет данных для экспорта!", "Предупреждение");
                    return;
                }

                var saveDialog = new SaveFileDialog
                {
                    Filter = "Excel files (*.xlsx)|*.xlsx",
                    FileName = $"{TitleText.Text}_{DateTime.Now:yyyyMMdd_HHmmss}",
                    InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Desktop)
                };

                if (saveDialog.ShowDialog() == true)
                {
                    using (var workbook = new XLWorkbook())
                    {
                        var data = MainDataGrid.ItemsSource;
                        var worksheet = workbook.Worksheets.Add(TitleText.Text);

                        int row = 1;
                        foreach (var column in MainDataGrid.Columns)
                        {
                            worksheet.Cell(row, column.DisplayIndex + 1).Value = column.Header.ToString();
                            worksheet.Cell(row, column.DisplayIndex + 1).Style.Font.Bold = true;
                            worksheet.Cell(row, column.DisplayIndex + 1).Style.Fill.BackgroundColor = XLColor.LightGray;
                        }
                        row++;

                        foreach (var item in data as System.Collections.IEnumerable)
                        {
                            var properties = item.GetType().GetProperties();
                            for (int i = 0; i < properties.Length; i++)
                            {
                                var value = properties[i].GetValue(item);
                                worksheet.Cell(row, i + 1).Value = value?.ToString() ?? "";
                            }
                            row++;
                        }

                        worksheet.Columns().AdjustToContents();
                        workbook.SaveAs(saveDialog.FileName);
                    }

                    MessageBox.Show($"Данные экспортированы!\n{saveDialog.FileName}", "Успех");

                    try
                    {
                        Process.Start(new ProcessStartInfo(saveDialog.FileName) { UseShellExecute = true });
                    }
                    catch { }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка: {ex.Message}", "Ошибка");
            }
        }

        private void BtnExportWord_Click(object sender, RoutedEventArgs e)
        {
            ExportFullReportWord();
        }

        // ========== СОБЫТИЯ ==========

        private void SearchBox_TextChanged(object sender, TextChangedEventArgs e)
        {
            RefreshCurrentView();
        }

        private void BtnClearSearch_Click(object sender, RoutedEventArgs e)
        {
            SearchBox.Clear();
            RefreshCurrentView();
        }

        private void FilterStatus_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (currentTable == "Objects")
                LoadObjects();
        }

        private void BtnClearFilter_Click(object sender, RoutedEventArgs e)
        {
            FilterStatus.SelectedIndex = 0;
            LoadObjects();
        }

        private void MainDataGrid_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (MainDataGrid.SelectedItem != null)
            {
                selectedItem = MainDataGrid.SelectedItem;

                // Ищем ID в разных возможных полях
                var idProp = selectedItem.GetType().GetProperty("object_id");
                if (idProp == null) idProp = selectedItem.GetType().GetProperty("inspection_id");
                if (idProp == null) idProp = selectedItem.GetType().GetProperty("repair_id");
                if (idProp == null) idProp = selectedItem.GetType().GetProperty("defect_id");
                if (idProp == null) idProp = selectedItem.GetType().GetProperty("employee_id");

                if (idProp != null)
                    selectedId = (int)idProp.GetValue(selectedItem);
                else
                    selectedId = null;
            }
        }

        private void MainDataGrid_MouseDoubleClick(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            if (selectedId != null && currentTable == "Objects")
            {
                var cardWindow = new ObjectCardWindow(dbContext, selectedId.Value);
                cardWindow.Owner = this;
                cardWindow.ShowDialog();
            }
            else if (selectedId != null)
            {
                BtnEdit_Click(null, null);
            }
        }
    }
}