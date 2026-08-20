using System;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Shapes;
using Microsoft.Win32;
using ClosedXML.Excel;
using System.Collections.Generic;
using System.IO;
using System.Windows.Media.Imaging;

namespace Merissa
{
    public partial class StatisticsWindow : Window
    {
        private MerissaDataBaseEntities dbContext;

        public StatisticsWindow(MerissaDataBaseEntities context)
        {
            InitializeComponent();
            dbContext = context;
            LoadAllData();
        }

        private void Window_Loaded(object sender, RoutedEventArgs e)
        {
            DrawAllCharts();
        }

        private void LoadAllData()
        {
            try
            {
                // Статусы
                var statusStats = from o in dbContext.Objects
                                  group o by o.Statuses.status_name into g
                                  select new { Статус = g.Key, Количество = g.Count() };
                StatusGrid.ItemsSource = statusStats.ToList();

                // Категории
                var categoryStats = from o in dbContext.Objects
                                    group o by o.category into g
                                    select new { Категория = g.Key, Количество = g.Count() };
                CategoryGrid.ItemsSource = categoryStats.ToList();

                // Дефекты
                var defectStats = from d in dbContext.Defects
                                  group d by d.severity into g
                                  select new { Критичность = g.Key, Количество = g.Count() };
                DefectsGrid.ItemsSource = defectStats.ToList();

                // Ремонты
                var repairStats = from r in dbContext.Repairs
                                  join o in dbContext.Objects on r.object_id equals o.object_id
                                  select new
                                  {
                                      Объект = o.address,
                                      Тип = r.repair_type,
                                      Дата_начала = r.start_date,
                                      Стоимость = r.cost ?? 0,
                                      Подрядчик = r.contractor ?? ""
                                  };
                RepairsGrid.ItemsSource = repairStats.OrderByDescending(x => x.Стоимость).ToList();

                // Общая статистика
                var totalCost = dbContext.Repairs.Sum(x => x.cost) ?? 0;
                var avgCost = dbContext.Repairs.Where(x => x.cost.HasValue).Average(x => x.cost);

                var stats = new List<StatItem>
                {
                    new StatItem { Name = "🏢 Всего объектов", Value = dbContext.Objects.Count().ToString() },
                    new StatItem { Name = "🔍 Всего осмотров", Value = dbContext.Inspections.Count().ToString() },
                    new StatItem { Name = "⚠️ Всего дефектов", Value = dbContext.Defects.Count().ToString() },
                    new StatItem { Name = "✅ Неустранённых дефектов", Value = dbContext.Defects.Count(x => x.is_fixed != true).ToString() },
                    new StatItem { Name = "🔧 Всего ремонтов", Value = dbContext.Repairs.Count().ToString() },
                    new StatItem { Name = "💰 Общая стоимость ремонтов", Value = $"{totalCost:N2} ₽" },
                    new StatItem { Name = "📊 Средняя стоимость ремонта", Value = avgCost.HasValue ? $"{avgCost.Value:N2} ₽" : "0 ₽" },
                    new StatItem { Name = "🏷️ Категорий объектов", Value = dbContext.Objects.Select(x => x.category).Distinct().Count().ToString() },
                    new StatItem { Name = "👥 Сотрудников в системе", Value = dbContext.Employees.Count().ToString() }
                };
                StatsGrid.ItemsSource = stats;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка загрузки данных: {ex.Message}", "Ошибка");
            }
        }

        private void DrawAllCharts()
        {
            try
            {
                DrawStatusPieChart();
                DrawCategoryBarChart();
                DrawDefectsPieChart();
                DrawRepairsBarChart();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка рисования диаграмм: {ex.Message}", "Ошибка");
            }
        }

        private void DrawStatusPieChart()
        {
            var data = (from o in dbContext.Objects
                        group o by o.Statuses.status_name into g
                        select new { Name = g.Key, Value = g.Count() }).ToList();

            if (data.Count == 0) return;

            var colors = new Color[] { Colors.SteelBlue, Colors.SeaGreen, Colors.Orange, Colors.Tomato, Colors.Purple, Colors.Teal };
            double total = data.Sum(x => x.Value);
            double startAngle = 0;
            double centerX = 225;
            double centerY = 175;
            double radius = 140;

            StatusPieCanvas.Children.Clear();
            StatusLegend.Children.Clear();

            for (int i = 0; i < data.Count; i++)
            {
                double angle = 360 * (data[i].Value / total);
                double endAngle = startAngle + angle;

                var path = new System.Windows.Shapes.Path
                {
                    Fill = new SolidColorBrush(colors[i % colors.Length]),
                    Stroke = Brushes.White,
                    StrokeThickness = 2
                };

                var geometry = new PathGeometry();
                var figure = new PathFigure();
                figure.StartPoint = new Point(centerX, centerY);
                figure.Segments.Add(new LineSegment(new Point(centerX + radius, centerY), true));

                var arc = new ArcSegment();
                arc.Point = GetArcPoint(centerX, centerY, radius, startAngle + angle);
                arc.Size = new Size(radius, radius);
                arc.SweepDirection = SweepDirection.Clockwise;
                figure.Segments.Add(arc);
                figure.Segments.Add(new LineSegment(new Point(centerX, centerY), true));

                geometry.Figures.Add(figure);
                path.Data = geometry;
                StatusPieCanvas.Children.Add(path);

                var legendItem = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(10, 0, 10, 0) };
                legendItem.Children.Add(new Rectangle { Width = 20, Height = 20, Fill = new SolidColorBrush(colors[i % colors.Length]), Margin = new Thickness(0, 0, 5, 0) });
                legendItem.Children.Add(new TextBlock { Text = $"{data[i].Name} ({data[i].Value})", VerticalAlignment = VerticalAlignment.Center });
                StatusLegend.Children.Add(legendItem);

                startAngle = endAngle;
            }
        }

        private void DrawCategoryBarChart()
        {
            var data = (from o in dbContext.Objects
                        group o by o.category into g
                        select new { Name = g.Key, Value = g.Count() }).ToList();

            if (data.Count == 0) return;

            double maxValue = data.Max(x => x.Value);
            if (maxValue == 0) maxValue = 1;

            double width = 800 / data.Count - 20;
            if (width < 30) width = 30;
            double left = 50;
            double chartHeight = 320;

            CategoryBarCanvas.Children.Clear();
            CategoryLegend.Children.Clear();

            var colors = new Color[] { Colors.SteelBlue, Colors.SeaGreen, Colors.Orange, Colors.Tomato };

            for (int i = 0; i < data.Count; i++)
            {
                double height = (data[i].Value / maxValue) * chartHeight;
                if (height < 10) height = 10;

                var rect = new Rectangle
                {
                    Width = width,
                    Height = height,
                    Fill = new SolidColorBrush(colors[i % colors.Length]),
                    Stroke = Brushes.Black,
                    StrokeThickness = 1
                };
                Canvas.SetLeft(rect, left);
                Canvas.SetTop(rect, chartHeight - height);
                CategoryBarCanvas.Children.Add(rect);

                var text = new TextBlock
                {
                    Text = data[i].Value.ToString(),
                    FontSize = 11,
                    FontWeight = FontWeights.Bold,
                    Foreground = Brushes.Black
                };
                Canvas.SetLeft(text, left + width / 2 - 10);
                Canvas.SetTop(text, chartHeight - height - 25);
                CategoryBarCanvas.Children.Add(text);

                var label = new TextBlock
                {
                    Text = data[i].Name,
                    FontSize = 10,
                    TextWrapping = TextWrapping.Wrap,
                    Width = width,
                    TextAlignment = TextAlignment.Center
                };
                Canvas.SetLeft(label, left);
                Canvas.SetTop(label, chartHeight + 10);
                CategoryBarCanvas.Children.Add(label);

                var legendItem = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(10, 0, 10, 0) };
                legendItem.Children.Add(new Rectangle { Width = 20, Height = 20, Fill = new SolidColorBrush(colors[i % colors.Length]), Margin = new Thickness(0, 0, 5, 0) });
                legendItem.Children.Add(new TextBlock { Text = $"{data[i].Name} ({data[i].Value})", VerticalAlignment = VerticalAlignment.Center });
                CategoryLegend.Children.Add(legendItem);

                left += width + 15;
            }
        }

        private void DrawDefectsPieChart()
        {
            var data = (from d in dbContext.Defects
                        group d by d.severity into g
                        select new { Name = g.Key, Value = g.Count() }).ToList();

            if (data.Count == 0) return;

            var colors = new Dictionary<string, Color>
            {
                { "критическая", Colors.Red },
                { "средняя", Colors.Orange },
                { "незначительная", Colors.YellowGreen }
            };

            double total = data.Sum(x => x.Value);
            double startAngle = 0;
            double centerX = 225;
            double centerY = 175;
            double radius = 140;

            DefectsPieCanvas.Children.Clear();
            DefectsLegend.Children.Clear();

            for (int i = 0; i < data.Count; i++)
            {
                double angle = 360 * (data[i].Value / total);
                double endAngle = startAngle + angle;

                var color = colors.ContainsKey(data[i].Name) ? colors[data[i].Name] : Colors.Gray;

                var path = new System.Windows.Shapes.Path
                {
                    Fill = new SolidColorBrush(color),
                    Stroke = Brushes.White,
                    StrokeThickness = 2
                };

                var geometry = new PathGeometry();
                var figure = new PathFigure();
                figure.StartPoint = new Point(centerX, centerY);
                figure.Segments.Add(new LineSegment(new Point(centerX + radius, centerY), true));

                var arc = new ArcSegment();
                arc.Point = GetArcPoint(centerX, centerY, radius, startAngle + angle);
                arc.Size = new Size(radius, radius);
                arc.SweepDirection = SweepDirection.Clockwise;
                figure.Segments.Add(arc);
                figure.Segments.Add(new LineSegment(new Point(centerX, centerY), true));

                geometry.Figures.Add(figure);
                path.Data = geometry;
                DefectsPieCanvas.Children.Add(path);

                var legendItem = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(10, 0, 10, 0) };
                legendItem.Children.Add(new Rectangle { Width = 20, Height = 20, Fill = new SolidColorBrush(color), Margin = new Thickness(0, 0, 5, 0) });
                legendItem.Children.Add(new TextBlock { Text = $"{data[i].Name} ({data[i].Value})", VerticalAlignment = VerticalAlignment.Center });
                DefectsLegend.Children.Add(legendItem);

                startAngle = endAngle;
            }
        }

        private void DrawRepairsBarChart()
        {
            var data = (from r in dbContext.Repairs
                        join o in dbContext.Objects on r.object_id equals o.object_id
                        group r by o.address into g
                        select new { Name = g.Key, Value = g.Sum(x => x.cost) ?? 0 })
                        .OrderByDescending(x => x.Value)
                        .Take(10)
                        .ToList();

            if (data.Count == 0) return;

            double maxValue = (double)data.Max(x => x.Value);
            if (maxValue == 0) maxValue = 1;

            double width = 800 / data.Count - 20;
            if (width < 30) width = 30;
            double left = 50;
            double chartHeight = 320;

            RepairsBarCanvas.Children.Clear();
            RepairsLegend.Children.Clear();

            for (int i = 0; i < data.Count; i++)
            {
                double height = ((double)data[i].Value / maxValue) * chartHeight;
                if (height < 10) height = 10;

                var rect = new Rectangle
                {
                    Width = width,
                    Height = height,
                    Fill = new SolidColorBrush(Colors.SteelBlue),
                    Stroke = Brushes.Black,
                    StrokeThickness = 1
                };
                Canvas.SetLeft(rect, left);
                Canvas.SetTop(rect, chartHeight - height);
                RepairsBarCanvas.Children.Add(rect);

                var text = new TextBlock
                {
                    Text = data[i].Value.ToString("N0"),
                    FontSize = 10,
                    FontWeight = FontWeights.Bold,
                    Foreground = Brushes.Black
                };
                Canvas.SetLeft(text, left + width / 2 - 20);
                Canvas.SetTop(text, chartHeight - height - 25);
                RepairsBarCanvas.Children.Add(text);

                var label = new TextBlock
                {
                    Text = data[i].Name.Length > 20 ? data[i].Name.Substring(0, 17) + "..." : data[i].Name,
                    FontSize = 8,
                    TextWrapping = TextWrapping.Wrap,
                    Width = width,
                    TextAlignment = TextAlignment.Center
                };
                Canvas.SetLeft(label, left);
                Canvas.SetTop(label, chartHeight + 10);
                RepairsBarCanvas.Children.Add(label);

                left += width + 15;
            }

            var totalText = new TextBlock
            {
                Text = $"Общая стоимость ремонтов: {data.Sum(x => x.Value):N2} ₽",
                FontSize = 13,
                FontWeight = FontWeights.Bold,
                Foreground = Brushes.DarkGreen
            };
            RepairsLegend.Children.Add(totalText);
        }

        private Point GetArcPoint(double cx, double cy, double r, double angle)
        {
            double rad = angle * Math.PI / 180;
            return new Point(cx + r * Math.Cos(rad), cy + r * Math.Sin(rad));
        }

        // Экспорт диаграммы в PNG
        private void BtnExportChartImage_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var tabControl = MainTabControl;
                if (tabControl != null)
                {
                    var selectedTab = tabControl.SelectedItem as TabItem;
                    if (selectedTab != null)
                    {
                        string tabHeader = selectedTab.Header.ToString();
                        Canvas chartCanvas = null;
                        string chartName = "";
                        string chartTitle = "";

                        if (tabHeader.Contains("Статусы"))
                        {
                            chartCanvas = StatusPieCanvas;
                            chartName = "Статусы_помещений";
                            chartTitle = "Распределение объектов по статусам";
                        }
                        else if (tabHeader.Contains("Категории"))
                        {
                            chartCanvas = CategoryBarCanvas;
                            chartName = "Категории_объектов";
                            chartTitle = "Количество объектов по категориям";
                        }
                        else if (tabHeader.Contains("Дефекты"))
                        {
                            chartCanvas = DefectsPieCanvas;
                            chartName = "Дефекты";
                            chartTitle = "Распределение дефектов по критичности";
                        }
                        else if (tabHeader.Contains("Ремонты"))
                        {
                            chartCanvas = RepairsBarCanvas;
                            chartName = "Ремонты";
                            chartTitle = "Стоимость ремонтов по объектам";
                        }
                        else
                        {
                            MessageBox.Show("Выберите вкладку с диаграммой!", "Внимание");
                            return;
                        }

                        if (chartCanvas != null)
                        {
                            ExportCanvasToImage(chartCanvas, chartName, chartTitle);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка экспорта: {ex.Message}", "Ошибка");
            }
        }

        // Экспорт Canvas в PNG
        // Экспорт Canvas в PNG
        private void ExportCanvasToImage(Canvas canvas, string name, string title)
        {
            try
            {
                var saveDialog = new SaveFileDialog
                {
                    Filter = "PNG Image (*.png)|*.png",
                    DefaultExt = "png",
                    FileName = $"{name}_{DateTime.Now:yyyyMMdd_HHmmss}"
                };

                if (saveDialog.ShowDialog() == true)
                {
                    // Создаём КОПИЮ Canvas, а не используем оригинал
                    var clonedCanvas = CloneCanvas(canvas);

                    // Создаём контейнер
                    var grid = new Grid();
                    grid.Width = 900;
                    grid.Height = 600;
                    grid.Background = Brushes.White;

                    grid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
                    grid.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
                    grid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });

                    // Заголовок
                    var titleBlock = new TextBlock
                    {
                        Text = title,
                        FontSize = 18,
                        FontWeight = FontWeights.Bold,
                        Foreground = Brushes.Black,
                        TextAlignment = TextAlignment.Center,
                        Margin = new Thickness(0, 20, 0, 10)
                    };
                    Grid.SetRow(titleBlock, 0);
                    grid.Children.Add(titleBlock);

                    // Диаграмма (используем КОПИЮ)
                    var chartBorder = new Border
                    {
                        Margin = new Thickness(30),
                        Child = clonedCanvas
                    };
                    Grid.SetRow(chartBorder, 1);
                    grid.Children.Add(chartBorder);

                    // Дата
                    var dateBlock = new TextBlock
                    {
                        Text = $"ООО \"Мерисса\" | {DateTime.Now:dd.MM.yyyy HH:mm}",
                        FontSize = 11,
                        Foreground = Brushes.Gray,
                        TextAlignment = TextAlignment.Center,
                        Margin = new Thickness(0, 0, 0, 15)
                    };
                    Grid.SetRow(dateBlock, 2);
                    grid.Children.Add(dateBlock);

                    // Рендеринг
                    grid.Measure(new Size(900, 600));
                    grid.Arrange(new Rect(0, 0, 900, 600));
                    grid.UpdateLayout();

                    var renderBitmap = new RenderTargetBitmap(900, 600, 96, 96, PixelFormats.Pbgra32);
                    renderBitmap.Render(grid);

                    var encoder = new PngBitmapEncoder();
                    encoder.Frames.Add(BitmapFrame.Create(renderBitmap));

                    using (var fileStream = new FileStream(saveDialog.FileName, FileMode.Create))
                    {
                        encoder.Save(fileStream);
                    }

                    MessageBox.Show($"Диаграмма сохранена!\n{saveDialog.FileName}", "Успех");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка сохранения: {ex.Message}", "Ошибка");
            }
        }

        // Метод для создания КОПИИ Canvas
        private Canvas CloneCanvas(Canvas original)
        {
            var clone = new Canvas
            {
                Width = original.Width,
                Height = original.Height,
                Background = original.Background
            };

            // Копируем все элементы Canvas
            foreach (var child in original.Children)
            {
                if (child is Rectangle rect)
                {
                    var newRect = new Rectangle
                    {
                        Width = rect.Width,
                        Height = rect.Height,
                        Fill = rect.Fill,
                        Stroke = rect.Stroke,
                        StrokeThickness = rect.StrokeThickness,
                        RadiusX = rect.RadiusX,
                        RadiusY = rect.RadiusY
                    };
                    Canvas.SetLeft(newRect, Canvas.GetLeft(rect));
                    Canvas.SetTop(newRect, Canvas.GetTop(rect));
                    clone.Children.Add(newRect);
                }
                else if (child is TextBlock text)
                {
                    var newText = new TextBlock
                    {
                        Text = text.Text,
                        FontSize = text.FontSize,
                        FontWeight = text.FontWeight,
                        Foreground = text.Foreground,
                        TextAlignment = text.TextAlignment,
                        Width = text.Width,
                        TextWrapping = text.TextWrapping
                    };
                    Canvas.SetLeft(newText, Canvas.GetLeft(text));
                    Canvas.SetTop(newText, Canvas.GetTop(text));
                    clone.Children.Add(newText);
                }
                else if (child is System.Windows.Shapes.Path path)
                {
                    var newPath = new System.Windows.Shapes.Path
                    {
                        Fill = path.Fill,
                        Stroke = path.Stroke,
                        StrokeThickness = path.StrokeThickness,
                        Data = path.Data
                    };
                    clone.Children.Add(newPath);
                }
                else if (child is System.Windows.Shapes.Line line)
                {
                    var newLine = new System.Windows.Shapes.Line
                    {
                        X1 = line.X1,
                        Y1 = line.Y1,
                        X2 = line.X2,
                        Y2 = line.Y2,
                        Stroke = line.Stroke,
                        StrokeThickness = line.StrokeThickness
                    };
                    clone.Children.Add(newLine);
                }
                else if (child is System.Windows.Shapes.Ellipse ellipse)
                {
                    var newEllipse = new System.Windows.Shapes.Ellipse
                    {
                        Width = ellipse.Width,
                        Height = ellipse.Height,
                        Fill = ellipse.Fill,
                        Stroke = ellipse.Stroke,
                        StrokeThickness = ellipse.StrokeThickness
                    };
                    Canvas.SetLeft(newEllipse, Canvas.GetLeft(ellipse));
                    Canvas.SetTop(newEllipse, Canvas.GetTop(ellipse));
                    clone.Children.Add(newEllipse);
                }
            }

            return clone;
        }

        private void BtnExport_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var saveDialog = new SaveFileDialog
                {
                    Filter = "Excel files (*.xlsx)|*.xlsx",
                    FileName = $"Статистика_{DateTime.Now:yyyyMMdd_HHmmss}"
                };

                if (saveDialog.ShowDialog() == true)
                {
                    using (var workbook = new XLWorkbook())
                    {
                        var ws1 = workbook.Worksheets.Add("Статусы");
                        var statusData = (System.Collections.IEnumerable)StatusGrid.ItemsSource;
                        ExportToWorksheet(ws1, statusData, new[] { "Статус", "Количество" });

                        var ws2 = workbook.Worksheets.Add("Категории");
                        var categoryData = (System.Collections.IEnumerable)CategoryGrid.ItemsSource;
                        ExportToWorksheet(ws2, categoryData, new[] { "Категория", "Количество" });

                        var ws3 = workbook.Worksheets.Add("Дефекты");
                        var defectData = (System.Collections.IEnumerable)DefectsGrid.ItemsSource;
                        ExportToWorksheet(ws3, defectData, new[] { "Критичность", "Количество" });

                        var ws4 = workbook.Worksheets.Add("Ремонты");
                        var repairData = (System.Collections.IEnumerable)RepairsGrid.ItemsSource;
                        if (repairData != null)
                        {
                            var firstItem = repairData.Cast<object>().FirstOrDefault();
                            if (firstItem != null)
                            {
                                var props = firstItem.GetType().GetProperties();
                                for (int i = 0; i < props.Length; i++)
                                {
                                    ws4.Cell(1, i + 1).Value = props[i].Name;
                                }
                                ws4.Row(1).Style.Font.Bold = true;

                                int row = 2;
                                foreach (var item in repairData)
                                {
                                    for (int i = 0; i < props.Length; i++)
                                    {
                                        var value = props[i].GetValue(item);
                                        ws4.Cell(row, i + 1).Value = value?.ToString() ?? "";
                                    }
                                    row++;
                                }
                                ws4.Columns().AdjustToContents();
                            }
                        }

                        var ws5 = workbook.Worksheets.Add("Общая статистика");
                        var statsData = (System.Collections.IEnumerable)StatsGrid.ItemsSource;
                        ExportToWorksheet(ws5, statsData, new[] { "Показатель", "Значение" });

                        workbook.SaveAs(saveDialog.FileName);
                    }

                    MessageBox.Show("Статистика экспортирована в Excel!", "Успех");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка экспорта: {ex.Message}", "Ошибка");
            }
        }

        private void ExportToWorksheet(IXLWorksheet ws, System.Collections.IEnumerable data, string[] headers)
        {
            ws.Cell(1, 1).Value = headers[0];
            ws.Cell(1, 2).Value = headers[1];
            ws.Row(1).Style.Font.Bold = true;

            int row = 2;
            foreach (var item in data)
            {
                var props = item.GetType().GetProperties();
                ws.Cell(row, 1).Value = props[0].GetValue(item)?.ToString() ?? "";
                ws.Cell(row, 2).Value = props[1].GetValue(item)?.ToString() ?? "";
                row++;
            }
            ws.Columns().AdjustToContents();
        }

        private void BtnPrint_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var printDialog = new PrintDialog();
                if (printDialog.ShowDialog() == true)
                {
                    var printGrid = new Grid();
                    printGrid.Width = printDialog.PrintableAreaWidth;
                    printGrid.Margin = new Thickness(20);
                    printGrid.Background = Brushes.White;

                    var title = new TextBlock
                    {
                        Text = $"Отчёт по недвижимости ООО \"Мерисса\"\nДата: {DateTime.Now:dd.MM.yyyy HH:mm}",
                        FontSize = 18,
                        FontWeight = FontWeights.Bold,
                        TextAlignment = TextAlignment.Center,
                        Margin = new Thickness(0, 0, 0, 20)
                    };
                    printGrid.Children.Add(title);

                    var statsText = new TextBlock
                    {
                        Text = GetStatsText(),
                        FontSize = 12,
                        Margin = new Thickness(0, 0, 0, 20),
                        TextWrapping = TextWrapping.Wrap
                    };
                    printGrid.Children.Add(statsText);

                    printDialog.PrintVisual(printGrid, "Отчёт_по_недвижимости");
                    MessageBox.Show("Отчёт отправлен на печать!", "Успех");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка печати: {ex.Message}", "Ошибка");
            }
        }

        private string GetStatsText()
        {
            var totalObjects = dbContext.Objects.Count();
            var totalDefects = dbContext.Defects.Count();
            var totalRepairs = dbContext.Repairs.Count();
            var totalCost = dbContext.Repairs.Sum(x => x.cost) ?? 0;

            var statusStats = from o in dbContext.Objects
                              group o by o.Statuses.status_name into g
                              select $"{g.Key}: {g.Count()}";

            var categoryStats = from o in dbContext.Objects
                                group o by o.category into g
                                select $"{g.Key}: {g.Count()}";

            return $"ОБЩАЯ СТАТИСТИКА:\n" +
                   $"• Всего объектов: {totalObjects}\n" +
                   $"• Всего дефектов: {totalDefects}\n" +
                   $"• Всего ремонтов: {totalRepairs}\n" +
                   $"• Общая стоимость ремонтов: {totalCost:N2} ₽\n\n" +
                   $"СТАТУСЫ ОБЪЕКТОВ:\n• " + string.Join("\n• ", statusStats) + "\n\n" +
                   $"КАТЕГОРИИ ОБЪЕКТОВ:\n• " + string.Join("\n• ", categoryStats);
        }

        private void BtnClose_Click(object sender, RoutedEventArgs e)
        {
            Close();
        }
    }

    public class StatItem
    {
        public string Name { get; set; }
        public string Value { get; set; }
    }
}