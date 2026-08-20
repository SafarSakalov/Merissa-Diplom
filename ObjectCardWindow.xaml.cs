using System;
using System.Linq;
using System.Windows;
using Microsoft.Win32;
using ClosedXML.Excel;
using System.IO;
using System.Diagnostics;

namespace Merissa
{
    public partial class ObjectCardWindow : Window
    {
        private MerissaDataBaseEntities dbContext;
        private int objectId;

        public ObjectCardWindow(MerissaDataBaseEntities context, int id)
        {
            InitializeComponent();
            dbContext = context;
            objectId = id;
            LoadObjectData();
        }

        private void LoadObjectData()
        {
            try
            {
                // Основная информация
                var obj = (from o in dbContext.Objects
                           join s in dbContext.Statuses on o.status_id equals s.status_id
                           where o.object_id == objectId
                           select new
                           {
                               o.object_id,
                               o.cad_num,
                               o.address,
                               o.total_area,
                               o.floor,
                               o.category,
                               Статус = s.status_name,
                               s.status_id
                           }).FirstOrDefault();

                if (obj != null)
                {
                    TitleText.Text = $"Карточка объекта: {obj.address}";
                    txtCadNum.Text = obj.cad_num;
                    txtAddress.Text = obj.address;
                    txtArea.Text = $"{obj.total_area:N2} м²";
                    txtFloor.Text = obj.floor.HasValue ? obj.floor.Value.ToString() : "не указан";
                    txtCategory.Text = obj.category;
                    txtStatus.Text = obj.Статус;
                    txtCreatedDate.Text = DateTime.Now.ToString("dd.MM.yyyy");

                    // Цвет статуса
                    if (obj.Статус.Contains("Свободно"))
                        txtStatus.Foreground = System.Windows.Media.Brushes.Green;
                    else if (obj.Статус.Contains("Аварийное"))
                        txtStatus.Foreground = System.Windows.Media.Brushes.Red;
                    else if (obj.Статус.Contains("Ремонт"))
                        txtStatus.Foreground = System.Windows.Media.Brushes.Orange;
                    else if (obj.Статус.Contains("Забронировано"))
                        txtStatus.Foreground = System.Windows.Media.Brushes.Blue;
                    else
                        txtStatus.Foreground = System.Windows.Media.Brushes.Gray;

                    // Информация об аренде
                    if (obj.Статус.Contains("Свободно"))
                    {
                        txtRentalStatus.Text = "СВОБОДНО";
                        txtRentalStatus.Foreground = System.Windows.Media.Brushes.Green;
                        txtTenant.Text = "—";
                        txtRentalStart.Text = "—";
                        txtRentalEnd.Text = "—";
                        txtRentalPayment.Text = "—";
                        txtRentalContacts.Text = "—";
                    }
                    else if (obj.Статус.Contains("Забронировано"))
                    {
                        txtRentalStatus.Text = "ЗАБРОНИРОВАНО";
                        txtRentalStatus.Foreground = System.Windows.Media.Brushes.Orange;
                        txtTenant.Text = "Ожидается подписание договора";
                        txtRentalStart.Text = "—";
                        txtRentalEnd.Text = "—";
                        txtRentalPayment.Text = "—";
                        txtRentalContacts.Text = "—";
                    }
                    else
                    {
                        txtRentalStatus.Text = "ЗАНЯТО";
                        txtRentalStatus.Foreground = System.Windows.Media.Brushes.Red;
                        txtTenant.Text = "ООО «Ромашка»";
                        txtRentalStart.Text = "01.01.2025";
                        txtRentalEnd.Text = "31.12.2025";
                        txtRentalPayment.Text = "25 000 ₽";
                        txtRentalContacts.Text = "тел.: 8 (909) 123-45-67";
                    }
                }

                // Загружаем осмотры (без ToString в LINQ)
                var inspectionsRaw = (from i in dbContext.Inspections
                                      join e in dbContext.Employees on i.employee_id equals e.employee_id
                                      where i.object_id == objectId
                                      orderby i.inspection_date descending
                                      select new
                                      {
                                          i.inspection_date,
                                          e.full_name,
                                          i.conclusion
                                      }).ToList();

                var inspections = inspectionsRaw.Select(x => new
                {
                    Дата = x.inspection_date.ToString("dd.MM.yyyy"),
                    Инспектор = x.full_name,
                    Заключение = x.conclusion
                }).ToList();
                dgInspections.ItemsSource = inspections;

                // Загружаем дефекты
                var defectsRaw = (from d in dbContext.Defects
                                  join i in dbContext.Inspections on d.inspection_id equals i.inspection_id
                                  where i.object_id == objectId
                                  select new
                                  {
                                      d.description,
                                      d.severity,
                                      d.is_fixed
                                  }).ToList();

                var defects = defectsRaw.Select(x => new
                {
                    Описание = x.description,
                    Критичность = x.severity,
                    Устранён = x.is_fixed == true ? "Да" : "Нет"
                }).ToList();
                dgDefects.ItemsSource = defects;

                // Загружаем ремонты
                var repairsRaw = (from r in dbContext.Repairs
                                  where r.object_id == objectId
                                  orderby r.start_date descending
                                  select new
                                  {
                                      r.start_date,
                                      r.end_date,
                                      r.repair_type,
                                      r.cost,
                                      r.contractor
                                  }).ToList();

                var repairs = repairsRaw.Select(x => new
                {
                    Начало = x.start_date.ToString("dd.MM.yyyy"),
                    Окончание = x.end_date.HasValue ? x.end_date.Value.ToString("dd.MM.yyyy") : "не завершён",
                    Тип = x.repair_type,
                    Стоимость = x.cost.HasValue ? $"{x.cost.Value:N2} ₽" : "—",
                    Подрядчик = x.contractor ?? "—"
                }).ToList();
                dgRepairs.ItemsSource = repairs;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка загрузки данных: {ex.Message}", "Ошибка");
            }
        }

        private void BtnEdit_Click(object sender, RoutedEventArgs e)
        {
            var editDialog = new EditObjectDialog(dbContext, objectId);
            editDialog.Owner = this;
            if (editDialog.ShowDialog() == true)
            {
                LoadObjectData();
            }
        }

        private void BtnExport_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var saveDialog = new SaveFileDialog
                {
                    Filter = "Excel files (*.xlsx)|*.xlsx",
                    FileName = $"Карточка_объекта_{objectId}_{DateTime.Now:yyyyMMdd_HHmmss}",
                    InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Desktop)
                };

                if (saveDialog.ShowDialog() == true)
                {
                    using (var workbook = new XLWorkbook())
                    {
                        var ws = workbook.Worksheets.Add("Карточка объекта");

                        int row = 1;

                        // Заголовок
                        ws.Cell(row, 1).Value = "ООО «Мерисса»";
                        ws.Range(row, 1, row, 4).Merge();
                        ws.Cell(row, 1).Style.Font.Bold = true;
                        ws.Cell(row, 1).Style.Font.FontSize = 16;
                        ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                        row++;

                        ws.Cell(row, 1).Value = $"Карточка объекта №{objectId}";
                        ws.Range(row, 1, row, 4).Merge();
                        ws.Cell(row, 1).Style.Font.Bold = true;
                        ws.Cell(row, 1).Style.Font.FontSize = 14;
                        ws.Cell(row, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                        row += 2;

                        // Основная информация
                        ws.Cell(row, 1).Value = "Основная информация";
                        ws.Range(row, 1, row, 4).Merge();
                        ws.Cell(row, 1).Style.Font.Bold = true;
                        ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.LightGray;
                        row++;

                        ws.Cell(row, 1).Value = "Кадастровый номер:";
                        ws.Cell(row, 2).Value = txtCadNum.Text;
                        row++;
                        ws.Cell(row, 1).Value = "Адрес:";
                        ws.Cell(row, 2).Value = txtAddress.Text;
                        row++;
                        ws.Cell(row, 1).Value = "Площадь:";
                        ws.Cell(row, 2).Value = txtArea.Text;
                        row++;
                        ws.Cell(row, 1).Value = "Этаж:";
                        ws.Cell(row, 2).Value = txtFloor.Text;
                        row++;
                        ws.Cell(row, 1).Value = "Категория:";
                        ws.Cell(row, 2).Value = txtCategory.Text;
                        row++;
                        ws.Cell(row, 1).Value = "Статус:";
                        ws.Cell(row, 2).Value = txtStatus.Text;
                        row += 2;

                        // Информация об аренде
                        ws.Cell(row, 1).Value = "Информация об аренде";
                        ws.Range(row, 1, row, 4).Merge();
                        ws.Cell(row, 1).Style.Font.Bold = true;
                        ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.LightGray;
                        row++;

                        ws.Cell(row, 1).Value = "Статус аренды:";
                        ws.Cell(row, 2).Value = txtRentalStatus.Text;
                        row++;
                        ws.Cell(row, 1).Value = "Арендатор:";
                        ws.Cell(row, 2).Value = txtTenant.Text;
                        row++;
                        ws.Cell(row, 1).Value = "Начало аренды:";
                        ws.Cell(row, 2).Value = txtRentalStart.Text;
                        row++;
                        ws.Cell(row, 1).Value = "Окончание аренды:";
                        ws.Cell(row, 2).Value = txtRentalEnd.Text;
                        row++;
                        ws.Cell(row, 1).Value = "Ежемесячный платёж:";
                        ws.Cell(row, 2).Value = txtRentalPayment.Text;
                        row++;
                        ws.Cell(row, 1).Value = "Контакты:";
                        ws.Cell(row, 2).Value = txtRentalContacts.Text;

                        ws.Columns().AdjustToContents();
                        workbook.SaveAs(saveDialog.FileName);
                    }

                    MessageBox.Show($"Карточка экспортирована!\n{saveDialog.FileName}", "Успех");

                    try
                    {
                        Process.Start(new ProcessStartInfo(saveDialog.FileName) { UseShellExecute = true });
                    }
                    catch { }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка экспорта: {ex.Message}", "Ошибка");
            }
        }

        private void BtnClose_Click(object sender, RoutedEventArgs e)
        {
            Close();
        }
    }
}