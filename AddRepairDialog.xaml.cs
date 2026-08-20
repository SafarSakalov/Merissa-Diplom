using System;
using System.Linq;
using System.Windows;
using System.Windows.Controls;

namespace Merissa
{
    public partial class AddRepairDialog : Window
    {
        private MerissaDataBaseEntities dbContext;

        public AddRepairDialog(MerissaDataBaseEntities context)
        {
            InitializeComponent();
            dbContext = context;
            LoadData();
            dpStartDate.SelectedDate = DateTime.Now;
        }

        private void LoadData()
        {
            cmbObject.ItemsSource = dbContext.Objects.ToList();
            if (cmbObject.Items.Count > 0) cmbObject.SelectedIndex = 0;
        }

        private void BtnSave_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (cmbObject.SelectedValue == null)
                {
                    MessageBox.Show("Выберите объект!", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                decimal? cost = null;
                if (!string.IsNullOrWhiteSpace(txtCost.Text))
                {
                    if (!decimal.TryParse(txtCost.Text, out decimal c))
                    {
                        MessageBox.Show("Введите корректную стоимость!", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Warning);
                        return;
                    }
                    cost = c;
                }

                var selectedItem = cmbRepairType.SelectedItem as ComboBoxItem;
                string repairType = selectedItem?.Content?.ToString();

                var newRepair = new Repairs
                {
                    object_id = (int)cmbObject.SelectedValue,
                    start_date = dpStartDate.SelectedDate ?? DateTime.Now,
                    end_date = dpEndDate.SelectedDate,
                    repair_type = repairType,
                    description = txtDescription.Text,
                    cost = cost,
                    contractor = txtContractor.Text
                };

                dbContext.Repairs.Add(newRepair);
                dbContext.SaveChanges();

                MessageBox.Show("Ремонт успешно добавлен!", "Успех", MessageBoxButton.OK, MessageBoxImage.Information);
                DialogResult = true;
                Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка: {ex.Message}", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void BtnCancel_Click(object sender, RoutedEventArgs e)
        {
            DialogResult = false;
            Close();
        }
    }
}