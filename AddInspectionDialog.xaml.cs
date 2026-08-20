using System;
using System.Linq;
using System.Windows;
using System.Windows.Controls;

namespace Merissa
{
    public partial class AddInspectionDialog : Window
    {
        private MerissaDataBaseEntities dbContext;

        public AddInspectionDialog(MerissaDataBaseEntities context)
        {
            InitializeComponent();
            dbContext = context;
            LoadData();
            dpDate.SelectedDate = DateTime.Now;
        }

        private void LoadData()
        {
            cmbObject.ItemsSource = dbContext.Objects.ToList();
            cmbEmployee.ItemsSource = dbContext.Employees.ToList();

            if (cmbObject.Items.Count > 0) cmbObject.SelectedIndex = 0;
            if (cmbEmployee.Items.Count > 0) cmbEmployee.SelectedIndex = 0;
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

                if (cmbEmployee.SelectedValue == null)
                {
                    MessageBox.Show("Выберите инспектора!", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                var newInspection = new Inspections
                {
                    object_id = (int)cmbObject.SelectedValue,
                    inspection_date = dpDate.SelectedDate ?? DateTime.Now,
                    employee_id = (int)cmbEmployee.SelectedValue,
                    conclusion = txtConclusion.Text
                };

                dbContext.Inspections.Add(newInspection);
                dbContext.SaveChanges();

                MessageBox.Show("Осмотр успешно добавлен!", "Успех", MessageBoxButton.OK, MessageBoxImage.Information);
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