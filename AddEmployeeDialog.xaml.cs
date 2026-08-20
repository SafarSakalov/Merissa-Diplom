using System;
using System.Windows;

namespace Merissa
{
    public partial class AddEmployeeDialog : Window
    {
        private MerissaDataBaseEntities dbContext;

        public AddEmployeeDialog(MerissaDataBaseEntities context)
        {
            InitializeComponent();
            dbContext = context;
        }

        private void BtnSave_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(txtFullName.Text))
                {
                    MessageBox.Show("Введите ФИО сотрудника!", "Ошибка");
                    return;
                }

                var newEmployee = new Employees
                {
                    full_name = txtFullName.Text,
                    position = txtPosition.Text
                };

                dbContext.Employees.Add(newEmployee);
                dbContext.SaveChanges();

                MessageBox.Show("Сотрудник добавлен!", "Успех");
                DialogResult = true;
                Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка: {ex.Message}", "Ошибка");
            }
        }

        private void BtnCancel_Click(object sender, RoutedEventArgs e)
        {
            DialogResult = false;
            Close();
        }
    }
}