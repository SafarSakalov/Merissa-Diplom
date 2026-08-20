using System;
using System.Linq;
using System.Windows;

namespace Merissa
{
    public partial class EditEmployeeDialog : Window
    {
        private MerissaDataBaseEntities dbContext;
        private int employeeId;

        public EditEmployeeDialog(MerissaDataBaseEntities context, int id)
        {
            InitializeComponent();
            dbContext = context;
            employeeId = id;
            LoadEmployeeData();
        }

        private void LoadEmployeeData()
        {
            var emp = dbContext.Employees.Find(employeeId);
            if (emp != null)
            {
                txtFullName.Text = emp.full_name;
                txtPosition.Text = emp.position;
            }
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

                var emp = dbContext.Employees.Find(employeeId);
                if (emp != null)
                {
                    emp.full_name = txtFullName.Text;
                    emp.position = txtPosition.Text;
                    dbContext.SaveChanges();

                    MessageBox.Show("Сотрудник обновлён!", "Успех");
                    DialogResult = true;
                    Close();
                }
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