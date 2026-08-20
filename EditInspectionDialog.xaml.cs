using System;
using System.Linq;
using System.Windows;

namespace Merissa
{
    public partial class EditInspectionDialog : Window
    {
        private MerissaDataBaseEntities dbContext;
        private int inspectionId;

        public EditInspectionDialog(MerissaDataBaseEntities context, int id)
        {
            InitializeComponent();
            dbContext = context;
            inspectionId = id;
            LoadData();
            LoadInspectionData();
        }

        private void LoadData()
        {
            cmbObject.ItemsSource = dbContext.Objects.ToList();
            cmbEmployee.ItemsSource = dbContext.Employees.ToList();
        }

        private void LoadInspectionData()
        {
            var insp = dbContext.Inspections.Find(inspectionId);
            if (insp != null)
            {
                cmbObject.SelectedValue = insp.object_id;
                dpDate.SelectedDate = insp.inspection_date;
                cmbEmployee.SelectedValue = insp.employee_id;
                txtConclusion.Text = insp.conclusion;
            }
        }

        private void BtnSave_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var insp = dbContext.Inspections.Find(inspectionId);
                if (insp != null)
                {
                    insp.inspection_date = dpDate.SelectedDate ?? DateTime.Now;
                    insp.employee_id = (int)cmbEmployee.SelectedValue;
                    insp.conclusion = txtConclusion.Text;

                    dbContext.SaveChanges();
                    MessageBox.Show("Осмотр обновлён!", "Успех");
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