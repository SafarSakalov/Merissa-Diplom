using System;
using System.Windows;
using System.Windows.Controls;

namespace Merissa
{
    public partial class EditDefectDialog : Window
    {
        private MerissaDataBaseEntities dbContext;
        private int defectId;

        public EditDefectDialog(MerissaDataBaseEntities context, int id)
        {
            InitializeComponent();
            dbContext = context;
            defectId = id;
            LoadDefectData();
        }

        private void LoadDefectData()
        {
            var defect = dbContext.Defects.Find(defectId);
            if (defect != null)
            {
                txtDescription.Text = defect.description;

                // Выбираем критичность
                for (int i = 0; i < cmbSeverity.Items.Count; i++)
                {
                    var item = cmbSeverity.Items[i] as ComboBoxItem;
                    if (item != null && item.Content.ToString() == defect.severity)
                    {
                        cmbSeverity.SelectedIndex = i;
                        break;
                    }
                }

                // Выбираем статус устранения
                cmbIsFixed.SelectedIndex = (defect.is_fixed == true) ? 1 : 0;
            }
        }

        private void BtnSave_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(txtDescription.Text))
                {
                    MessageBox.Show("Введите описание дефекта!", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                var defect = dbContext.Defects.Find(defectId);
                if (defect != null)
                {
                    defect.description = txtDescription.Text;
                    defect.severity = (cmbSeverity.SelectedItem as ComboBoxItem)?.Content.ToString();
                    defect.is_fixed = cmbIsFixed.SelectedIndex == 1;

                    dbContext.SaveChanges();
                    MessageBox.Show("Дефект обновлён!", "Успех", MessageBoxButton.OK, MessageBoxImage.Information);
                    DialogResult = true;
                    Close();
                }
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