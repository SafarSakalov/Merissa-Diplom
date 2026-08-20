using System;
using System.Linq;
using System.Windows;
using System.Windows.Controls;

namespace Merissa
{
    public partial class AddObjectDialog : Window
    {
        private MerissaDataBaseEntities dbContext;

        public AddObjectDialog(MerissaDataBaseEntities context)
        {
            InitializeComponent();
            dbContext = context;
            LoadStatuses();
        }

        private void LoadStatuses()
        {
            cmbStatus.ItemsSource = dbContext.Statuses.ToList();
            cmbStatus.SelectedIndex = 0;
        }

        private void BtnSave_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(txtCadNum.Text))
                {
                    MessageBox.Show("Введите кадастровый номер!", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                if (string.IsNullOrWhiteSpace(txtAddress.Text))
                {
                    MessageBox.Show("Введите адрес!", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                if (!decimal.TryParse(txtArea.Text, out decimal area))
                {
                    MessageBox.Show("Введите корректную площадь!", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }

                int? floor = null;
                if (!string.IsNullOrWhiteSpace(txtFloor.Text))
                {
                    floor = int.Parse(txtFloor.Text);
                }

                var selectedCategory = cmbCategory.SelectedItem as ComboBoxItem;
                string category = selectedCategory?.Content?.ToString();

                var newObject = new Objects
                {
                    cad_num = txtCadNum.Text,
                    address = txtAddress.Text,
                    total_area = area,
                    floor = floor,
                    category = category,
                    status_id = (int)cmbStatus.SelectedValue
                };

                dbContext.Objects.Add(newObject);
                dbContext.SaveChanges();

                MessageBox.Show("Объект успешно добавлен!", "Успех", MessageBoxButton.OK, MessageBoxImage.Information);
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