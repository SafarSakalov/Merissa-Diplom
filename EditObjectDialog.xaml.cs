using System;
using System.Linq;
using System.Windows;
using System.Windows.Controls;

namespace Merissa
{
    public partial class EditObjectDialog : Window
    {
        private MerissaDataBaseEntities dbContext;
        private int objectId;

        public EditObjectDialog(MerissaDataBaseEntities context, int id)
        {
            InitializeComponent();
            dbContext = context;
            objectId = id;
            LoadStatuses();
            LoadObjectData();
        }

        private void LoadStatuses()
        {
            cmbStatus.ItemsSource = dbContext.Statuses.ToList();
        }

        private void LoadObjectData()
        {
            var obj = dbContext.Objects.Find(objectId);
            if (obj != null)
            {
                txtCadNum.Text = obj.cad_num;
                txtAddress.Text = obj.address;
                txtArea.Text = obj.total_area.ToString();
                txtFloor.Text = obj.floor?.ToString() ?? "";

                // Выбираем категорию
                for (int i = 0; i < cmbCategory.Items.Count; i++)
                {
                    var item = cmbCategory.Items[i] as ComboBoxItem;
                    if (item != null && item.Content.ToString() == obj.category)
                    {
                        cmbCategory.SelectedIndex = i;
                        break;
                    }
                }

                cmbStatus.SelectedValue = obj.status_id;
            }
        }

        private void BtnSave_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(txtCadNum.Text))
                {
                    MessageBox.Show("Введите кадастровый номер!", "Ошибка");
                    return;
                }

                if (string.IsNullOrWhiteSpace(txtAddress.Text))
                {
                    MessageBox.Show("Введите адрес!", "Ошибка");
                    return;
                }

                if (!decimal.TryParse(txtArea.Text, out decimal area))
                {
                    MessageBox.Show("Введите корректную площадь!", "Ошибка");
                    return;
                }

                int? floor = null;
                if (!string.IsNullOrWhiteSpace(txtFloor.Text))
                {
                    floor = int.Parse(txtFloor.Text);
                }

                var selectedCategory = cmbCategory.SelectedItem as ComboBoxItem;
                string category = selectedCategory?.Content?.ToString();

                var obj = dbContext.Objects.Find(objectId);
                if (obj != null)
                {
                    obj.cad_num = txtCadNum.Text;
                    obj.address = txtAddress.Text;
                    obj.total_area = area;
                    obj.floor = floor;
                    obj.category = category;
                    obj.status_id = (int)cmbStatus.SelectedValue;

                    dbContext.SaveChanges();

                    MessageBox.Show("Объект успешно обновлён!", "Успех");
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