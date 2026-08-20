using System;
using System.Linq;
using System.Windows;
using System.Windows.Controls;

namespace Merissa
{
    public partial class EditRepairDialog : Window
    {
        private MerissaDataBaseEntities dbContext;
        private int repairId;

        public EditRepairDialog(MerissaDataBaseEntities context, int id)
        {
            InitializeComponent();
            dbContext = context;
            repairId = id;
            LoadData();
            LoadRepairData();
        }

        private void LoadData()
        {
            cmbObject.ItemsSource = dbContext.Objects.ToList();
        }

        private void LoadRepairData()
        {
            var rep = dbContext.Repairs.Find(repairId);
            if (rep != null)
            {
                cmbObject.SelectedValue = rep.object_id;
                dpStartDate.SelectedDate = rep.start_date;
                dpEndDate.SelectedDate = rep.end_date;
                txtDescription.Text = rep.description;
                txtCost.Text = rep.cost?.ToString() ?? "";
                txtContractor.Text = rep.contractor;

                // Выбираем тип ремонта
                for (int i = 0; i < cmbRepairType.Items.Count; i++)
                {
                    var item = cmbRepairType.Items[i] as ComboBoxItem;
                    if (item != null && item.Content.ToString() == rep.repair_type)
                    {
                        cmbRepairType.SelectedIndex = i;
                        break;
                    }
                }
            }
        }

        private void BtnSave_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var rep = dbContext.Repairs.Find(repairId);
                if (rep != null)
                {
                    decimal? cost = null;
                    if (!string.IsNullOrWhiteSpace(txtCost.Text))
                    {
                        if (decimal.TryParse(txtCost.Text, out decimal c))
                            cost = c;
                    }

                    var selectedItem = cmbRepairType.SelectedItem as ComboBoxItem;
                    string repairType = selectedItem?.Content?.ToString();

                    rep.start_date = dpStartDate.SelectedDate ?? DateTime.Now;
                    rep.end_date = dpEndDate.SelectedDate;
                    rep.repair_type = repairType;
                    rep.description = txtDescription.Text;
                    rep.cost = cost;
                    rep.contractor = txtContractor.Text;

                    dbContext.SaveChanges();
                    MessageBox.Show("Ремонт обновлён!", "Успех");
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