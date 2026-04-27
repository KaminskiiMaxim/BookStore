using System;
using System.Data;
using System.Drawing;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace BookStore
{
    public partial class Form1 : Form
    {
        string connectionString = @"Server=DESKTOP-QEGUOIO;Database=BookStoreDB;Trusted_Connection=True;";

        public Form1()
        {
            InitializeComponent();
            ConfigForm();
        }

        private void ConfigForm()
        {
            tabControl1.Appearance = TabAppearance.FlatButtons;
            tabControl1.ItemSize = new Size(0, 1);
            tabControl1.SizeMode = TabSizeMode.Fixed;

            DataGridView[] grids = { dataGridView1, dataGridView2, dataGridView3, dataGridView4 };
            foreach (var grid in grids)
            {
                grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
                grid.AllowUserToAddRows = false;
                grid.ReadOnly = true;
                grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            }
        }

        private void LoadData(string query, DataGridView grid)
        {
            try
            {
                using (SqlConnection con = new SqlConnection(connectionString))
                {
                    con.Open();
                    SqlDataAdapter adapter = new SqlDataAdapter(query, con);
                    DataTable table = new DataTable();
                    adapter.Fill(table);
                    grid.DataSource = table;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Помилка завантаження: " + ex.Message);
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            tabControl1.SelectedIndex = 0;
            textBox1.Clear(); textBox4.Clear(); textBox5.Clear();
            button11_Click(null, null);
        }

        private void button2_Click(object sender, EventArgs e)
        {
            tabControl1.SelectedIndex = 1;
            textBox2.Clear(); textBox6.Clear(); textBox7.Clear();
            button12_Click(null, null);
        }

        private void button3_Click(object sender, EventArgs e)
        {
            tabControl1.SelectedIndex = 2;
            string query = @"SELECT 
                                S.SaleID AS [Номер], Cl.FullName AS [Клієнт], B.Title AS [Книга], 
                                S.SaleDate AS [Дата], S.Quantity AS [Кількість], S.TotalSum AS [Сума]
                             FROM Sales S
                             JOIN Clients Cl ON S.ClientID = Cl.ClientID
                             JOIN Books B ON S.BookID = B.BookID";
            LoadData(query, dataGridView3);
        }

        private void button6_Click(object sender, EventArgs e)
        {
            tabControl1.SelectedIndex = 3;
            textBox3.Clear(); textBox8.Clear(); textBox9.Clear();
            button13_Click(null, null);
        }

        private void button11_Click(object sender, EventArgs e)
        {
            string query = "SELECT ClientID AS [ID], FullName AS [ПІБ], Phone AS [Телефон], Email AS [Пошта] FROM Clients WHERE 1=1";

            if (!string.IsNullOrWhiteSpace(textBox1.Text))
                query += $" AND FullName LIKE N'%{textBox1.Text.Trim()}%'";

            if (!string.IsNullOrWhiteSpace(textBox4.Text))
                query += $" AND Phone LIKE N'%{textBox4.Text.Trim()}%'";

            if (!string.IsNullOrWhiteSpace(textBox5.Text))
                query += $" AND Email LIKE N'%{textBox5.Text.Trim()}%'";

            LoadData(query, dataGridView1);
        }

        private void button4_Click(object sender, EventArgs e)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(textBox1.Text) || string.IsNullOrWhiteSpace(textBox4.Text))
                {
                    MessageBox.Show("Введіть ПІБ та Телефон!");
                    return;
                }
                using (SqlConnection con = new SqlConnection(connectionString))
                {
                    con.Open();
                    string query = "INSERT INTO Clients (FullName, Phone, Email) VALUES (@Name, @Phone, @Email)";
                    SqlCommand cmd = new SqlCommand(query, con);
                    cmd.Parameters.AddWithValue("@Name", textBox1.Text);
                    cmd.Parameters.AddWithValue("@Phone", textBox4.Text);
                    cmd.Parameters.AddWithValue("@Email", textBox5.Text);
                    cmd.ExecuteNonQuery();
                }
                MessageBox.Show("Додано!");
                textBox1.Clear(); textBox4.Clear(); textBox5.Clear();
                button11_Click(null, null);
            }
            catch (Exception ex) { MessageBox.Show("Помилка: " + ex.Message); }
        }

        private void button5_Click(object sender, EventArgs e)
        {
            DeleteRow(dataGridView1, "Clients", "ClientID", () => button11_Click(null, null));
        }

        private void button12_Click(object sender, EventArgs e)
        {
            string query = @"SELECT B.BookID AS [ID], B.Title AS [Назва], B.Author AS [Автор], 
                                    C.CategoryName AS [Категорія], B.Price AS [Ціна], B.StockQuantity AS [Склад]
                             FROM Books B
                             JOIN Categories C ON B.CategoryID = C.CategoryID
                             WHERE 1=1";

            if (!string.IsNullOrWhiteSpace(textBox2.Text))
                query += $" AND B.Title LIKE N'%{textBox2.Text.Trim()}%'";

            if (!string.IsNullOrWhiteSpace(textBox6.Text))
                query += $" AND B.Author LIKE N'%{textBox6.Text.Trim()}%'";

            LoadData(query, dataGridView2);
        }

        private void button7_Click(object sender, EventArgs e)
        {
            try
            {
                using (SqlConnection con = new SqlConnection(connectionString))
                {
                    con.Open();
                    string query = "INSERT INTO Books (Title, Author, CategoryID, Price, StockQuantity) VALUES (@Title, @Author, 1, @Price, 10)";
                    SqlCommand cmd = new SqlCommand(query, con);
                    cmd.Parameters.AddWithValue("@Title", textBox2.Text);
                    cmd.Parameters.AddWithValue("@Author", textBox6.Text);
                    cmd.Parameters.AddWithValue("@Price", Convert.ToDecimal(textBox7.Text.Replace('.', ',')));
                    cmd.ExecuteNonQuery();
                }
                MessageBox.Show("Книга додана!");
                textBox2.Clear(); textBox6.Clear(); textBox7.Clear();
                button12_Click(null, null);
            }
            catch (Exception ex) { MessageBox.Show("Помилка (перевірте ціну): " + ex.Message); }
        }

        private void button8_Click(object sender, EventArgs e)
        {
            DeleteRow(dataGridView2, "Books", "BookID", () => button12_Click(null, null));
        }

        private void button13_Click(object sender, EventArgs e)
        {
            string query = @"SELECT 
                                O.OrderID AS [Номер], 
                                C.FullName AS [Клієнт], 
                                B.Title AS [Книга], 
                                O.Quantity AS [К-ть],
                                O.OrderDate AS [Дата]
                             FROM Orders O
                             JOIN Clients C ON O.ClientID = C.ClientID
                             JOIN Books B ON O.BookID = B.BookID
                             WHERE 1=1";

            if (!string.IsNullOrWhiteSpace(textBox3.Text))
            {
                int id;
                if (int.TryParse(textBox3.Text, out id))
                    query += $" AND O.ClientID = {id}";
                else
                    query += $" AND C.FullName LIKE N'%{textBox3.Text.Trim()}%'";
            }

            if (!string.IsNullOrWhiteSpace(textBox8.Text))
            {
                int id;
                if (int.TryParse(textBox8.Text, out id))
                    query += $" AND O.BookID = {id}";
                else
                    query += $" AND B.Title LIKE N'%{textBox8.Text.Trim()}%'";
            }

            LoadData(query, dataGridView4);
        }

        private void button9_Click(object sender, EventArgs e)
        {
            try
            {
                int clientId = int.Parse(textBox3.Text);
                int bookId = int.Parse(textBox8.Text);
                int qty = int.Parse(textBox9.Text);

                using (SqlConnection con = new SqlConnection(connectionString))
                {
                    con.Open();
                    string query = "INSERT INTO Orders (ClientID, BookID, Quantity) VALUES (@Cl, @Bk, @Qty)";
                    SqlCommand cmd = new SqlCommand(query, con);
                    cmd.Parameters.AddWithValue("@Cl", clientId);
                    cmd.Parameters.AddWithValue("@Bk", bookId);
                    cmd.Parameters.AddWithValue("@Qty", qty);
                    cmd.ExecuteNonQuery();
                }
                MessageBox.Show("Замовлення створено!");
                textBox3.Clear(); textBox8.Clear(); textBox9.Clear();
                button13_Click(null, null);
            }
            catch { MessageBox.Show("Для додавання введіть ID Клієнта (число) та ID Книги (число)!"); }
        }

        private void button10_Click(object sender, EventArgs e)
        {
            DeleteRow(dataGridView4, "Orders", "OrderID", () => button13_Click(null, null));
        }

        private void DeleteRow(DataGridView grid, string tableName, string idCol, Action refresh)
        {
            try
            {
                if (grid.SelectedRows.Count > 0)
                {
                    string id = grid.SelectedRows[0].Cells[0].Value.ToString();
                    if (MessageBox.Show("Видалити запис ID: " + id + "?", "Увага", MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        using (SqlConnection con = new SqlConnection(connectionString))
                        {
                            con.Open();
                            new SqlCommand($"DELETE FROM {tableName} WHERE {idCol} = {id}", con).ExecuteNonQuery();
                        }
                        refresh();
                    }
                }
                else MessageBox.Show("Виберіть рядок!");
            }
            catch (Exception ex) { MessageBox.Show("Помилка видалення: " + ex.Message); }
        }
        private void dataGridView3_CellContentClick(object sender, DataGridViewCellEventArgs e) { }
    }
}