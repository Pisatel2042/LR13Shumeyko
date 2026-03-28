using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;
using LR13Shumeyko.HelperClasses;
using LR13Shumeyko.ModelClasses;
using Microsoft.Office.Interop.Access.Dao;
using Microsoft.Office.Interop.Word;
using Users = LR13Shumeyko.ModelClasses.Users;
using System.Runtime.InteropServices;






namespace LR13Shumeyko
{
    /// <summary>
    /// Логика взаимодействия для MainWindow.xaml
    /// </summary>
    public partial class MainWindow : System.Windows.Window
    {

        private Model1 model;
        private List<LR13Shumeyko.ModelClasses.Users> users;
        private List<LR13Shumeyko.ModelClasses.Auto> autos;

        public MainWindow()
        {
            InitializeComponent();

            model = new Model1();
            users = new List<LR13Shumeyko.ModelClasses.Users>();
            autos = new List<LR13Shumeyko.ModelClasses.Auto>();
        }
        private void ComboLoadData()
        {
            comboBoxUsers.Items.Clear();
           
            users = model.Users.ToList();

            foreach(var item in users)
            {
                comboBoxUsers.Items.Add($"{item.FullName} {item.PSeria} {item.PNumber} ");
            }

            comboBoxAutos.Items.Clear();

            foreach (var item in autos)
            {
                comboBoxUsers.Items.Add($"{item.Model} {item.YearOfRelease.Value.Year} {item.VIN} ");
            }
            comboBoxAutos.SelectedIndex = 0;
            comboBoxUsers.SelectedIndex = 0;

        }

        private void  comboBoxUsers_SelectionChanged(object sender, RoutedEventArgs e )
        {
            autos = users[comboBoxUsers.SelectedIndex].Auto.ToList();
            comboBoxAutos.Items.Clear();

            foreach( var  item in autos)
            {
                comboBoxAutos.Items.Add($"{item.Model} {item.YearOfRelease.Value.Year} {item.VIN}");
            }
        }
        private void Window_Loaded(object sender, RoutedEventArgs e)
        {
            ComboLoadData();
        }
        private void SaveDocument_Click(object sender, RoutedEventArgs e)
        {
            FolderBrowserDialog dialog = new FolderBrowserDialog();

            dialog.Description = "Выберите место для хранения";

            if (System.Windows.Forms.DialogResult.OK == dialog.ShowDialog())
            {
                Users activeUse = users[comboBoxUsers.SelectedIndex];

                Auto activeAuto = activeUse.Auto.ToList()[comboBoxAutos.SelectedIndex];

                CreateDocument( $@"{dialog.SelectedPath}\Купля-продажа-Автомобиля-{activeUse.FullName}.docx",
                    activeUse, activeAuto);
            }
        }

        private void CreateDocument(string directorypath, Users user, Auto auto)
        {
            var today = DateTime.Now.ToShortDateString();

            WordHelper word = new WordHelper("ConstractSale.docx");

            var items = new Dictionary<string, string>
            {
                {"Today", today},
                {"FullName", user.FullName},
                {"DateOfBirth", user.DateOfBirth.Value.ToLongDateString()},
                {"Adress",user.Adress },
                {"PSeria",user.PSeria.ToString()},
                {"PNumber",user.PNumber.ToString()},
                {"PVidan", user.PVidan },


                {"<ModelV>", auto.Model },

                {"<CategoryV>", auto.Category },

                {"<TypeV>", auto.TypeV },

                {"<VIN>", auto.VIN },

                {"<RegistrationMark>", auto.RegistrationMark },
                {"<YearV>", auto.YearOfRelease.Value.Year.ToString() },
                {"<EngineV>", auto.EngineNumber },
                {"<ChassisV>", auto.Chassis },
                {"<BodyworkV>", auto.Bodywork },
                {"<ColorV>", auto.Color },
                {"<SeriaPV>", auto.SeriaPasport },

                {"<NumberPV>", auto.NumbePasport },
                {"<VidanPV>", auto. VidanPasport }

            };
            word.Process(items, directorypath);
        }
    }
}
