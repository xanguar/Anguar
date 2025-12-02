using Anguar.Entidades;
using Anguar.Negocio;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows.Forms;
/*
 * Este programa es software libre: usted puede redistribuirlo y/o modificarlo
 * bajo los términos de la Licencia Pública General de GNU publicada por
 * la Free Software Foundation, ya sea la versión 3 de la Licencia, o
 * (a su elección) cualquier versión posterior.
 *
 * Este programa se distribuye con la esperanza de que sea útil,
 * pero SIN NINGUNA GARANTÍA; incluso sin la garantía implícita de
 * COMERCIALIZACIÓN o IDONEIDAD PARA UN PROPÓSITO PARTICULAR.
 * Consulte la Licencia Pública General de GNU para más detalles.
 *
 * Debería haber recibido una copia de la Licencia Pública General de GNU
 * junto con este programa. En caso contrario, consulte <https://www.gnu.org/licenses/>.
 */

namespace Anguar
{
    public partial class Estadisticas : Form
    {
        //Las estadisticas presentan un resumen de lo ocurrido, asi como tambien mediante analisis se puede demostrar una proyeccion estimativa de sucesos futuros.
        NEstadisticas _NEstadisticas;
        List<EEstadisiticasGlobales> _LGlobales;
        List<EEstadisticasPersonales> _LPersonales;
        EPeriodoA _EPeriodoA;
        List<EPeriodoA> _PeriodosAnuales;
        List<ETrabajador> _ETrabajadores;
        List<TextBox> listaTextBox;
        Match _mresp; 
        EEstadisticasPersonales _EPersonales;
        EUsuario _EUsuario;
        public Estadisticas(List<ETrabajador> listaTrabajador, List<EPeriodoA> listaPeriodosAnuales, EUsuario usuario)
        {
            InitializeComponent();
            _EUsuario = usuario;
            if (_EUsuario.Rol != "Prevencion de Riesgos") { button1.Enabled = false; button4.Enabled = false; }
            _LGlobales = new List<EEstadisiticasGlobales>();
            _ETrabajadores = listaTrabajador;
            _PeriodosAnuales = listaPeriodosAnuales;
            _NEstadisticas = new NEstadisticas();
            _LPersonales = new List<EEstadisticasPersonales>();

            if (usuario.Rol != "Prevencion de Riesgos") 
            {
                button1.Enabled = false; button4.Enabled = false;
            }

            listaTextBox = new List<TextBox>();
            foreach (Control control in groupBox3.Controls)
            {
                if (control is TextBox)
                {
                    listaTextBox.Add(control as TextBox);
                }
            }

            ActualizarListBox();
            
            if (_ETrabajadores.Count > 0) 
            {
                listBox3.DataSource = _ETrabajadores;
                listBox3.DisplayMember = "CUIL";
            }
        }
        public void ActualizarListBox() 
        {
             listBox5.Items.Clear(); listBox6.Items.Clear(); listBox7.Items.Clear();
            foreach (EPeriodoA periodo in _PeriodosAnuales)
            {if (periodo.Activo == true){listBox5.Items.Add(periodo);listBox6.Items.Add(periodo);}else { listBox7.Items.Add(periodo); }}
            listBox7.DisplayMember = "PeriodoAnual";listBox7.Sorted = true;
            listBox5.DisplayMember = "PeriodoAnual";listBox5.Sorted = true;
            listBox6.DisplayMember = "PeriodoAnual";listBox6.Sorted = true;
        }
        //button2_Click === Cargar Estadisticas Globales por periodo anual 
        private void button2_Click(object sender, EventArgs e)
        {
            try
            {
                if (listBox6.SelectedItems.Count == 0) { throw new Exception("Error: se debe seleccionar periodo anual activo y luego hacer click en Cargar"); }
                if (MessageBox.Show($"Atencion: esta por cargar estadisticas globales para periodo anual {(listBox6.SelectedItem as EPeriodoA).PeriodoAnual}" +
                    $"{Environment.NewLine}{Environment.NewLine}¿¿Desea Continuar??{Environment.NewLine}{Environment.NewLine}","Anguar",MessageBoxButtons.YesNo)==DialogResult.Yes) 
                {
                    _LGlobales = _NEstadisticas.ListarTodasGlobales((listBox6.SelectedItem as EPeriodoA).PeriodoAnual);
                    dataGridView1.DataSource = null;dataGridView1.DataSource = _LGlobales; dataGridView1.AlternatingRowsDefaultCellStyle.BackColor = Color.Aquamarine;
                }
            }
            catch (Exception ex) { MessageBox.Show(ex.Message,"Anguar"); }
        }
        //button3_Click === Cargar Estadisticas Personales por periodo anual Revision OK DDMMAAAA:18072025
        private void button3_Click(object sender, EventArgs e)
        {
            try
            {
                if (listBox5.SelectedItems.Count == 0 || listBox3.SelectedItems.Count == 0 ) 
                {throw new Exception("Error: se debe seleccionar un periodo activo y un CUIL de trabajador, luego realizar click en Cargar");}
                if (MessageBox.Show($"Atencion: esta por cargar estadisticas personales de:{Environment.NewLine}{Environment.NewLine}" +
                    $"CUIL Trabajador:  {(listBox3.SelectedItem as ETrabajador).CUIL}{Environment.NewLine}" +
                    $"Periodo Anual:    {(listBox5.SelectedItem as EPeriodoA).PeriodoAnual}{Environment.NewLine}{Environment.NewLine}" +
                    $"¿¿Desea Continuar??{Environment.NewLine}{Environment.NewLine}","Anguar",MessageBoxButtons.YesNo)==DialogResult.Yes) 
                {
                    _EPersonales = _NEstadisticas.ListarPersonalesPorPeriodoAnual((listBox3.SelectedItem as ETrabajador).CUIL,(listBox5.SelectedItem as EPeriodoA).PeriodoAnual);
                    if (_EPersonales != null)
                    {
                        int j = 0;
                        for (int i = 11; i > -1; i--){listaTextBox.ElementAt(j).Text = Convert.ToString(_EPersonales.DiasPerd.ElementAt(i));j++;}
                        for (int i = 11; i > -1; i--){listaTextBox.ElementAt(j).Text = Convert.ToString(_EPersonales.AICI.ElementAt(i));j++;}
                        for (int i = 11; i > -1; i--){listaTextBox.ElementAt(j).Text = Convert.ToString(_EPersonales.AccCTP.ElementAt(i));j++;}
                        for (int i = 11; i > -1; i--){listaTextBox.ElementAt(j).Text = Convert.ToString(_EPersonales.AccSTP.ElementAt(i));j++;}
                        for (int i = 11; i > -1; i--){listaTextBox.ElementAt(j).Text = Convert.ToString(_EPersonales.HsReales.ElementAt(i));j++;}
                        for (int i = 11; i > -1; i--){listaTextBox.ElementAt(j).Text = Convert.ToString(_EPersonales.HsIdeales.ElementAt(i));j++;}
                    }
                    else 
                    {
                        MessageBox.Show($"El trabajador seleccionado => {Environment.NewLine}{Environment.NewLine}" +
                        $"Apellido : {(listBox3.SelectedItem as ETrabajador).Apellido}{Environment.NewLine} " +
                        $"CUIL:      {(listBox3.SelectedItem as ETrabajador).CUIL}{Environment.NewLine}" +
                        $"no contiene estadisticas cargadas en el periodo elegido {(listBox5.SelectedItem as EPeriodoA).PeriodoAnual} {Environment.NewLine}","Anguar");
                    }
                }
            }
            catch (Exception ex) { MessageBox.Show(ex.Message,"Anguar"); }
        }
        //button4_Click === Activar Periodo Anual Revision OK DDMMAAAA:18072025
        private void button4_Click(object sender, EventArgs e)
        {
            try
            {
                if (listBox7.SelectedItems.Count == 0) { throw new Exception("Error: se debe seleccionar un periodo inactivo y luego hacer click en Activar Periodo Anual"); }
                _EPeriodoA = listBox7.SelectedItem as EPeriodoA;
                if (MessageBox.Show($"Atencion: Esta por Activar el Periodo Anual {_EPeriodoA.PeriodoAnual}{Environment.NewLine}{Environment.NewLine}" +
                    $"¿¿Desea Continuar??{Environment.NewLine}{Environment.NewLine}","Anguar",MessageBoxButtons.YesNo)==DialogResult.Yes) 
                {
                    _NEstadisticas.CrearNuevasEstadisticas(_EPeriodoA.PeriodoAnual);
                    _PeriodosAnuales.Find((x)=> x.PeriodoAnual == _EPeriodoA.PeriodoAnual).Activo = true;
                    ActualizarListBox();
                }
            }
            catch (Exception ex) { MessageBox.Show(ex.Message,"Anguar"); }
        }
        //button1_Click === Guardar Estadisticas
        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
                if (listBox5.SelectedItems.Count == 0) { throw new Exception("Error: se debe seleccionar un Periodo Anual Activo para guardar Estadisticas"); }
                foreach (TextBox textBox in listaTextBox) 
                {
                    _mresp = Regex.Match(textBox.Text,"^([0-9])+$");
                    if (!_mresp.Success){throw new Exception($"Error: para Estadisticas unicamente se pueden guardar datos en formato numerico");}
                    if (textBox.Text.Length == 0) { throw new Exception("Error: no se pueden guardar datos vacios o nulos. Todas las cajas de datos deben estar completas o en su defecto con cero"); }
                }
                if (MessageBox.Show($"Atencion: esta por guardar estadisticas para:{Environment.NewLine}{Environment.NewLine}" +
                    $"CUIL Trabajador: {(listBox3.SelectedItem as ETrabajador).CUIL}{Environment.NewLine}" +
                    $"Periodo Anual:   {(listBox5.SelectedItem as EPeriodoA).PeriodoAnual}{Environment.NewLine}{Environment.NewLine}" +
                    $"¿¿Desea Continuar??{Environment.NewLine}{Environment.NewLine}","Anguar",MessageBoxButtons.YesNo)==DialogResult.Yes) 
                {
                    _EPersonales = new EEstadisticasPersonales();
                    _EPersonales.CUIL = (listBox3.SelectedItem as ETrabajador).CUIL;
                    _EPersonales.HsIdeales = new List<int> (12);_EPersonales.HsReales = new List<int> (12);_EPersonales.AccSTP = new List<int> (12);
                    _EPersonales.AccCTP = new List<int> (12);_EPersonales.AICI = new List<int> (12);_EPersonales.DiasPerd = new List<int> (12);
                    int j = 11;
                    for (int i = 0; i < 12; i++ ){_EPersonales.DiasPerd.Insert(i,Convert.ToInt32(listaTextBox.ElementAt(j).Text));j--;}
                    j = 23;
                    for (int i = 0; i < 12; i++){_EPersonales.AICI.Insert(i,Convert.ToInt32(listaTextBox.ElementAt(j).Text));j--;}
                    j = 35;
                    for (int i = 0; i < 12; i++){_EPersonales.AccCTP.Insert(i, Convert.ToInt32(listaTextBox.ElementAt(j).Text));j--;}
                    j = 47;
                    for (int i = 0; i < 12; i++){_EPersonales.AccSTP.Insert(i, Convert.ToInt32(listaTextBox.ElementAt(j).Text));j--;}
                    j = 59;
                    for (int i = 0; i < 12; i++){_EPersonales.HsReales.Insert(i, Convert.ToInt32(listaTextBox.ElementAt(j).Text));j--;}
                    j = 71;
                    for (int i = 0; i < 12; i++){_EPersonales.HsIdeales.Insert(i, Convert.ToInt32(listaTextBox.ElementAt(j).Text));j--;}
                    _NEstadisticas.GuardarEstadisticas(_EPersonales, (listBox5.SelectedItem as EPeriodoA).PeriodoAnual);
                    MessageBox.Show("Termino carga de estadisticas personales","Anguar");
                }
                _LGlobales = _NEstadisticas.ListarTodasGlobales((listBox5.SelectedItem as EPeriodoA).PeriodoAnual);
                dataGridView1.DataSource = null;dataGridView1.DataSource = _LGlobales; dataGridView1.AlternatingRowsDefaultCellStyle.BackColor = Color.Aquamarine;
            }
            catch (Exception ex) { MessageBox.Show(ex.Message,"Anguar"); }
        }
    }
}
