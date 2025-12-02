using Anguar.Entidades;
using Anguar.Negocio;
using System;
using System.Collections.Generic;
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
    public partial class ModifTrabajador : Form
    {
        List<ETrabajador> _lista;
        double num;
        bool estado;
        NTrabajador _NTrabajador;
        int numEst;
        public ModifTrabajador(ETrabajador _Etrab, List<ETrabajador> _listaTrabajadores, List<EEstablecimiento> _listaEstablecimientos)
        {
            InitializeComponent();
            listBox1.DataSource = _listaEstablecimientos.FindAll((x) => x.Num_Establecimiento != _Etrab.NumEstablecimiento);
            listBox1.DisplayMember = "Nombre_Establecimiento";
            if (listBox1.Items.Count == 0) 
            {
                radioButton4.Enabled = false; radioButton4.Checked = false; 
                radioButton5.Enabled = false; radioButton5.Checked = true;
            }
            numEst = _Etrab.NumEstablecimiento;
            radioButton5.Text = $"Seleccionar esta opcion para mantener mismo Nombre y Numero de Establecimiento vinculado al Trabajador{Environment.NewLine}" +
                $"Nombre Establecimiento: {_listaEstablecimientos.Find((x) => x.Num_Establecimiento == _Etrab.NumEstablecimiento).Nombre_Establecimiento}{Environment.NewLine}" +
                $"Numero Establecimiento: {_Etrab.NumEstablecimiento}{Environment.NewLine}";
            textBox7.Text = _Etrab.Nombre;
            textBox6.Text = _Etrab.Apellido;
            textBox5.Text = Convert.ToString(_Etrab.CUIL);
            dateTimePicker1.Value = _Etrab.FechaIngreso;
            dateTimePicker2.Value = _Etrab.FechaNacimiento;
            textBox8.Text = _Etrab.NombrePuesto;
            checkBox1.Checked = _Etrab.CredencialART;
            checkBox2.Checked = _Etrab.InduccionIngreso;
            checkBox3.Checked = _Etrab.EntregaDeEPP;
            _lista = _listaTrabajadores;
            num = _Etrab.CUIL;
            estado = _Etrab.Activo;
            _NTrabajador = new NTrabajador();
            _lista.Remove(_Etrab);
        }

        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
                //Validación campos vacios
                if (textBox5.Text.Length == 0 || textBox6.Text.Length == 0 || textBox7.Text.Length == 0 || textBox8.Text.Length == 0)
                {
                    throw new Exception("Error: Se deben completar todos los campos de Nombre, Apellido, CUIL y Nombre Puesto Trabajo");
                }
                //Validación Tipo Puesto de Trabajo
                if (radioButton1.Checked == false && radioButton2.Checked == false && radioButton3.Checked == false)
                {
                    throw new Exception("Error: Se debe especificar Tipo de Puesto de Trabajo");
                }
                //Validación formato Nombre Trabajador
                Match _mresp = Regex.Match(textBox7.Text,
                    "^((?<palabra>[A-Za-z]+)|(?<palabra1>[A-Za-z]+)\\s(?<palabra2>[A-Za-z]+))$");
                if (!_mresp.Success)
                {
                    throw new Exception($"Error: El nombre de Trabajador no corresponde con el formato requerido,{Environment.NewLine}{Environment.NewLine}" +
                        $"Los caracteres permitidos son alfabéticos mayúsculas y minúsculas(A-Z/a-z), y como máximo 2 palabras que en total sumen 20 caracteres(Incluídos los espacios)");
                }
                //Validación formato Apellido Trabajador
                _mresp = Regex.Match(textBox6.Text,
                    "^((?<palabra>[A-Za-z]+)|(?<palabra1>[A-Za-z]+)\\s(?<palabra2>[A-Za-z]+))$");
                if (!_mresp.Success)
                {
                    throw new Exception($"Error: El Apellido de Trabajador no corresponde con el formato requerido,{Environment.NewLine}{Environment.NewLine}" +
                        $"Los caracteres permitidos son alfabéticos mayúsculas y minúsculas(A-Z/a-z), y como máximo 2 palabras que en total sumen 20 caracteres(Incluídos los espacios)");
                }
                //Validación formato número de CUIL Trabajador
                bool _resp = true;
                if (_resp != Regex.IsMatch(textBox5.Text, "^([0-9])+$"))
                {
                    throw new Exception("Error: El Número de CUIL de Trabajador debe ser en formato numerico");
                }
                foreach (ETrabajador _ETrab in _lista)
                {
                    if (_ETrab.CUIL == Convert.ToDouble(textBox5.Text))
                    {
                        throw new Exception("Error: El número de CUIL ingresado ya existe!!! No se pueden dar de alta Trabajadores con el mismo Número de CUIL");
                    }
                }
                //Validación formato nombre puesto de trabajo
                _mresp = Regex.Match(textBox8.Text,
                    "^((?<palabra>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)\\s(?<palabra3>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)\\s(?<palabra3>[A-Za-z0-9]+)\\s(?<palabra4>[A-Za-z0-9]+))$");
                if (!_mresp.Success)
                {
                    throw new Exception($"Error: El Nombre de Puesto de Trabajo no corresponde con el formato requerido{Environment.NewLine}{Environment.NewLine}" +
                        $"Los caracteres permitidos son numerales(0-9), mayúsculas y minúsculas(A-Z/a-z), y como máximo 4 palabras que en total sumen 25 caracteres(Incluídos los espacios)");
                }
                if (radioButton4.Checked == false && radioButton5.Checked == false) 
                { 
                    throw new Exception($"Error: se debe elegir entre alguna de las opciones =>{Environment.NewLine} " +
                    $"Mantener Nombre y Numero de Establecimiento Vinculado al trabajador{Environment.NewLine}" +
                    $"Ingresar nuevo Numero de Establecimiento para el trabajador a modificar"); 
                }
                if (radioButton4.Checked == true) {numEst = (listBox1.SelectedItem as EEstablecimiento).Num_Establecimiento;}
                string tipoPuesto = string.Empty;
                if (radioButton1.Checked == true)
                {
                    tipoPuesto = radioButton1.Text;
                }
                if (radioButton2.Checked == true)
                {
                    tipoPuesto = radioButton2.Text;
                }
                if (radioButton3.Checked == true)
                {
                    tipoPuesto = radioButton3.Text;
                }
                if (MessageBox.Show($"Atención: Está por Guardar las siguientes Modificaciones{Environment.NewLine}{Environment.NewLine}" +
                    $"Nombre:           {textBox7.Text}{Environment.NewLine}" +
                    $"Apellido:         {textBox6.Text}{Environment.NewLine}" +
                    $"CUIL:             {textBox5.Text}{Environment.NewLine}" +
                    $"Fecha Ingreso:    {dateTimePicker1.Text}{Environment.NewLine}" +
                    $"Fecha Nacimiento: {dateTimePicker2.Text}{Environment.NewLine}" +
                    $"Puesto Trabajo:   {textBox8.Text}{Environment.NewLine}" +
                    $"Tipo Puesto:      {tipoPuesto}{Environment.NewLine}" +
                    $"Num Establec:     {numEst}{Environment.NewLine}{Environment.NewLine}" +
                    $"¿¿Desea Continuar??{Environment.NewLine}{Environment.NewLine}","Anguar",MessageBoxButtons.YesNo)==DialogResult.Yes)
                {
                    ETrabajador _ETrabajador = new ETrabajador();
                    _ETrabajador.Nombre = textBox7.Text;
                    _ETrabajador.Apellido = textBox6.Text;
                    _ETrabajador.CUIL = Convert.ToDouble(textBox5.Text);
                    _ETrabajador.FechaIngreso = dateTimePicker1.Value.Date;
                    _ETrabajador.FechaNacimiento = dateTimePicker2.Value.Date;
                    _ETrabajador.NombrePuesto = textBox8.Text;
                    _ETrabajador.TipoPuesto = tipoPuesto;
                    _ETrabajador.NumEstablecimiento = numEst;
                    _ETrabajador.Activo = estado;
                    _ETrabajador.CredencialART = checkBox1.Checked;
                    _ETrabajador.InduccionIngreso = checkBox2.Checked;
                    _ETrabajador.EntregaDeEPP = checkBox3.Checked;
                    _NTrabajador.ModificacionDatosExcel(num,_ETrabajador);
                    MessageBox.Show($"{Environment.NewLine}{Environment.NewLine}!!!!Modificaciones Guardadas con EXITO!!!!{Environment.NewLine}{Environment.NewLine}", "Anguar");
                    this.Close();
                }
            } catch (Exception ex) { MessageBox.Show(ex.Message,"Anguar"); }
        }
    }
}
