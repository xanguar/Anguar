using Anguar.Entidades;
using Anguar.Negocio;
using System;
using System.Collections.Generic;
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
    public partial class ModifEstab : Form
    {
        List<EEstablecimiento> lista;
        int num;
        //bool estado;
        NEstablecimiento _NEstablecimiento;
        NTrabajador _NTrabajador;
        string auxNombreEst;
        
        public ModifEstab(EEstablecimiento _est,List<EEstablecimiento> listaEstablecimientos)
        {
            InitializeComponent();
            auxNombreEst = _est.Nombre_Establecimiento;
            textBox2.Text = _est.Nombre_Establecimiento;
            textBox3.Text = Convert.ToString(_est.Num_Establecimiento);
            textBox1.Text = _est.Direccion;
            textBox4.Text = _est.Actividad_Principal;
            dateTimePicker3.Value = _est.VigenciaRGRL;
            dateTimePicker4.Value = _est.VigenciaRAR;
            dateTimePicker5.Value = _est.VigenciaPAT;
            dateTimePicker6.Value = _est.VigenciaErgonomia;
            dateTimePicker7.Value = _est.VigenciaIluminacion;
            dateTimePicker8.Value = _est.VigenciaRuido;
            dateTimePicker9.Value = _est.VigenciaCargaFuego;
            lista = listaEstablecimientos;
            num = _est.Num_Establecimiento;
            //estado = _est.Activo;
            _NEstablecimiento = new NEstablecimiento();
            lista.Remove(_est);
        }
        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
                if (textBox1.Text.Length == 0 || textBox2.Text.Length == 0 || textBox3.Text.Length == 0 || textBox4.Text.Length == 0)
                {
                    throw new Exception("Error: Se deben completar todos los campos Nombre, Numero, Direccion y Actividada de Establecimiento para Guardar Modificaciones");
                }
                //Validacion formato nombre establecimiento
                Match _mresp = Regex.Match(textBox2.Text,
                    "^((?<palabra>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)\\s(?<palabra3>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)\\s(?<palabra3>[A-Za-z0-9]+)\\s(?<palabra4>[A-Za-z0-9]+))$");
                if (!_mresp.Success)
                {
                    throw new Exception($"El nombre de Establecimiento no corresponde con el formato requerido,{Environment.NewLine}{Environment.NewLine}" +
                        $"Los caracteres permitidos son numerales (0-9), mayúsculas y minúsculas(A-Z/a-z), y como máximo 4 palabras que en total sumen 20 caracteres(Incluídos los espacios)");
                }
                //Validación formato número de establecimiento
                bool _resp = true;
                if (_resp != Regex.IsMatch(textBox3.Text, "^([0-9])+$"))
                {
                    throw new Exception("El Número de Establecimiento debe ser numerico(1-999)");
                }
                foreach (EEstablecimiento establ in lista)
                {
                    if (establ.Num_Establecimiento == Convert.ToInt32(textBox3.Text))
                    {
                        throw new Exception("Error: El número de establecimiento ingresado ya existe. No se pueden cargar números de establecimientos iguales");
                    }
                }
                //Validación formato dirección de establecimiento
                _mresp = Regex.Match(textBox1.Text,
                    "^((?<palabra>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)\\s(?<palabra3>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)\\s(?<palabra3>[A-Za-z0-9]+)\\s(?<palabra4>[A-Za-z0-9]+))$");
                if (!_mresp.Success)
                {
                    throw new Exception($"La Dirección de Establecimiento no corresponde con el formato requerido{Environment.NewLine}{Environment.NewLine}" +
                        $"Los caracteres permitidos son numerales(0-9), mayúsculas y minúsculas(A-Z/a-z), y como máximo 4 palabras que en total sumen 20 caracteres(Incluídos los espacios)");
                }
                //Validación formato actividad principal de establecimiento
                _mresp = Regex.Match(textBox4.Text,
                    "^((?<palabra>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)\\s(?<palabra3>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)\\s(?<palabra3>[A-Za-z0-9]+)\\s(?<palabra4>[A-Za-z0-9]+))$");
                if (!_mresp.Success)
                {
                    throw new Exception($"La actividad principal de Establecimiento no corresponde con el formato requerido{Environment.NewLine}{Environment.NewLine}" +
                        $"Los caracteres permitidos son numerales(0-9), mayúsculas y minúsculas(A-Z/a-z), y como máximo 4 palabras que en total sumen 20 caracteres(Incluídos los espacios)");
                }
                if (MessageBox.Show($"Atención: Está por Guardar las siguientes Modificaciones{Environment.NewLine}{Environment.NewLine}" +
                    $"Nombre:    {textBox2.Text}{Environment.NewLine}" +
                    $"Número:    {textBox3.Text}{Environment.NewLine}" +
                    $"Dirección: {textBox1.Text}{Environment.NewLine}" +
                    $"Actividad: {textBox4.Text}{Environment.NewLine}{Environment.NewLine}" +
                    $"¿¿Desea Continuar??{Environment.NewLine}{Environment.NewLine}","Anguar",MessageBoxButtons.YesNo)==DialogResult.Yes)
                {
                    EEstablecimiento est = new EEstablecimiento();
                    est.Nombre_Establecimiento = textBox2.Text;
                    est.Num_Establecimiento = Convert.ToInt32(textBox3.Text);
                    est.Direccion = textBox1.Text;
                    est.Actividad_Principal = textBox4.Text;
                    est.VigenciaRGRL = dateTimePicker3.Value.Date;
                    est.VigenciaRAR = dateTimePicker4.Value.Date;
                    est.VigenciaPAT = dateTimePicker5.Value.Date;
                    est.VigenciaErgonomia = dateTimePicker6.Value.Date;
                    est.VigenciaIluminacion = dateTimePicker7.Value.Date;
                    est.VigenciaRuido = dateTimePicker8.Value.Date;
                    est.VigenciaCargaFuego = dateTimePicker9.Value.Date;
                    //est.Activo = estado;
                    _NEstablecimiento.ModificacionDatosExcel(num,est,auxNombreEst);
                    if (num != est.Num_Establecimiento) 
                    {
                        _NTrabajador = new NTrabajador();
                        _NTrabajador.ModificacionDatosExcelNumEst(num, est.Num_Establecimiento);
                    }
                    MessageBox.Show($"{Environment.NewLine}{Environment.NewLine}!!!!Modificaciones Guardadas con EXITO!!!!{Environment.NewLine}{Environment.NewLine}" ,"Anguar");
                    this.Close();
                }
            }
            catch (Exception ex) { MessageBox.Show(ex.Message,"Anguar"); }
        }
    }
}
