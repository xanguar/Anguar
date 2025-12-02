using Anguar.Entidades;
using Anguar.Negocio;
using System;
using System.Collections.Generic;
using System.Data;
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
    public partial class EstablecTrabaj : Form
    {
        EEstablecimiento _EEstablecimiento;
        NEstablecimiento _NEstablecimiento;
        List<EEstablecimiento> _listaEstablecimientos;
        ETrabajador _ETrabajador;
        NTrabajador _NTrabajador;
        List<ETrabajador> _listaTrabajadores;
        
        public EstablecTrabaj(EUsuario usuario)
        {
            InitializeComponent();
            _NEstablecimiento = new NEstablecimiento();
            _NTrabajador = new NTrabajador();
            _EEstablecimiento = new EEstablecimiento();
            _ETrabajador= new ETrabajador();
            MostrarEstablecimientos();
            MostrarTrabajadores();

            if (usuario.Rol != "Prevencion de Riesgos")
            {
                button1.Enabled = false; button2.Enabled = false; button3.Enabled = false; button4.Enabled = false; button5.Enabled = false;
                button6.Enabled = false; button7.Enabled = false; button8.Enabled = false; button9.Enabled = false; button10.Enabled = false;
            }
        }
        //MostrarEstablecimientos (ultima revision ok DDMMAAAA05062025:DDMMAAAA08072025)
        public void MostrarEstablecimientos()
        {
            dataGridView1.DataSource = null;
            _listaEstablecimientos = null;
            _listaEstablecimientos = _NEstablecimiento.ListarTodosExcel();
            var _listaE = from Es in _listaEstablecimientos orderby Es.Num_Establecimiento,Es.Activo ascending select Es;
            _listaEstablecimientos = _listaE.ToList();
            dataGridView1.DataSource = _listaEstablecimientos;
            dataGridView1.AlternatingRowsDefaultCellStyle.BackColor = Color.Aquamarine;
        }
        //MostrarTrabajadores (ultima revision ok DDMMAAAA05062025:DDMMAAAA08072025)
        public void MostrarTrabajadores()
        {
            dataGridView2.DataSource = null;
            _listaTrabajadores = null;
            _listaTrabajadores = _NTrabajador.ListarTodosExcel();
            var _listaT = from Tr in _listaTrabajadores orderby Tr.CUIL,Tr.Activo ascending select Tr;
            _listaTrabajadores= _listaT.ToList();
            dataGridView2.DataSource = _listaTrabajadores;
            dataGridView2.AlternatingRowsDefaultCellStyle.BackColor = Color.Aquamarine;
        }
        //button1_Click: Alta Establecimiento (ultima revision ok DDMMAAAA05062025:DDMMAAAA01072025:DDMMAAAA08072025)
        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
                //Validación campos vacios
                //***********************************************************************************************************************************************************
                if (textBox1.Text.Length == 0 || textBox2.Text.Length == 0 || textBox3.Text.Length == 0 || textBox4.Text.Length == 0)
                {
                    throw new Exception("Error: se deben completar todos los campos Nombre, Numero, Direccion y Actividad de Establecimiento");
                }
                //Validación formato Nombre Establecimiento
                //***********************************************************************************************************************************************************
                Match _mresp = Regex.Match(textBox2.Text,
                    "^((?<palabra>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)\\s(?<palabra3>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)\\s(?<palabra3>[A-Za-z0-9]+)\\s(?<palabra4>[A-Za-z0-9]+))$");
                if (!_mresp.Success)
                {
                    throw new Exception($"Error: El nombre de Establecimiento no corresponde con el formato requerido,{Environment.NewLine}{Environment.NewLine}" +
                        $"Los caracteres permitidos son numerales (0-9), mayúsculas y minúsculas(A-Z/a-z), y como máximo 4 palabras que en total sumen 20 caracteres(Incluídos los espacios)");
                }
                //Validación formato número de establecimiento
                //***********************************************************************************************************************************************************
                bool _resp = true;
                if (_resp != Regex.IsMatch(textBox3.Text, "^([0-9])+$"))
                {
                    throw new Exception("Error: El Número de Establecimiento debe ser numerico");
                }
                foreach (EEstablecimiento _est in _listaEstablecimientos)
                {
                    if (_est.Num_Establecimiento == Convert.ToInt32(textBox3.Text))
                    {
                        throw new Exception("Error: el número de Establecimiento ingresado ya existe!!! No se pueden dar de alta Establecimientos con Números Iguales!!!!");
                    }
                }
                //Validación formato dirección de establecimiento
                //***********************************************************************************************************************************************************
                _mresp = Regex.Match(textBox1.Text,
                    "^((?<palabra>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)\\s(?<palabra3>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)\\s(?<palabra3>[A-Za-z0-9]+)\\s(?<palabra4>[A-Za-z0-9]+))$");
                if (!_mresp.Success)
                {
                    throw new Exception($"Error: La Dirección de Establecimiento no corresponde con el formato requerido{Environment.NewLine}{Environment.NewLine}" +
                        $"Los caracteres permitidos son numerales(0-9), mayúsculas y minúsculas(A-Z/a-z), y como máximo 4 palabras que en total sumen 20 caracteres(Incluídos los espacios)");
                }
                //Validación formato actividad principal de establecimiento
                //***********************************************************************************************************************************************************
                _mresp = Regex.Match(textBox4.Text,
                    "^((?<palabra>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)\\s(?<palabra3>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)\\s(?<palabra3>[A-Za-z0-9]+)\\s(?<palabra4>[A-Za-z0-9]+))$");
                if (!_mresp.Success)
                {
                    throw new Exception($"Error: La actividad principal de Establecimiento no corresponde con el formato requerido{Environment.NewLine}{Environment.NewLine}" +
                        $"Los caracteres permitidos son numerales(0-9), mayúsculas y minúsculas(A-Z/a-z), y como máximo 4 palabras que en total sumen 20 caracteres(Incluídos los espacios)");
                }
                //Mensaje para consultar la aceptación del alta de establecimiento
                //***********************************************************************************************************************************************************
                if (MessageBox.Show($"Atención: Está por realizar Alta de Establecimiento{Environment.NewLine}{Environment.NewLine}" +
                    $"Nombre:       {textBox2.Text}{Environment.NewLine}" +
                    $"Número:       {textBox3.Text}{Environment.NewLine}" +
                    $"Dirección:    {textBox1.Text}{Environment.NewLine}" +
                    $"Actividad:    {textBox4.Text}{Environment.NewLine}{Environment.NewLine}" +
                    $"¿¿Desea Continuar??{Environment.NewLine}{Environment.NewLine}", "Anguar", MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    _EEstablecimiento.Nombre_Establecimiento = textBox2.Text;
                    _EEstablecimiento.Num_Establecimiento = Convert.ToInt32(textBox3.Text);
                    _EEstablecimiento.Direccion = textBox1.Text;
                    _EEstablecimiento.Actividad_Principal = textBox4.Text;
                    _EEstablecimiento.Activo = true;
                    _EEstablecimiento.VigenciaRGRL = dateTimePicker3.Value.Date;
                    _EEstablecimiento.VigenciaRAR = dateTimePicker4.Value.Date;
                    _EEstablecimiento.VigenciaPAT = dateTimePicker5.Value.Date;
                    _EEstablecimiento.VigenciaErgonomia = dateTimePicker6.Value.Date;
                    _EEstablecimiento.VigenciaIluminacion = dateTimePicker7.Value.Date;
                    _EEstablecimiento.VigenciaRuido = dateTimePicker8.Value.Date;
                    _EEstablecimiento.VigenciaCargaFuego = dateTimePicker9.Value.Date;
                    _EEstablecimiento.CantTrabajadores = 0;
                    _EEstablecimiento.CantTrabajos = 0;
                    _NEstablecimiento.GuardarExcel(_EEstablecimiento);
                    textBox1.Clear(); textBox2.Clear(); textBox3.Clear(); textBox4.Clear();
                    MessageBox.Show($"El Alta de Establecimiento {_EEstablecimiento.Nombre_Establecimiento.ToUpper()} se realizó correctamente" +
                        $"{Environment.NewLine}{Environment.NewLine}","Anguar");
                    MostrarEstablecimientos();
                }
            }
            catch (Exception ex) { MessageBox.Show(ex.Message,"Anguar"); }
        }
        //button6_Click: Alta Trabajador (ultima revision ok DDMMAAAA14072025:DDMMAAAA014072025)
        private void button6_Click(object sender, EventArgs e)
        {
            try
            {
                //Validación campos vacios
                if (textBox5.Text.Length == 0 || textBox6.Text.Length == 0 || textBox7.Text.Length == 0 || textBox8.Text.Length == 0 || dataGridView1.SelectedRows.Count == 0)
                {
                    throw new Exception("Error: Se deben completar todos los campos y seleccionar en grilla de Establecimientos a cual se vincula el Trabajador, luego hacer click en boton Alta Trabajador");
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
                //Validació formato Apellido Trabajador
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
                foreach (ETrabajador _ETrab in _listaTrabajadores)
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
                string tipoPuesto = radioButton2.Text;
                if (radioButton1.Checked == true) 
                {
                    tipoPuesto = radioButton1.Text;
                }
                if (radioButton3.Checked == true)
                {
                    tipoPuesto = radioButton3.Text;
                }
                _EEstablecimiento = dataGridView1.SelectedRows[0].DataBoundItem as EEstablecimiento;
                if (MessageBox.Show($"Atención: En el Establecimiento {_EEstablecimiento.Nombre_Establecimiento} se esta por realizar Alta y Vinculacion de Trabajador{Environment.NewLine}{Environment.NewLine}" +
                    $"Nombre:           {textBox7.Text}{Environment.NewLine}" +
                    $"Apellido:         {textBox6.Text}{Environment.NewLine}" +
                    $"Núm CUIL:         {textBox5.Text}{Environment.NewLine}" +
                    $"Fecha Nacimiento: {dateTimePicker2.Text}{Environment.NewLine}" +
                    $"Fecha Ingreso:    {dateTimePicker1.Text}{Environment.NewLine}" +
                    $"Tipo Puesto:      {tipoPuesto}{Environment.NewLine}" +
                    $"Puesto Trabajo:   {textBox8.Text}{Environment.NewLine}" +
                    $"Num Establec por vincular:  {_EEstablecimiento.Num_Establecimiento}{Environment.NewLine}{Environment.NewLine}" +
                    $"¿¿Desea Continuar??{Environment.NewLine}{Environment.NewLine}","Anguar",MessageBoxButtons.YesNo)==DialogResult.Yes)
                {
                    _ETrabajador.Nombre = textBox7.Text;
                    _ETrabajador.Apellido = textBox6.Text;
                    _ETrabajador.CUIL = Convert.ToDouble(textBox5.Text);
                    _ETrabajador.FechaIngreso = dateTimePicker1.Value.Date;
                    _ETrabajador.FechaNacimiento = dateTimePicker2.Value.Date;
                    _ETrabajador.NombrePuesto = textBox8.Text;
                    _ETrabajador.TipoPuesto = tipoPuesto;
                    _ETrabajador.Activo = true;
                    _ETrabajador.NumEstablecimiento = _EEstablecimiento.Num_Establecimiento;
                    bool estado;
                    if (checkBox1.Checked == true) { estado = true; } else { estado = false; }
                    _ETrabajador.CredencialART = estado;
                    if (checkBox2.Checked == true) { estado = true; } else { estado = false; }
                    _ETrabajador.InduccionIngreso = estado;
                    if (checkBox3.Checked == true) { estado = true; } else { estado = false; }
                    _ETrabajador.EntregaDeEPP = estado;
                    _NTrabajador.GuardarExcel(_ETrabajador);
                    _NEstablecimiento.SumarTrabajador(_ETrabajador);
                    textBox5.Clear();textBox6.Clear();textBox7.Clear();textBox8.Clear();
                    MessageBox.Show($"El Alta del Trabajador:{Environment.NewLine}{Environment.NewLine} " +
                        $"Nombre:      {_ETrabajador.Nombre.ToUpper()}{Environment.NewLine} " +
                        $"Apellido:    {_ETrabajador.Apellido.ToUpper()}{Environment.NewLine} " +
                        $"se realizó correctamente{Environment.NewLine}{Environment.NewLine}","Anguar");
                    MostrarTrabajadores();
                    MostrarEstablecimientos();
                }
            }
            catch (Exception ex) { MessageBox.Show(ex.Message,"Anguar"); }
        }
        //button2_Click: Baja Estado Activo Establecimiento (ultima revision ok DDMMAAAA05062025:DDMMAAAA08072025)
        private void button2_Click(object sender, EventArgs e)
        {
            try
            {
                if (dataGridView1.SelectedRows.Count == 0)
                {
                    throw new Exception("Error: Se debe seleccionar un Establecimiento en Estado Activo y luego hacer click en boton Baja Estado Activo Establecimiento");
                }
                _EEstablecimiento = dataGridView1.SelectedRows[0].DataBoundItem as EEstablecimiento;
                if (_EEstablecimiento.Activo == false)
                {
                    throw new Exception("Error: Actualmente El Establecimiento seleccionado se encuentra en Estado Inactivo");
                }
                if (MessageBox.Show($"Atención: Está por cambiar a INACTIVO el estado de establecimiento:{Environment.NewLine}{Environment.NewLine}" +
                    $"Nombre:    {_EEstablecimiento.Nombre_Establecimiento}{Environment.NewLine}" +
                    $"Número:    {_EEstablecimiento.Num_Establecimiento}{Environment.NewLine}" +
                    $"Dirección: {_EEstablecimiento.Direccion} {Environment.NewLine}" +
                    $"Actividad: {_EEstablecimiento.Actividad_Principal} {Environment.NewLine}{Environment.NewLine}" +
                    $"¿¿Desea Continuar??{Environment.NewLine}{Environment.NewLine}", "Anguar", MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    _NEstablecimiento.ModificacionEstadoExcel(_EEstablecimiento);
                    //_est.Activo = false;
                    MostrarEstablecimientos();   
                }
            }
            catch (Exception ex) { MessageBox.Show(ex.Message, "Anguar"); }
        }
        //button3_Click: Modificación Datos de Establecimiento(ultima revision ok DDMMAAAA05062025:DDMMAAAA08072025)
        private void button3_Click(object sender, EventArgs e)
        {
            try
            {
                if (dataGridView1.SelectedRows.Count == 0)
                {
                    throw new Exception("Error: Se debe seleccionar un Establecimiento y luego hacer click en Modificación Establecimiento");
                }
                _EEstablecimiento = dataGridView1.SelectedRows[0].DataBoundItem as EEstablecimiento;
                if (MessageBox.Show($"Atención: Está por modificar los datos del Establecimiento:{Environment.NewLine}{Environment.NewLine}" +
                    $"Nombre:    {_EEstablecimiento.Nombre_Establecimiento}{Environment.NewLine}" +
                    $"Numero:    {_EEstablecimiento.Num_Establecimiento}{Environment.NewLine}" +
                    $"Direccion: {_EEstablecimiento.Direccion}{Environment.NewLine}" +
                    $"Actividad: {_EEstablecimiento.Actividad_Principal}{Environment.NewLine}{Environment.NewLine}" +
                    $"¿¿Desea Continuar??{Environment.NewLine}{Environment.NewLine}","Anguar",MessageBoxButtons.YesNo)==DialogResult.Yes)
                {
                    ModifEstab modifEstab = new ModifEstab(_EEstablecimiento, _listaEstablecimientos);
                    modifEstab.ShowDialog();
                    MostrarEstablecimientos();
                    MostrarTrabajadores();
                    //dataGridView1.DataSource = null;
                }
            }
            catch (Exception ex) { MessageBox.Show(ex.Message, "Anguar"); }
        }
        //button5_Click: Baja Estado Activo Trabajador(ultima revision ok DDMMAAAA05062025:DDMMAAAA09072025:DDMMAAAA014072025)
        private void button5_Click(object sender, EventArgs e)
        {
            try
            {
                if (dataGridView2.SelectedRows.Count == 0) 
                {
                    throw new Exception("Error: Se debe seleccionar un Trabajador en estado Activo y luego hacer click en boton Baja Estado Activo Trabajador");
                }
                _ETrabajador = dataGridView2.SelectedRows[0].DataBoundItem as ETrabajador;
                if (_ETrabajador.Activo == false)
                {
                    throw new Exception("Error: Actualmente El Trabajador Seleccionado se encuentra en estado Inactivo");
                }
                if (MessageBox.Show($"Atención: Está por cambiar a INACTIVO el estado de trabajador:{Environment.NewLine}{Environment.NewLine}" +
                    $"Nombre:   {_ETrabajador.Nombre}{Environment.NewLine}" +
                    $"Apellido: {_ETrabajador.Apellido}{Environment.NewLine}" +
                    $"CUIL:     {_ETrabajador.CUIL}{Environment.NewLine}{Environment.NewLine}" +
                    $"¿¿Desea Continuar??{Environment.NewLine}{Environment.NewLine}","Anguar",MessageBoxButtons.YesNo)==DialogResult.Yes)
                {
                    _NTrabajador.ModificacionEstadoExcel(_ETrabajador);
                    MostrarTrabajadores();
                    MostrarEstablecimientos();
                }
            }
            catch (Exception ex) { MessageBox.Show(ex.Message, "Anguar"); }
        }
        //button4_Click: Modificación Datos de Trabajador(ultima revision ok DDMMAAAA05062025)
        private void button4_Click(object sender, EventArgs e)
        {
            try
            {
                if (dataGridView2.SelectedRows.Count == 0)
                {
                    throw new Exception("Error: Se debe seleccionar un Trabajador y luego hacer click en boton Modificación Trabajador");
                }
                _ETrabajador = dataGridView2.SelectedRows[0].DataBoundItem as ETrabajador;
                if (MessageBox.Show($"Atención: está por modificar los datos del Trabajador:{Environment.NewLine}{Environment.NewLine}" +
                    $"Nombre:   {_ETrabajador.Nombre}{Environment.NewLine}" +
                    $"Apellido: {_ETrabajador.Apellido}{Environment.NewLine}" +
                    $"CUIL:     {_ETrabajador.CUIL}{Environment.NewLine}{Environment.NewLine}" +
                    $"¿¿Desea Continuar??{Environment.NewLine}{Environment.NewLine}","Anguar",MessageBoxButtons.YesNo)==DialogResult.Yes )
                {
                    ModifTrabajador modifTrab = new ModifTrabajador(_ETrabajador, _listaTrabajadores, _listaEstablecimientos);
                    modifTrab.ShowDialog();
                    MostrarTrabajadores();
                    MostrarEstablecimientos();
                    //dataGridView2.DataSource = null;
                }
            }
            catch (Exception ex) { MessageBox.Show(ex.Message, "Anguar"); }
        }
        //button7_Click: Reestablecer estado ACTIVO de Establecimiento(ultima revision ok DDMMAAAA05062025:DDMMAAAA08072025)
        private void button7_Click(object sender, EventArgs e)
        {
            try
            {
                if(dataGridView1.SelectedRows.Count == 0) 
                { 
                    throw new Exception("Error: Se debe seleccionar un establecimiento en Estado Inactivo y luego hacer click en boton Restablecer Estado Activo"); 
                }
                _EEstablecimiento = dataGridView1.SelectedRows[0].DataBoundItem as EEstablecimiento;
                if (_EEstablecimiento.Activo == true)
                {
                    throw new Exception($"Error: Actualmente el Establecimiento seleccionado se encuentra en Estado Activo");
                }
                if (MessageBox.Show($"Atención: Esta por cambiar a ACTIVO el Estado de Establecimiento:{Environment.NewLine}{Environment.NewLine}" +
                    $"Nombre:    {_EEstablecimiento.Nombre_Establecimiento}{Environment.NewLine}" +
                    $"Numero:    {_EEstablecimiento.Num_Establecimiento}{Environment.NewLine}" +
                    $"Direccion: {_EEstablecimiento.Direccion}{Environment.NewLine}" +
                    $"Actividad: {_EEstablecimiento.Actividad_Principal}{Environment.NewLine}{Environment.NewLine}" +
                    $"¿¿Desea Continuar??{Environment.NewLine}{Environment.NewLine}", "Anguar", MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    _NEstablecimiento.ModificacionEstadoExcel(_EEstablecimiento);
                    MostrarEstablecimientos();
                    
                }
            }
            catch (Exception ex){ MessageBox.Show(ex.Message, "Anguar"); }
        }
        //button8_Click: Reestablecer Estado ACTIVO de Trabajador(ultima revision ok DDMMAAAA05062025:DDMMAAAA09072025:DDMMAAAA014072025)
        private void button8_Click(object sender, EventArgs e)
        {
            try
            {
                if (dataGridView2.SelectedRows.Count == 0)
                {
                    throw new Exception("Error: Se debe seleccionar un Trabajador en Estado Inactivo y luego hacer click en boton Restablecer Estado Activo ");
                }
                _ETrabajador = dataGridView2.SelectedRows[0].DataBoundItem as ETrabajador;
                if (_ETrabajador.Activo == true)
                {
                    {
                        throw new Exception($"Error: Actualmente el Trabajador seleccionado se encuentra en Estado Activo");
                    }
                }
                if (MessageBox.Show($"Atención: Esta por cambiar a Activo el Estado de Trabajador:{Environment.NewLine}{Environment.NewLine}" +
                    $"Nombre:   {_ETrabajador.Nombre}{Environment.NewLine}" +
                    $"Apellido: {_ETrabajador.Apellido}{Environment.NewLine}" +
                    $"CUIL:     {_ETrabajador.CUIL}{Environment.NewLine}{Environment.NewLine}" +
                    $"¿¿Desea Continuar??{Environment.NewLine}{Environment.NewLine}", "Anguar", MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    _NTrabajador.ModificacionEstadoExcel(_ETrabajador);
                    MostrarTrabajadores();
                    MostrarEstablecimientos();
                }
            }
            catch (Exception ex) { MessageBox.Show(ex.Message, "Anguar"); }
        }
        //button9_Click: Refrescar Datos de tabla de Establecimientos(ultima revision ok DDMMAAAA03062025:DDMMAAAA08072025)
        private void button9_Click(object sender, EventArgs e)
        {
            MostrarEstablecimientos();
        }
        //button10_Click: Refrescar Datos de tabla de Trabajadores(ultima revision ok DDMMAAAA03062025:DDMMAAAA08072025)
        private void button10_Click(object sender, EventArgs e)
        {
            MostrarTrabajadores();
        }
    }
}
