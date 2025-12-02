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
    public partial class Trabajos : Form
    {
        ETrabajo _ETrabajo;
        EUsuario _Usuario;
        NTrabajo _NTrabajo;
        NEstablecimiento _NEstablecimiento;
        List<EEstablecimiento> _listaEstablecimientos;
        EEstablecimiento _EEstablecimiento;
        List<ETrabajo> _listaTrabajos;

        public Trabajos(EUsuario usuario)
        {
            InitializeComponent();
            _Usuario = usuario;
            _ETrabajo = new ETrabajo();
            _NTrabajo = new NTrabajo();
            _EEstablecimiento = new EEstablecimiento();
            _NEstablecimiento = new NEstablecimiento();

            MostrarEstablecimientos();
            MostrarTrabajos(_listaEstablecimientos);

            listBox1.DataSource = _listaTrabajos;
            listBox1.DisplayMember = "NombreTrabajo";
            listBox2.DataSource = _listaEstablecimientos;
            listBox2.DisplayMember = "Nombre_Establecimiento";
            if (listBox1.Items.Count == 0) { label5.Text = ""; label6.Text = ""; label7.Text = ""; }
            if (usuario.Rol != "Prevencion de Riesgos")
            {
                button1.Enabled = false; button2.Enabled = false; button3.Enabled = false; button4.Enabled = false; button6.Enabled = false;
            }
        }
        public void MostrarEstablecimientos()
        {
            dataGridView1.DataSource = null;
            _listaEstablecimientos = null;
            _listaEstablecimientos = _NEstablecimiento.ListarTodosExcel();
            var _listaE = from Es in _listaEstablecimientos orderby Es.Num_Establecimiento, Es.Activo ascending select Es;
            _listaEstablecimientos = _listaE.ToList();
            dataGridView1.DataSource = _listaEstablecimientos;
            dataGridView1.AlternatingRowsDefaultCellStyle.BackColor = Color.Aquamarine;
        }
        public void MostrarTrabajos(List<EEstablecimiento> listaEstablecimientos) 
        {
            dataGridView2.DataSource = null;
            _listaTrabajos = null;
            var _listaT = from Tr in _NTrabajo.listaTrabajos(listaEstablecimientos) orderby Tr.FactorPeligrosidad ascending, Tr.TrabajoActivo descending select Tr;
            _listaTrabajos = _listaT.ToList();
            dataGridView2.DataSource= _listaTrabajos;
            dataGridView2.AlternatingRowsDefaultCellStyle.BackColor = Color.Aquamarine;
        }

        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
                Match _mresp = Regex.Match(textBox1.Text,
                    "^((?<palabra>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)\\s(?<palabra3>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)\\s(?<palabra3>[A-Za-z0-9]+)\\s(?<palabra4>[A-Za-z0-9]+))$");
                if (!_mresp.Success)
                {
                    throw new Exception($"Error: El nombre de Trabajo no corresponde con el formato requerido,{Environment.NewLine}{Environment.NewLine}" +
                        $"Los caracteres permitidos son numerales (0-9), mayúsculas y minúsculas(A-Z/a-z), y como máximo 4 palabras que en total sumen 20 caracteres(Incluídos los espacios)");
                }
                if (dataGridView1.SelectedRows.Count == 0) { throw new Exception("Error: se debe seleccionar un establecimiento y luego hacer click en boton Alta Nuevo Trabajo"); }
                _EEstablecimiento = dataGridView1.SelectedRows[0].DataBoundItem as EEstablecimiento;
                if (MessageBox.Show($"Atencion: esta por realizar alta de trabajo:{Environment.NewLine}{Environment.NewLine}" +
                    $"Nombre Trabajo: {textBox1.Text}{Environment.NewLine}" +
                    $"Nombre Establecimiento vinculado: {_EEstablecimiento.Nombre_Establecimiento}{Environment.NewLine}" +
                    $"Numero del Establecimiento: {_EEstablecimiento.Num_Establecimiento}{Environment.NewLine}{Environment.NewLine}" +
                    $"¿¿Desea Continuar??{Environment.NewLine}{Environment.NewLine}","Anguar",MessageBoxButtons.YesNo) == DialogResult.Yes) 
                {
                    _ETrabajo.NombreTrabajo = textBox1.Text;
                    _ETrabajo.NombreEstablecimiento = _EEstablecimiento.Nombre_Establecimiento;
                    _ETrabajo.NumEstablecimiento = _EEstablecimiento.Num_Establecimiento;
                    _ETrabajo.FactorPeligrosidad = 0;
                    _ETrabajo.TrabajoActivo = true;
                    bool guardar = _NTrabajo.GuardarExcel(_ETrabajo, true);
                    if (guardar) 
                    { 
                        MessageBox.Show($"{Environment.NewLine}{Environment.NewLine}Trabajo guardado con exito{Environment.NewLine}{Environment.NewLine}","Anguar");
                        MostrarTrabajos(_listaEstablecimientos);
                        MostrarEstablecimientos();
                        listBox1.DataSource = _listaTrabajos;
                        listBox1.DisplayMember = "NombreTrabajo";
                    }
                    else 
                    { 
                        MessageBox.Show($"{Environment.NewLine}{Environment.NewLine}" +
                        $"Atencion el trabajo no pudo ser guardado correctamente ya que el excel MatrizRyP{_EEstablecimiento.Nombre_Establecimiento}.xlsx " +
                        $"completo su maximo de 50 trabajos registrados...{Environment.NewLine}{Environment.NewLine} " +
                        $"Se recomienda ir a => Menu Principal => Recursos => Establecimientos y Trabajadores, " +
                        $"y crear un nuevo establecimiento con nombre igual que el anterior mas el mismo numero de establecimiento repetido=>{Environment.NewLine} " +
                        $"Ejemplo:{Environment.NewLine}" +
                        $" Establecimiento Original {_EEstablecimiento.Nombre_Establecimiento} tiene numero establecimiento {_EEstablecimiento.Num_Establecimiento}{Environment.NewLine}" +
                        $" Establecimiento a crear ==>>{Environment.NewLine}{Environment.NewLine} " +
                        $" Nombre:{_EEstablecimiento.Nombre_Establecimiento}{_EEstablecimiento.Num_Establecimiento}{_EEstablecimiento.Num_Establecimiento}{Environment.NewLine}" +
                        $" Numero:{_EEstablecimiento.Num_Establecimiento}{_EEstablecimiento.Num_Establecimiento}","Anguar"); 
                    }
                }
            }
            catch (Exception ex) { MessageBox.Show(ex.Message, "Anguar"); }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            try
            {
                if (dataGridView2.SelectedRows.Count == 0 ) { throw new Exception("Error: se debe elegir un trabajo en grilla y luego hacer click en boton Baja Estado Activo Trabajo"); }
                _ETrabajo = dataGridView2.SelectedRows[0].DataBoundItem as ETrabajo;
                if (_ETrabajo.TrabajoActivo == false) { throw new Exception($"Error: actualmente el trabajo {_ETrabajo.NombreTrabajo} se encuentra en Estado de Baja "); }
                if (MessageBox.Show($"Atencion: esta por realizar Baja del Estado Activo de Trabajo:{Environment.NewLine}" +
                    $"Nombre Trabajo: {_ETrabajo.NombreTrabajo}{Environment.NewLine}{Environment.NewLine}" +
                    $"¿¿Desea Continuar??{Environment.NewLine}{Environment.NewLine}","Anguar",MessageBoxButtons.YesNo)==DialogResult.Yes) 
                {
                    _NTrabajo.ModificacionEstadoExcel(_ETrabajo);
                    MostrarTrabajos(_listaEstablecimientos);
                    MostrarEstablecimientos();
                }
            }
            catch (Exception ex) { MessageBox.Show(ex.Message,"Anguar"); }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            try
            {
                if (dataGridView2.SelectedRows.Count == 0) { throw new Exception("Error: se debe elegir un trabajo en grilla y luego hacer click en boton Restablecer Estado Activo"); }
                _ETrabajo = dataGridView2.SelectedRows[0].DataBoundItem as ETrabajo;
                if (_ETrabajo.TrabajoActivo == true) { throw new Exception($"Error: actualmente el trabajo {_ETrabajo.NombreTrabajo} se encuentra en Estado Activo "); }
                if (MessageBox.Show($"Atencion: esta por Restablecer Estado Activo de Trabajo:{Environment.NewLine}" +
                    $"Nombre Trabajo: {_ETrabajo.NombreTrabajo}{Environment.NewLine}{Environment.NewLine}" +
                    $"¿¿Desea Continuar??{Environment.NewLine}{Environment.NewLine}", "Anguar", MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    _NTrabajo.ModificacionEstadoExcel(_ETrabajo);
                    MostrarTrabajos(_listaEstablecimientos);
                    MostrarEstablecimientos();
                }
            }
            catch (Exception ex) { MessageBox.Show(ex.Message,"Anguar"); }
        }

        private void button4_Click(object sender, EventArgs e)
        {
            try
            {
                
                bool completo = false;
                string nombre = "";
                if (listBox1.SelectedItems.Count == 0) { throw new Exception("Error: Se debe seleccionar un trabajo por modificar"); }
                _ETrabajo = listBox1.SelectedItem as ETrabajo;
                if ( checkBox1.Checked == false && checkBox2.Checked == false ) 
                {
                    throw new Exception($"Error: No se han ingresado nuevos datos para modificar el trabajo {_ETrabajo.NombreTrabajo} y/o no estan seleccionadas las cajas de las caracteristicas que requieren ser modificadas");
                }
                if (checkBox1.Checked == true) 
                {
                    if (textBox2.Text.Length == 0) { throw new Exception("Error: se encuentra seleccionada la opcion para Cambiar Nombre Trabajo pero en la caja de al lado no se ingreso el nuevo nombre a implementar"); }
                    Match _mresp = Regex.Match(textBox2.Text,
                        "^((?<palabra>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)\\s(?<palabra3>[A-Za-z0-9]+)|(?<palabra1>[A-Za-z0-9]+)\\s(?<palabra2>[A-Za-z0-9]+)\\s(?<palabra3>[A-Za-z0-9]+)\\s(?<palabra4>[A-Za-z0-9]+))$");
                    if (!_mresp.Success)
                    {
                        throw new Exception($"Error: El nombre de Trabajo no corresponde con el formato requerido,{Environment.NewLine}{Environment.NewLine}" +
                            $"Los caracteres permitidos son numerales (0-9), mayúsculas y minúsculas(A-Z/a-z), y como máximo 4 palabras que en total sumen 20 caracteres(Incluídos los espacios)");
                    }
                    nombre = textBox2.Text;
                }
                else { nombre = _ETrabajo.NombreTrabajo; }
                string establecimiento = _ETrabajo.NombreEstablecimiento;
                int num = _ETrabajo.NumEstablecimiento;
                if (checkBox2.Checked == true && listBox2.SelectedItems.Count > 0) 
                { 
                    establecimiento = (listBox2.SelectedItem as EEstablecimiento).Nombre_Establecimiento; 
                    num = (listBox2.SelectedItem as EEstablecimiento).Num_Establecimiento;
                    if (num == _ETrabajo.NumEstablecimiento) { throw new Exception("Error: Actualmente el Trabajo se encuentra en el Establecimiento al que intenta cambiar"); }
                    else 
                    {
                        foreach (ETrabajo t in _listaTrabajos) 
                        {
                            if (t.NumEstablecimiento == num && t.NombreTrabajo == nombre) 
                            {
                                throw new Exception($"Error: El trabajo {nombre} ya se encuentra registrado en el establecimiento {establecimiento} con numero de establecimiento {num}");
                            }
                        }
                    }
                }
                if (MessageBox.Show($"Atencion: Esta por modificar los datos del Trabajo:{Environment.NewLine}{Environment.NewLine}" +
                    $"Nombre Trabajo: {_ETrabajo.NombreTrabajo}{Environment.NewLine}" +
                    $"Establecimiento Vinculado: {_ETrabajo.NombreEstablecimiento}{Environment.NewLine}" +
                    $"Numero Establecimiento: {_ETrabajo.NumEstablecimiento}{Environment.NewLine}{Environment.NewLine}" +
                    $"Los nuevos datos seran:{Environment.NewLine}{Environment.NewLine}" +
                    $"Nombre Trabajo: {nombre}{Environment.NewLine}" +
                    $"Establecimiento Vinculado: {establecimiento}{Environment.NewLine}" +
                    $"Numero Establecimiento: {num}{Environment.NewLine}{Environment.NewLine}" +
                    $"¿¿Desea Continuar??{Environment.NewLine}{Environment.NewLine}", "Anguar", MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    dataGridView2.DataSource = null;
                    if (_ETrabajo.NumEstablecimiento == num) { _NTrabajo.ModificarTrabajoPorNombre(_ETrabajo, nombre); }
                    else 
                    { 
                        bool estado = _NTrabajo.ModificarTrabajoCompleto(_ETrabajo,nombre,establecimiento,num);
                        if (!estado) 
                        {
                                throw new Exception($"Atencion el trabajo no pudo ser movido correctamente al archivo excel MatrizRyP{establecimiento}.xlsx{Environment.NewLine}  " +
                            $" El mismo completo su maximo de 50 trabajos registrados...{Environment.NewLine}{Environment.NewLine} " +
                            $"Se recomienda ir a => Menu Principal => Recursos => Establecimientos y Trabajadores, " +
                            $"y crear un nuevo establecimiento con nombre igual que el anterior mas el mismo numero de establecimiento repetido=>{Environment.NewLine} " +
                            $"Ejemplo:{Environment.NewLine}" +
                            $" Establecimiento Original {establecimiento} tiene numero establecimiento {num}{Environment.NewLine}" +
                            $" Establecimiento a crear ==>>{Environment.NewLine}{Environment.NewLine} " +
                            $" Nombre:{establecimiento}{num}{num}{Environment.NewLine}" +
                            $" Numero:{num}{num}");
                        }
                        completo = true;
                    }                
                    if (!completo)
                    {
                        MessageBox.Show($"{Environment.NewLine}{Environment.NewLine}La modificacion de nombre de trabajo fue guardada con exito.{Environment.NewLine}{Environment.NewLine}", "Anguar");
                        MostrarTrabajos(_listaEstablecimientos);
                        MostrarEstablecimientos();
                        listBox1.DataSource = _listaTrabajos;
                        listBox1.DisplayMember = "NombreTrabajo";
                    }
                    else 
                    { 
                        MessageBox.Show($"{Environment.NewLine}{Environment.NewLine}La modificacion de nombre y/o establecimiento del trabajo fue guardada con exito.{Environment.NewLine}{Environment.NewLine}","Anguar");
                        MostrarTrabajos(_listaEstablecimientos);
                        MostrarEstablecimientos();
                        listBox1.DataSource = _listaTrabajos;
                        listBox1.DisplayMember = "NombreTrabajo";
                    }
                }
            }
            catch (Exception ex) { MessageBox.Show(ex.Message,"Anguar"); }
        }

        private void button5_Click(object sender, EventArgs e)
        {
            try
            {
                if (dataGridView2.SelectedRows.Count == 0) { throw new Exception("Error: Se debe seleccionar un Trabajo de grilla y luego hacer click en boton Analisis de Peligros y Riesgos por Trabajo"); }
                _ETrabajo = dataGridView2.SelectedRows[0].DataBoundItem as ETrabajo;
                if (MessageBox.Show($"Atencion: esta por realizar Analisis de Peligros y Riesgos para Trabajo:{Environment.NewLine}{Environment.NewLine}" +
                    $"Nombre Trabajo: {_ETrabajo.NombreTrabajo}{Environment.NewLine}" +
                    $"Establecimiento donde se realiza: {_ETrabajo.NombreEstablecimiento}{Environment.NewLine}{Environment.NewLine}" +
                    $"¿¿Desea Continuar??{Environment.NewLine}{Environment.NewLine}","Anguar",MessageBoxButtons.YesNo) == DialogResult.Yes) 
                {
                    Matriz matriz = new Matriz(_ETrabajo, _Usuario);
                    matriz.ShowDialog();
                    MostrarTrabajos(_listaEstablecimientos);

                }
            }
            catch (Exception ex) { MessageBox.Show(ex.Message, "Anguar"); }
        }

        private void listBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            _ETrabajo = listBox1.SelectedItem as ETrabajo;
            label5.Text = $"Nombre Trabajo:         {_ETrabajo.NombreTrabajo}";
            label6.Text = $"Establec asociado:      {_ETrabajo.NombreEstablecimiento}";
            label7.Text = $"Num Establec:           {_ETrabajo.NumEstablecimiento}";
        }

        private void button6_Click(object sender, EventArgs e)
        {
            MostrarTrabajos(_listaEstablecimientos);
        }
    }
}
