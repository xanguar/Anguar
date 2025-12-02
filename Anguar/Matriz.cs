using Anguar.Entidades;
using Anguar.Negocio;
using System;
using System.Collections.Generic;
using System.Linq;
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
    public partial class Matriz : Form
    {
        NTrabajo _NTrabajo;
        string nombreTrabaj;
        string nombreEst;
        List<NumericUpDown> listaNumeric;
        List<TextBox> listaTextBox;
        List<EPeligro> listaPeligros;
        public Matriz(ETrabajo _ETrabajo, EUsuario usuario) 
        {
            InitializeComponent();
            if (usuario.Rol != "Prevencion de Riesgos") { button1.Enabled = false; }
            listaPeligros = new List<EPeligro>();
            _NTrabajo = new NTrabajo();
            label54.Text = $"Nombre Trabajo: '{_ETrabajo.NombreTrabajo.ToUpper()}' Establecimiento Vinculado: '{_ETrabajo.NombreEstablecimiento}' ";
            nombreTrabaj = _ETrabajo.NombreTrabajo;
            nombreEst = _ETrabajo.NombreEstablecimiento;
            listaNumeric = new List<NumericUpDown>();
            listaTextBox = new List<TextBox>();
            foreach (Control control in this.Controls)
            { if (control is NumericUpDown) { listaNumeric.Add((NumericUpDown)control); } if (control is TextBox) { listaTextBox.Add((TextBox)control); } }
            MostrarAnalisisdeTrabajo();
        }
        public void MostrarAnalisisdeTrabajo()
        {
            listaPeligros.Clear();
            listaPeligros = _NTrabajo.ListarAnalisisCompletoExcel(nombreTrabaj, nombreEst);
            if (listaPeligros != null)
            { 
                int j = 0; int k = 1; int l = 2; int m = 3; int n = 0; int p = 1;
                for (int i = 0; i < listaPeligros.Count; i++)
                {
                    listaTextBox.ElementAt(j).Text = listaPeligros[i].MedEPP;
                    listaTextBox.ElementAt(k).Text = listaPeligros[i].MedAdm;
                    listaTextBox.ElementAt(l).Text = listaPeligros[i].MedIng;
                    listaTextBox.ElementAt(m).Text = Convert.ToString(listaPeligros[i].ValorRiesgo);
                    listaNumeric.ElementAt(n).Value = listaPeligros[i].Evento;
                    listaNumeric.ElementAt(p).Value = listaPeligros[i].Probabilidad;

                    j += 4; k += 4; l += 4; m += 4; n += 2; p += 2;
                }
            }
        }
        private void button1_Click(object sender, EventArgs e)
        {
            try 
            {
                listaPeligros.Clear();
                int p = 1;int q = 0;int r = 1;int s = 0;int t = 1;int x = 2; int y = 3;
                while (p < 45)
                {
                    EPeligro ePeligro = new EPeligro();
                    ePeligro.Evento = Convert.ToInt32(listaNumeric.ElementAt(q).Value);
                    ePeligro.Probabilidad = Convert.ToInt32(listaNumeric.ElementAt(r).Value);
                    ePeligro.ValorRiesgo = ePeligro.Evento * ePeligro.Probabilidad;
                    listaTextBox.ElementAt(y).Text = ePeligro.ValorRiesgo.ToString();
                    ePeligro.MedEPP = listaTextBox.ElementAt(s).Text;
                    ePeligro.MedAdm = listaTextBox.ElementAt(t).Text;
                    ePeligro.MedIng = listaTextBox.ElementAt(x).Text;
                    listaPeligros.Add(ePeligro);
                    q+=2;r+=2;s+=4;t+=4;x+=4;y+=4; p++;
                }
                _NTrabajo.GuardarRiesgosPorTrabajoExcelMatriz(nombreEst,nombreTrabaj,listaPeligros);
                MessageBox.Show($"{Environment.NewLine}{Environment.NewLine}" +
                $"Analisis de Trabajo {nombreTrabaj} Guardado con Exito!!!{Environment.NewLine}{Environment.NewLine}","Anguar");
                this.Close();
                
            }
            catch (Exception ex) { MessageBox.Show(ex.Message, "Anguar"); }
        }
    }
}
