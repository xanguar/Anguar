using Anguar.Entidades;
using Anguar.Negocio;
using System;
using System.Collections.Generic;
using System.IO;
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
    public partial class MenuPrincipal : Form
    {
        EUsuario EUsuario;
        NEstablecimiento _NEstablecimiento;
        NTrabajador _NTrabajador;
        NTrabajo _NTrabajo;
        List<EEstablecimiento> listaEst;
        List<ETrabajador> listaTrabajadores;
        List<ETrabajo> listaTrabajos;
        List<EPeriodoA> listaPeriodosAnuales;
        EPeriodoA _EPeriodoA;
        public MenuPrincipal(EUsuario _EUsuario)
        {
            InitializeComponent();
            EUsuario = _EUsuario;
            textBox1.Text = $"{_EUsuario.Usuario} {_EUsuario.Rol}";
            textBox2.Text = DateTime.Now.Date.ToShortDateString();
            _NEstablecimiento = new NEstablecimiento();
            _NTrabajador = new NTrabajador();
            _NTrabajo = new NTrabajo();
            Notificaciones();
            listaPeriodosAnuales = new List<EPeriodoA>();
            for (int i = 2000; i < DateTime.Now.Year + 1; i++) 
            {
                _EPeriodoA = new EPeriodoA();
                _EPeriodoA.PeriodoAnual = i;
                _EPeriodoA.Activo = File.Exists(AppDomain.CurrentDomain.BaseDirectory + $@"Estadisticas\Estadisticas{i}.xlsx");
                listaPeriodosAnuales.Add(_EPeriodoA);
            } 

        }
        public void Notificaciones() 
        {
            listaEst = _NEstablecimiento.ListarTodosExcel();
            listaTrabajadores = _NTrabajador.ListarTodosExcel();
            listaTrabajos = _NTrabajo.listaTrabajos(listaEst);
            label2.Text = $"Establecimientos Activos =>  {listaEst.Count((x) => x.Activo == true)}";
            label3.Text = $"Trabajadores Activos     =>  {listaTrabajadores.Count((x) => x.Activo == true)}";
            label4.Text = $"Trabajos Activos         =>  {listaTrabajos.Count((x) => x.TrabajoActivo == true)}";
            if (listaTrabajos.Count((x) => x.FactorPeligrosidad == 0) > 0)
            {
                label7.Text = $"Trabajos con Factor Peligrosidad = 0 y/o Sin Analisis de Riesgos => => => {listaTrabajos.Count((x) => x.FactorPeligrosidad == 0)} ";
            }
            else { label7.Text = ""; }
        }
        private void establecimientosToolStripMenuItem_Click(object sender, EventArgs e)
        {
            EstablecTrabaj _establecTrabaj = new EstablecTrabaj(EUsuario);
            _establecTrabaj.ShowDialog();
            Notificaciones();
        }

        private void matrizDeRiesgosToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Trabajos _trabajos = new Trabajos(EUsuario);
            _trabajos.ShowDialog();
            Notificaciones();
        }

        private void cerrarSesionToolStripMenuItem_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void cambiarContraseñaToolStripMenuItem_Click(object sender, EventArgs e)
        {
            CambiarClave cambiar = new CambiarClave(EUsuario);
            cambiar.ShowDialog();
        }

        private void accidentabilidadToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Estadisticas estadisticas = new Estadisticas(listaTrabajadores, listaPeriodosAnuales,EUsuario);
            estadisticas.ShowDialog();
            Notificaciones();
        }
    }
}
