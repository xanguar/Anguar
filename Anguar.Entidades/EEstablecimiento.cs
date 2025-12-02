using System;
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

namespace Anguar.Entidades
{
    public class EEstablecimiento /*: Eientidad*/
    {
        public string Nombre_Establecimiento {  get; set; }
        public int Num_Establecimiento { get; set; }
        public string Direccion { get; set; }
        public string Actividad_Principal { get; set; }
        public bool Activo {  get; set; }
        public DateTime VigenciaRGRL { get; set; }
        public DateTime VigenciaRAR { get; set; }
        public DateTime VigenciaPAT { get; set; }
        public DateTime VigenciaErgonomia { get; set; }
        public DateTime VigenciaIluminacion { get; set; }
        public DateTime VigenciaRuido { get; set; }
        public DateTime VigenciaCargaFuego { get; set; }
        public int CantTrabajadores { get; set; }
        public int CantTrabajos { get; set; }

    }
}
