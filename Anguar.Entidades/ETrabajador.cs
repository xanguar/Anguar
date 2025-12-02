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
    public class ETrabajador 
    {
        public string Nombre {  get; set; }
        public string Apellido { get; set; }
        public double CUIL { get; set; }
        public DateTime FechaIngreso { get; set; }
        public DateTime FechaNacimiento { get; set; }
        public string NombrePuesto { get; set; }
        public string TipoPuesto { get; set; }
        public bool Activo { get; set; }
        public int NumEstablecimiento { get; set; }
        public bool CredencialART { get; set; }
        public bool InduccionIngreso { get; set; }
        public bool EntregaDeEPP { get; set; }
        
    }
}
