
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
    public class ETrabajo
    {
        public ETrabajo() 
        {

        }
        public string NombreTrabajo { get; set; }
        public int FactorPeligrosidad { get; set; }
        public string NombreEstablecimiento { get; set; }
        public int NumEstablecimiento { get; set; }
        public bool TrabajoActivo { get; set; }
        public string RegistroTrabajo() 
        {
            string texto = string.Format("{0},{1}",NombreTrabajo,TrabajoActivo);
            return texto;
        }
    }
}
