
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
    public class EEstadisiticasGlobales
    {
        public string Mes {  get; set; }
        public int DotMes { get; set; }
        public int DotAcum { get; set; }
        public int HHTTM { get; set; }
        public int HHTTA { get; set; }
        public int AICI {  get; set; }
        public int PA {  get; set; }
        public int AM { get; set; }
        public int DP { get; set; }
        public int TR { get; set; }
        public int TP { get; set; }
        public int F {  get; set; }
        public int AccTPMens { get; set; }
        public int AccTPAcum { get; set; }
        public int AccidentadosMens {  get; set; }
        public int AccidentadosAcum { get; set; }
        public int DiasPerMes { get; set; }
        public int DiasPerAcum { get; set; }
        public decimal TIM { get; set; }
        public decimal TIA { get; set; }
        public decimal TFM { get; set; }
        public decimal TFA { get; set; }
        public decimal TGM { get; set; }
        public decimal TGA { get; set; }
        public decimal DBM { get; set; }
        public decimal DBA { get; set; }
        public decimal IPM { get; set; }
        public decimal IPA { get; set; }
    }
}
