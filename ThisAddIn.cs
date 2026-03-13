using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;
using Microsoft.Office.Tools.Excel;

namespace ExcelBalanco
{
    public partial class ThisAddIn
    {
        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
			// ^ é Ctrl, + é Shift, "E" é a tecla.
			// ^ é Ctrl, % é Alt, "E" é a tecla.
			// O segundo parâmetro é o nome da macro que será chamada.
			// Estamos dizendo: "Excel, quando apertarem Ctrl+Alt+E, rode minha função"
			//this.Application.OnKey("^%e", "ExecutarEncaixeRapido");
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
        }

        #region Código gerado por VSTO

        /// <summary>
        /// Método necessário para suporte ao Designer - não modifique 
        /// o conteúdo deste método com o editor de código.
        /// </summary>
        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }

        #endregion
        protected override Microsoft.Office.Core.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            return new RibbonBalanco();
        }

        // Nota: Para o Onkey funcionar 100% em VSTO, às vezes é necessário
        // usar um pequeno truque de registrar uma macro ou chamar o seu Form diretamente
        public void ExecutarEncaixeRapido()
        {
            // Aqui chamamos o formulário, exatamente como no clique do botão direito
            FormSelecaoServico frm = new FormSelecaoServico();

            // Usamos Show() em vez de ShowDialog() para poder continuar mexendo na
            // planilha se quiser
            frm.TopMost = true; // Garante que o form não suma atrás do Excel
            frm.Show();
        }
    }



}
