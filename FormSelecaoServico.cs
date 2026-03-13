using System;
using Excel = Microsoft.Office.Interop.Excel;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ExcelBalanco
{
    public partial class FormSelecaoServico : Form
    {
        public FormSelecaoServico()
        {
            InitializeComponent();
			this.TopMost = true; // Isso fixa a janela no topo!
		}

        private void FormSelecaoServico_Load(object sender, EventArgs e)
        {
            Excel.Worksheet ws = Globals.ThisAddIn.Application.ActiveSheet;
            cmbServicos.Items.Clear();

			// 1, Encontrar onde começa a lista (Procura "Nome)
			// Encontrar a âncora "Nome" (nossa referência de linha e coluna)
			Excel.Range rangeName = ws.Columns["A"].Find("Nome");

            if(rangeName != null ) 
            {
                int linhaCabecalho = rangeName.Row;
                int linhaInicial = rangeName.Row + 1;

                // 2. BUSCA DINâMICA DA COLUNA DE PREÇO
                // Procuramos "Valor_unitário" apenas na linha onde o cabeçalho está
                Excel.Range cellPreco = ws.Rows[linhaCabecalho].Find("Valor Unitário");
                int colPreco = (cellPreco != null) ? cellPreco.Column : 0; // Se não achou, fica 0

                // 3. Coletar itens até encontrar "Contrato"
                for(int i=linhaInicial;i<linhaInicial+100;i++)
                {
                    string valorNome = ws.Cells[i, rangeName.Column].Value?.ToString();

                    // Delimitador de parada
                    if(string.IsNullOrEmpty(valorNome) || valorNome.ToUpper() == "CONTRATO")
                    {
                        break;
                    }

                    // Pega o preço de forma dinâmica (se a coluna foi encontrada)
                    string textoPreco = "0,00";
                    if(colPreco>0)
                    {
                        var p = ws.Cells[i, colPreco].Value;
                        textoPreco = (p != null) ? string.Format("{0:C2}", p) : "0,00";
                    }
                    // 4. Monta o item com o "Desempate" visual
                    string exibicao = $"{valorNome} | Preço: {textoPreco}";

                    // Guardamos o objeto anônimo (Nome para a tela, Linha para o cálculo)
                    cmbServicos.Items.Add(new { Nome = exibicao, Linha = i });
                }
            }
            cmbServicos.DisplayMember= "Nome";

        }

        private void btnConfirmar_Click(object sender, EventArgs e)
        {
            // --- PASSO 1; SEGURANÇA ---
			// Verifica se o usuário selecionou alguém no ComboBox. Se não, avisa e para tudo
			if (cmbServicos.SelectedItem == null)
			{
				MessageBox.Show("Por favor, selecione um serviço na lista antes de confirmar.");
				return;
			}

            // --- PASSO 2: CAPTURA DOS DADOS ---
            // 'destino' guarda o Nome do Serviço e a linha que o Load encontrou lá no inicio
			dynamic destino = cmbServicos.SelectedItem;
            Excel.Range selecao = Globals.ThisAddIn.Application.Selection;
            Excel.Worksheet ws = Globals.ThisAddIn.Application.ActiveSheet;

			// --- LOCALIZAR CABEÇALHO DA LISTA 2 ---
			// Procura a palavra "CONTRATO", marco inicial
			Excel.Range rangeContrato = ws.Columns[1].Find("CONTRATO", LookAt: Excel.XlLookAt.xlWhole);

			if (rangeContrato==null)
            {
				MessageBox.Show("Não encontrei a palavra 'CONTRATO' na Coluna A para identificar a Lista 2.");
				return;
			}

            // O cabeçalho da Lista 2 está logo abaixo do "CONTRATO"
            int linhaCab2 = rangeContrato.Row + 1;
            Excel.Range cellCert = null;
			Excel.Range cellUnit = null;

			// --- VARREDURA ATÉ A COLUNA 50 ---
			for (int c = 1; c <= 50; c++)
			{
				var celula = ws.Cells[linhaCab2, c];
				string texto = celula.Value?.ToString()?.ToUpper().Trim() ?? "";

				if (string.IsNullOrEmpty(texto)) continue;

				// Procura por qualquer variação de 'Certificado'
				if (texto.Contains("CERTIF"))
				{
					cellCert = celula;
				}

				// Procura por 'Valor' + 'Unit' ou apenas 'Valor' se for a única opção
				if (texto.Contains("VALOR") && texto.Contains("UNIT"))
				{
					cellUnit = celula;
				}
			}

			// --- VALIDAÇÃO ---
			if (cellCert == null || cellUnit == null)
			{
				string erroMsg = $"Localizei 'CONTRATO' na linha {rangeContrato.Row}, mas na linha {linhaCab2} faltam colunas:\n";
				erroMsg += (cellCert == null) ? "- 'Certificado' NÃO encontrado.\n" : "- Certificado: OK\n";
				erroMsg += (cellUnit == null) ? "- 'Valor Unitário' NÃO encontrado." : "- Valor Unitário: OK";

				MessageBox.Show(erroMsg);
				return;
			}

			// Descobrir a posição RELATIVA das colunas dentro da planilha
			int colCertificadoGlobal = cellCert.Column;
            int colValorGlobal = cellUnit.Column;

            // --- PROCESSAR A SELEÇÃO ---
            double somaPrecos = 0;
            int totalItens = 0;
            List<string> ListaCerts = new List<string>();

            // Varre as linhas que o usuário selecionou na Lista 2
            foreach(Excel.Range row in selecao.Rows)
            {

				// IMPORTANTE: Como as colunas que achamos são GLOBAIS (ex: Coluna 15 da Planilha),
				// acessamos ws.Cells[linha_da_seleção, coluna_global]

				// Pega o valor da coluna "Valor_unitário" (ex: coluna 11)
				double valor = 0;

                var valorRaw = ws.Cells[row.Row, colValorGlobal].Value;

                // Coluna 38 da seleção (Valor Unitário)
                //double.TryParse(row.Cells[1,38].Value?.ToString(), out valor);
                double.TryParse(valorRaw?.ToString(), out valor);


                // Pega o certificado da coluna (ex: coluna 35)
                //string cert = row.Cells[1, 35].Value?.ToString();
                string cert = ws.Cells[row.Row, colCertificadoGlobal].Value?.ToString();


                somaPrecos += valor;                                            // Vai somando os valores de todas as linhas selecionadas
                totalItens++;                                                   // Conta quantos itens vocêe selecionou
                if (!string.IsNullOrEmpty(cert)) ListaCerts.Add(cert);          // Guarda o certificado na lista
            }

            // --- PASSO 3: LOCALIZAÇÃO DINâMICA (A MÁGICA) ---
            // Localiza as colunas na Lista 1 dinamicamente
            // Procuramos a palavra "Nome" na coluna A para achar o cabeçalho da Lista 1
            Excel.Range linhaCabecalho = ws.Columns["A"].Find("Nome").EntireRow;
            
            // Procura onde está a coluna "Valor Total" para saber onde "espetar" as novas colunas
            Excel.Range cellValorTotal = linhaCabecalho.Find("Valor Total");

            if (cellValorTotal != null)
            {
                // define as posições vizinhas à coluna "Valor Total"
                int colRef = cellValorTotal.Column;
                int colQtd = colRef + 1;        // Nova coluna: Qtd. Realizada  - uma à direita
                int colDinheiro = colRef + 2;   // Nova coluna: Total Realizado - duas à direita
				int colCerts = colRef + 3;      // Nova coluna: Certificados - três à direita

                // --- PASSO 4: CRIAÇÃO DO LAYOUT ---
				// Se a coluna ao lado ainda não tiver título, o código escreve os títulos agora
				if (ws.Cells[linhaCabecalho.Row, colQtd].Value?.ToString() != "Qtd. Realizada")
                {
                    ws.Cells[linhaCabecalho.Row, colQtd].Value = "Qtd. Realizada";
                    ws.Cells[linhaCabecalho.Row, colDinheiro].Value = "Total Realizado";
                    ws.Cells[linhaCabecalho.Row, colCerts].Value = "Certificados";

                    // Estética: Negrito nos novos títulos
                    ws.Range[ws.Cells[linhaCabecalho.Row, colQtd], ws.Cells[linhaCabecalho.Row, colCerts]].Font.Bold = true;
                }

                // --- PASSO 5: ATUALIZAÇÃO DO BALANÇO ---
                // Devolve os dados para a linha da Lista 1 que guardamos no Load
                // 'linhaAlvo' é a linha que o 'dynamic' troux lá do Load
                int linhaAlvo = destino.Linha;

                // Soma o que já existia com o novo (Acumulativo)
                double qtdAntiga = 0;
                double.TryParse(ws.Cells[linhaAlvo, colQtd].Value?.ToString(), out qtdAntiga);
                ws.Cells[linhaAlvo, colQtd].Value = qtdAntiga + totalItens;

                double valorAntigo = 0;
                double.TryParse(ws.Cells[linhaAlvo, colDinheiro].Value?.ToString(), out valorAntigo);
                ws.Cells[linhaAlvo, colDinheiro].Value = valorAntigo + somaPrecos;

                // Agrupa Certificados
                // Junta os certificados novos com os antigos, separados por vírgula
                string certsNovos = string.Join(", ", ListaCerts);
                string certsAtuais = ws.Cells[linhaAlvo, colCerts].Value?.ToString();
                ws.Cells[linhaAlvo, colCerts].Value = string.IsNullOrEmpty(certsAtuais)
                    ? certsNovos
                    : certsAtuais + ", " + certsNovos;

                // Fecha a janela do formulário após terminar
                //this.Close();

                lblStatus.Text = "Último encaixe: " + destino.Nome + " - OK!";
                lblStatus.ForeColor = Color.Green;
                //Opcional: Limpa para a próxima 
                //cmbServicos.SelectedIndex = -1;
            }
            else
            {
                // Se alguém apagou a coluna "Valor Total", o sistema avisa
                MessageBox.Show("Não encontrei a coluna 'Valor Total' para servir de referência.");
            }
        }


		private void FormSelecaoServico_KeyDown(object sender, KeyEventArgs e)
		{
			// Verifica se Ctrl + Alt + E foram pressionados juntos
			/*if (e.Control && e.Alt && e.KeyCode == Keys.E)
			{
				// Chama o clique do botão de confirmar automaticamente
				btnConfirmar_Click(this, new EventArgs());

				// Impede que o Excel faça o barulho de "erro" (o Plim!)
				e.SuppressKeyPress = true;
			}*/

			if (e.KeyCode == Keys.F8) // Só apertar F8 e pronto!
			{
				// Chama o clique do botão de confirmar automaticamente
				btnConfirmar_Click(this, new EventArgs());
				// Impede que o Excel faça o barulho de "erro" (o Plim!)
				e.SuppressKeyPress = true;
			}
		}
	}
}
