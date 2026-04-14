using Microsoft.Office.Interop.Excel;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Runtime.ConstrainedExecution;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.TextBox;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelBalanco
{
	public partial class FormMapeamento : Form
	{
		// Guarda: [Linha da Esquerda] -> [Lista de Linhas da Direita]
		Dictionary<int, List<int>> vinculos = new Dictionary<int, List<int>>();

		// Guarda: [Linha do Instrumento] -> [Linha do Pai que o capturou]
		Dictionary<int, int> instrumentosOcupados = new Dictionary<int, int>();

		// Variáveis de controle de colunas
		private int colQtd = 0;							// Onde vai a quantidade
		private int colDinheiro = 0;					// Onde vai o valor total
		private int colValorGlobal = 0;					// Coluna de preço unitário dos itens detalhados
		private int colCertificadoGlobal = 0;			//
		private int colPrecoLista1 = 0;
		private int colCodigoOrigem = 0;				// Coluna de Código na Lista 2
		private int colCertificadoOrigem = 0;			// Coluna de Certificado na Lista 2
		private int colResumoCodigos = 0;				// Onde escrever na Lista 1
		private int colResumoCertificados = 0;			// Onde escrever na Lista 1
		private Excel.Range rangeNamePrincipal = null;
		private Excel.Range rangeContrato = null;
		private Excel.Worksheet wsAtiva = null;
		private BindingSource bsDetalhes = new BindingSource();

		public FormMapeamento()
		{
			InitializeComponent();

			// ASSINATURA DO EVENTO (O "Vigia do Grid)
			dgvDetalhes.CellFormatting += dgvDetalhes_CellFormatting;

            // Faltava este aqui embaixo! Sem ele, a esquerda nunca vai pintar.
            dgvGenericos.CellFormatting += dgvGenericos_CellFormatting;

            //Otimização para não piscar
            typeof(DataGridView).InvokeMember("DoubleBuffered",
				System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.SetProperty,
				null, dgvDetalhes, new object[] { true });

            // Dica: Adicione o DoubleBuffered no da esquerda também se ele for grande
            typeof(DataGridView).InvokeMember("DoubleBuffered",
                System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.SetProperty,
                null, dgvGenericos, new object[] { true });

        }


		private void dgvGenericos_CellContentClick(object sender, DataGridViewCellEventArgs e)
		{

		}

		private void MapearColunasPlanilha()
		{
			//Lista para segurar os dados temporariamente
			List<ItemGenerico> listaParaExibir = new List<ItemGenerico>();

			Excel.Worksheet ws = Globals.ThisAddIn.Application.ActiveSheet;

			// --- PARTE A: MAPEIA DESTINOS NA LISTA 1 ---
			rangeNamePrincipal = ws.Columns["A"].Find("Nome");
			wsAtiva = ws; // Salva a planilha ativa para usar depois
			if (rangeNamePrincipal == null)
			{
				MessageBox.Show("Não encontrei a coluna 'Nome'. Verifique se a planilha está coreta.");
				return;
			}

			if(rangeNamePrincipal != null)
			{
				Excel.Range linhaCab1 = rangeNamePrincipal.EntireRow;

				//BUSCA A COLUNA DE PREÇO DA LISTA ! (Para mostrar no DataGrid da esquerda)
				Excel.Range cellPreco = linhaCab1.Find("Valor Unitário");
				if (cellPreco != null) colPrecoLista1 = cellPreco.Column;			//Agora colPreco terá um valor!

				Excel.Range cellValorTotal = linhaCab1.Find("Valor Total");
				if(cellValorTotal != null)
				{
					colQtd = cellValorTotal.Column + 1;
					colDinheiro = cellValorTotal.Column + 2;
					colResumoCodigos = colDinheiro + 1;
					colResumoCertificados=colDinheiro+2;
				}
			}

			// PARTE B: MAPEIA ORIGENS NA LISTA 2 ---
			// Usando Type.Missing para os parâmetros que não queremos preencher
			rangeContrato = ws.Columns[1].Find(
				//"CONTRATO", 
				"FINAL",
				//Type.Missing,
				//Excel.XlFindLookIn.xlValues,
				//Excel.XlLookAt.xlWhole,
				//Excel.XlSearchOrder.xlByRows,
				//Excel.XlSearchDirection.xlNext,
				//false,
				//Type.Missing,
				//Type.Missing);
				LookAt: Excel.XlLookAt.xlPart,        // Permite encontrar "Lista de instrumentos FINAL"
				SearchOrder: Excel.XlSearchOrder.xlByRows,
				MatchCase: false);                   // Ignora se é MAIÚSCULO ou minúsculo
			
			// Verificação
			/*
			if (rangeContrato != null)
			{
				MessageBox.Show("Achei 'FINAL' na linha: " + rangeContrato.Row);
			}
			else
			{
				MessageBox.Show("ERRO: Não encontrei a palavra 'FINAL' na coluna A!");
				return;
			}
			*/

			if (rangeContrato != null)
			{
				int linhaCab2 = rangeContrato.Row + 1;
				for(int c=1;c<=50;c++)
				{
					string texto = ws.Cells[linhaCab2, c].Value?.ToString()?.ToUpper().Trim() ?? "";
					
					// Mapeia a Origem do Certificado
					if (texto.Contains("CERTIF")) colCertificadoGlobal = c;
					
					// Mapeia a Origem do Valor
					if (texto.Contains("VALOR") && texto.Contains("UNIT")) colValorGlobal = c;
					
					// CORREÇÃO AQUI: Salva na variável de CÓDIGO correta
					if (texto.Contains("CÓDIGO") || texto.Contains("CÓDIG") || texto.Contains("CODIGO")) colCodigoOrigem = c;
				}
			}
			int colNome = rangeNamePrincipal.Column;
			int linhaInicial = rangeNamePrincipal.Row + 1;

			for(int i=linhaInicial;i<linhaInicial+500;i++)
			{
				// SEGURANÇA: Só tenta ler se a coluna for maior que zero
				if (colNome <= 0) break;
				
				string valorNome = ws.Cells[i, rangeNamePrincipal.Column].Value?.ToString();

				// Se bater no "CONTRATO" ou linha vazia, para o loop
				if (string.IsNullOrEmpty(valorNome) || valorNome.ToUpper().Contains("LISTA")
		|| valorNome.ToUpper().Contains("INSTRUMENTO"))

					break;

				// Pega o preço (usando a colPreco) + com segurança
				string textoPreco = "R$ 0,00";
				if(colPrecoLista1 > 0) // <--- Aqui evita o erro de DISP_E_TYPEMISMATCH
				{
					
					var p = ws.Cells[i, colPrecoLista1].Value;
					textoPreco = (p != null) ? string.Format("{0:C2}", p) : "R$0,00";
				}

				// Adiciona na lista
				listaParaExibir.Add(new ItemGenerico
				{
					Linha = i,
					Descricao = valorNome,
					Preco = textoPreco,
				});
			}
			// Joga a lista no dataGrid
			dgvGenericos.AutoGenerateColumns = false;
			dgvGenericos.DataSource = null; // Limpa se houver algo
			dgvGenericos.DataSource = listaParaExibir;

			// Perfumaria, após carregar o DataSource:
			dgvGenericos.Columns["colDescricao"].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;


			// Oculta a coluna da linha para o usuário não ver, mas o código usar
			if (dgvGenericos.Columns["Linha"] != null)
				dgvGenericos.Columns["linha"].Visible = false;

			// CHAMADA DA SEGUNDA LISTA
			if (rangeContrato != null)
			{
				CarregarItensDetalhados(rangeContrato, ws);
			}
		}

		private void CarregarItensDetalhados(Excel.Range rangeContrato, Excel.Worksheet ws)
		{
			List<ItemDetalhado> listaDetalhes = new List<ItemDetalhado>();

			// O cabeçalho está exatamente na linha abaixo do "CONTRATO"
			int linhaCabecalhoDetalhes = rangeContrato.Row + 1;
			Excel.Range rangeLinhaCab = ws.Rows[linhaCabecalhoDetalhes];

			// Busca a posição das colunas dinamicamente (xlPart - mais flexível)
			// (ajuste o texto entre aspas para o que estiver escrito na planilha)
			Excel.Range cDesc = rangeLinhaCab.Find("Descri", LookAt: Excel.XlLookAt.xlPart);    // ou "Item", "Nome"
			Excel.Range cCodig = rangeLinhaCab.Find("Códig", LookAt: Excel.XlLookAt.xlPart);
			Excel.Range cEspec = rangeLinhaCab.Find("Especif", LookAt: Excel.XlLookAt.xlPart);
			Excel.Range cPreco = rangeLinhaCab.Find("Uni", LookAt: Excel.XlLookAt.xlPart);
			Excel.Range cCert = rangeLinhaCab.Find("Certif", LookAt: Excel.XlLookAt.xlPart);

			// CORREÇÃO AQUI: Busca específica para Nome_contrato ou variações
			Excel.Range cNome_ = rangeLinhaCab.Find("Nome_contrato", LookAt: Excel.XlLookAt.xlPart);
			if (cNome_ == null) cNome_ = rangeLinhaCab.Find("Nome_", LookAt: Excel.XlLookAt.xlPart);
			if (cNome_ == null) cNome_ = rangeLinhaCab.Find("Contrato", LookAt: Excel.XlLookAt.xlPart);

			// Se não achar a coluna de descrição, tenta a coluna 1 como plano B
			int colDescIdx = (cDesc != null) ? cDesc.Column : 1;    // Padrão Coluna 1
			int colCodigIdx = (cCodig != null) ? cCodig.Column : 0;
			int colEspecIdx = (cEspec != null) ? cEspec.Column : 0;
			int colPrecoIdx = (cPreco != null) ? cPreco.Column : 0;
			int colCertIdx = (cCert != null) ? cCert.Column : 0;
			int colNome_Idx = (cNome_ != null) ? cNome_.Column : 0;

			// DEBUG RÁPIDO: Se não carregar nada, descomente a linha abaixo para ver qual coluna falhou
			//MessageBox.Show($"Desc: {colDescIdx}, Preco: {colPrecoIdx}, NomeContrato: {colNome_Idx}");

			// Começa a ler os dados
			int linhaInicioDados = linhaCabecalhoDetalhes + 1;

			// Vamos ler até 20000 linhas ou até achar uma descrição vazia
			for(int i= linhaInicioDados; i< linhaInicioDados + 20000;i++)
			{
				// 1. MAPEIA A COLUNA DE REFERÊNCIA (A que nunca está vazia)
				// Se colNome_Idx existir, usamos ela. Se não, tentamos Código.
				int colMestra = (colNome_Idx > 0) ? colNome_Idx : (colCodigIdx > 0 ? colCodigIdx : colDescIdx);

				var celulaReferencia = ws.Cells[i, colMestra].Value;

				// 2. NOVA REGRA DE PARADA: Só para se a coluna mestra estiver vazia
				if (celulaReferencia == null || string.IsNullOrWhiteSpace(celulaReferencia.ToString()))
					break;

				string desc = ws.Cells[i, colDescIdx].Value?.ToString();

				// Se a descrição sumir (for vazia) , acabou a lista
				//if (string.IsNullOrEmpty(desc)) break;

				// Pega o código se a coluna existir
				string codigoItem = "";
				if (colCodigIdx > 0)
				{
					codigoItem = ws.Cells[i, colCodigIdx].Value?.ToString() ?? "";
				}

				// Pega a especificação se a coluna existir
				string espec = "";
				if(colEspecIdx>0)
				{
					espec = ws.Cells[i, colEspecIdx].Value?.ToString() ?? "";
				}

				string valorStr = "R$ 0,00";
				// Usa a colValorGlobal que mapeamos anteriormente (MapearColunasPlanilha
				if(colPrecoIdx>0)
				{
					var v = ws.Cells[i, colPrecoIdx].Value;
					valorStr = (v != null) ? string.Format("{0:C2}", v) : "R$ 0,00";
				}
				// Pega o certificado se a coluna existir
				string certificadoItem = "";
				if (colCertIdx > 0)
				{
					certificadoItem = ws.Cells[i, colCertIdx].Value?.ToString() ?? "";
				}

				// Pega o NomeContrato se a coluna existir
				string nomeContratoItem = "";
				if (colNome_Idx > 0)
				{
					nomeContratoItem = ws.Cells[i, colNome_Idx].Value?.ToString() ?? "";
				}

				listaDetalhes.Add(new ItemDetalhado
				{
					Selecionado = false,
					Linha = i,
					Descricao = desc,
					Codigo = codigoItem,
					Certificado = certificadoItem,
					NomeContrato = nomeContratoItem,
					Especificacao = espec,
					ValorUnitario=valorStr
				});

			}

			// ORDENAÇÃO: Antes de exibir, organizar por 
			// 1. Descrição (A-Z)
			// 2. Especificação (A-Z)
			// 3. Valor Unitário (A-Z ou Numérico se converter)
			var listaOrdenada = listaDetalhes.OrderBy(x => x.Descricao)
				.ThenBy(x=>x.Especificacao)
				.ThenBy(x=>x.ValorUnitario)
				.ToList();

			// Atualiza o Grid
			dgvDetalhes.AutoGenerateColumns = false;

			// AMARRAÇÃO COM O GRID (Casamento das colunas)
			if (dgvDetalhes.Columns["colDescricaoDetalhe"] != null)
				dgvDetalhes.Columns["colDescricaoDetalhe"].DataPropertyName = "Descricao";

			if (dgvDetalhes.Columns["colEspecificacao"] != null) // Certifique-se que o nome no Grid é este
				dgvDetalhes.Columns["colEspecificacao"].DataPropertyName = "Especificacao";

			if (dgvDetalhes.Columns["colPrecoDetalhe"] != null)
				dgvDetalhes.Columns["colPrecoDetalhe"].DataPropertyName = "ValorUnitario";
			
			if (dgvDetalhes.Columns["colNomeContrato"] != null)
				dgvDetalhes.Columns["colNomeContrato"].DataPropertyName = "NomeContrato";

			if (dgvDetalhes.Columns["chkColuna"] != null)
				dgvDetalhes.Columns["chkColuna"].DataPropertyName = "Selecionado";


			// No Designer, o DataPropertyName das colunas precisa ser igual que foi passado, "Descricao", "ValorUnitario" e "Selecionado"
			dgvDetalhes.DataSource = null;
			//dgvDetalhes.DataSource = listaOrdenada; // Usa a lista ordenada aqui

			// Substitua dgvDetalhes.DataSource = listaOrdenada; por:
			bsDetalhes.DataSource = listaOrdenada;
			dgvDetalhes.DataSource = bsDetalhes;
		}

		private void FormMapeamento_Load(object sender, EventArgs e)
		{
			// 1. Descobre onde tudo está na planilha (colunas colQtdm colDinehiro ...)
			MapearColunasPlanilha();

			// 2. MapearColunasPlanilha já preenche o dgvGenericos no código atual
			// por isso podemos ler o que já existe no Excel e pintar as linhas;
			VerificarProgressoExistente();
			

		}

		private void VerificarProgressoExistente()
		{
			if (colQtd <= 0 || wsAtiva == null) return;	// Segurança

			//Excel.Worksheet ws = wsAtiva ?? Globals.ThisAddIn.Application.ActiveSheet;

			instrumentosOcupados.Clear();
			vinculos.Clear();

			var listaDetalhes = (List<ItemDetalhado>)bsDetalhes.DataSource;
			if (listaDetalhes == null) return;

			foreach(DataGridViewRow row in dgvGenericos.Rows)
			{
				var itemPai = (ItemGenerico)row.DataBoundItem;
				if (itemPai == null) continue;

				// Verifica se a coluna de Quantidadde (colQtd) já tem valor no Excel
				var valorQtd = wsAtiva.Cells[itemPai.Linha, colQtd].Value;

				if(valorQtd!=null && !string.IsNullOrEmpty(valorQtd.ToString()))
				{
					// Se já tem dado no Excel, pinta de cinza para indicar "Concluído"
					//REMOVIDO row.DefaultCellStyle.BackColor = Color.LightGray;

					// Busca pelo certificado (único)
					var textoCertificados = wsAtiva.Cells[itemPai.Linha, colResumoCertificados].Value?.ToString();
					if(!string.IsNullOrEmpty(textoCertificados))
					{
						if (!vinculos.ContainsKey(itemPai.Linha))
							vinculos[itemPai.Linha] = new List<int>();

						// split robusto (aceita vírgula ou ponto e vírgula)
						string[] certs = textoCertificados.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries);
						foreach(var c in certs)
						{
							string certLimpo = c.Trim();

							var instrumento = listaDetalhes.FirstOrDefault(x => x.Certificado == certLimpo);
							
							if(instrumento != null)
							{
								if (!instrumentosOcupados.ContainsKey(instrumento.Linha))
								{
									instrumentosOcupados.Add(instrumento.Linha, itemPai.Linha);
									vinculos[itemPai.Linha].Add(instrumento.Linha); // RECONSTRÓI O VÍNCULO
								}

								/*// 2. O PULO DO GATO: Alimenta o dicionário da ESQUERDA (o que faltava!)
								if (!vinculos.ContainsKey(itemPai.Linha))
									vinculos[itemPai.Linha] = new List<int>();

								if (!vinculos[itemPai.Linha].Contains(instrumento.Linha))
									vinculos[itemPai.Linha].Add(instrumento.Linha);*/

							}
						}
					}
				}
			}
			//dgvDetalhes.Refresh();
			// Agora os dois grids vão se pintar sozinhos baseados nos dicionários que acabamos de carregar
			dgvGenericos.Refresh();
			dgvDetalhes.Refresh();
		}

		private void dgvGenericos_SelectionChanged(object sender, EventArgs e)
		{
			// Verifica se há linhas selecionadas E se a célula que queremos existe e não é nulo
			if(dgvGenericos.SelectedRows.Count>0)
			{
				var primeiraLinha = dgvGenericos.SelectedRows[0];

				// SEGURANÇA: Verifica se a célula "colDescricao" existe e se o valor não é nulo
				if (primeiraLinha.Cells["colDescricao"]!=null && primeiraLinha.Cells["colDescricao"].Value!=null)
				{
					string nomeItem = dgvGenericos.SelectedRows[0].Cells["colDescricao"].Value.ToString();
					lblItemAtivo.Text = "Associando instrumentos para: " + nomeItem;
					lblItemAtivo.ForeColor = Color.Blue;
				}

			}
			dgvDetalhes.Refresh();
		}

		private void btnVincular_Click(object sender, EventArgs e)
		{
			// Validação inicial
			// 1. Quem é o item genérico selecionado?
			if(dgvGenericos.SelectedRows.Count==0)
			{
				lblStatus.Text = "Atenção: Selecione o item genérico antes de vincular!";
				lblStatus.ForeColor = Color.Red;
				return;
			}


			// 1. Tenta pegar o valor da coluna "colCodigo"
			// 2. Se não achar, tenta "colDescricao"
			// 3. Se ambos falharem, usa "Item"
			// Acessa o objeto da classe ItemGenerico diretamente (evita erro de nome de coluna)
			var itemPai = (ItemGenerico)dgvGenericos.SelectedRows[0].DataBoundItem;

			if (itemPai == null) return;

			int indexPai = itemPai.Linha;
			string nomePai = itemPai.Descricao ?? "Item";

			// 2. Criar uma lista para guardar os "filhos" (detalhes)
			//List<int> detalhesSelecionados = new List<int>();

			// Prepara a lista (Tenta pegar a lista já existente ou cria uma nova)
			if (!vinculos.ContainsKey(indexPai))
			{
				vinculos[indexPai] = new List<int>();

			}

			int contadorNovos = 0;

			
			foreach(DataGridViewRow row in dgvDetalhes.Rows)
			{
				if (row.Cells["chkColuna"].Value != null && Convert.ToBoolean(row.Cells["chkColuna"].Value))
				{
					var itemFilho = (ItemDetalhado)row.DataBoundItem;
					if (itemFilho != null)
					{
						int linhaFilho=itemFilho.Linha;

						if (!vinculos[indexPai].Contains(linhaFilho))
						{
							vinculos[indexPai].Add(linhaFilho);

							// ---LINHA NOVA 1: Registra o cadeado na memória gloval ---
							// Dizemos: "O instrumento da linha X agora pertence ao Pai da linha Y"
							if (!instrumentosOcupados.ContainsKey(linhaFilho))
								instrumentosOcupados.Add(linhaFilho, indexPai);

							contadorNovos++;
						}

						// Limpa o checkbox para o próximo uso
						//row.Cells["chkColuna"].Value = false;
						// Limpa o checkbox logicamente
						itemFilho.Selecionado = false;
					}
				}
			}

			// 4. Salvar no Dicionário
			// Feedback Final
			if (contadorNovos > 0)
			{

				lblStatus.Text = $"Sucesso: {vinculos[indexPai].Count} intrumentos vinculados a {nomePai}";
				lblStatus.ForeColor = Color.DarkGreen;

				// Aqui está o "pulo do gato":
				// Chamamos o método do botão Organizar passando 'null' nos parâmetros
				btnOrganizar_Click(null, null);

				//lblStatus.Text += " e Excel atualizado!";

				// Pinta a linha do pai de verde claro para indicar que está pronto
				//linhaGenerica.DefaultCellStyle.BackColor = Color.LightGreen;
				//dgvGenericos.SelectedRows[0].DefaultCellStyle.BackColor = Color.LightGray;

                // --- LINHA NOVA 2: Força o Grid a pintar o cadeado imediatamente ---
                //dgvDetalhes.Refresh();
                // ATENÇÃO: Não pintamos a linha aqui! 
                // Apenas forçamos o Grid a reler as cores baseadas no dicionário atualizado.
                dgvGenericos.Refresh();
                dgvDetalhes.Refresh();
            }
			else
			{
				// Se o usuário esqueceu de selecionar algo:
				//lblStatus.Text = "Atenção: Selecione o item genérico antes de vincular!";
				//lblStatus.ForeColor = Color.Red;
				lblStatus.Text = "Nenhum item novo foi marcado na tabela da direita.";
				lblStatus.ForeColor = Color.OrangeRed;
			}
		}

        private void dgvDetalhes_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (e.RowIndex < 0) return;

            var row = dgvDetalhes.Rows[e.RowIndex];
            var item = (ItemDetalhado)row.DataBoundItem;
            if (item == null) return;

            // Identifica o pai selecionado na esquerda
            var itemPaiAtual = dgvGenericos.SelectedRows.Count > 0
                ? (ItemGenerico)dgvGenericos.SelectedRows[0].DataBoundItem
                : null;

            // VERIFICAÇÃO DE OCUPAÇÃO	
            if (instrumentosOcupados.ContainsKey(item.Linha))
            {
                int donoId = instrumentosOcupados[item.Linha];

                if (itemPaiAtual != null && donoId == itemPaiAtual.Linha)
                {
                    // O item pertence ao pai selecionado: Cor de Destaque (Azul)
                    e.CellStyle.BackColor = Color.LightCyan;
                    if (dgvDetalhes.Columns[e.ColumnIndex].Name == "chkColuna")
                        row.Cells[e.ColumnIndex].ReadOnly = false;
                }
                else
                {
                    // O item pertence a OUTRO pai: Bloqueia e pinta de Cinza
                    e.CellStyle.BackColor = Color.LightGray;
                    e.CellStyle.ForeColor = Color.DarkGray;

                    // Bloqueia apenas a interação com o CheckBox
                    if (dgvDetalhes.Columns[e.ColumnIndex].Name == "chkColuna")
                        row.Cells[e.ColumnIndex].ReadOnly = true;
                }
            }
            else
            {
                // Item livre: Garante o branco e o acesso
                if (dgvDetalhes.Columns[e.ColumnIndex].Name == "chkColuna")
                    row.Cells[e.ColumnIndex].ReadOnly = false;
            }

        }

        private void dgvGenericos_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (e.RowIndex < 0) return;

            var itemPai = (ItemGenerico)dgvGenericos.Rows[e.RowIndex].DataBoundItem;
            if (itemPai == null) return;

			// Se este Pai tem filhos vinculados no dicionário, fica cinza
			// Se o dicionário de vínculos TEM essa linha e a lista de filhos não está vazia
			if (vinculos.ContainsKey(itemPai.Linha) && vinculos[itemPai.Linha].Count > 0)
            {
                e.CellStyle.BackColor = Color.LightGray;
				e.CellStyle.ForeColor = Color.Black;	// Garante que o texto seja legível
            }
            else
            {
				// Trocar Color.Empty por Color.White para evitar o fundo preto/sobreposto
                e.CellStyle.BackColor = Color.White;
				e.CellStyle.ForeColor = Color.Black;
            }
        }

        private void btnOrganizar_Click(object sender, EventArgs e)
		{
			// Usa a planilha que foi salva no mapeamento
			Excel.Worksheet ws = wsAtiva ?? Globals.ThisAddIn.Application.ActiveSheet;

			if(vinculos.Count==0)
			{
				MessageBox.Show("Nenhum vínculo foi realizado ainda.");
				return;
			}
			// Verificação para as novas colunas
			//MessageBox.Show($"Destinos - Qtd: {colQtd}, Dinheiro: {colDinheiro}, Resumo: {colResumoCodigos}");

			// --- CABEÇALHOS DAS COLUNAS CRIADAS ---
			if (rangeNamePrincipal != null)
			{

				// Pega a linha do cabeçalho (a mesma onde está o "Nome")
				int linhaCabecalho = rangeNamePrincipal.Row;

				if (colQtd > 0) ws.Cells[linhaCabecalho, colQtd].Value2 = "Qtd. Realizada";
				if (colDinheiro > 0) ws.Cells[linhaCabecalho, colDinheiro].Value2 = "Valor Total Realizado";
				if (colResumoCodigos > 0) ws.Cells[linhaCabecalho, colResumoCodigos].Value2 = "Código Instrumentos";
				if (colResumoCertificados > 0) ws.Cells[linhaCabecalho, colResumoCertificados].Value2 = "Certificados";
			}

			try
			{
				foreach(var par in vinculos)
				{
					int linhaPai = par.Key;

					// SEGURANÇA: Se a linha for 0 ou morrer, pula para não dar erro
					if (linhaPai <= 0) continue;

					List<int> linhasFilhas = par.Value;

					int quantidade = linhasFilhas.Count;
					double somaTotal = 0;

					// LISTAS TEMPORÁRIAS: Guardam os textos antes de juntar
					List<string> listaCodigos = new List<string>();
					List<string> listaCertificados = new List<string>();

					// Percorre as linhas dos itens detalhados associados a este pai
					foreach(int linhaFilha in linhasFilhas)
					{
						// 1. SOMA DO DINHEIRO 
						// Busca o valor na coluna de preço detalhado (colPrecoIdx que foi mapeada)
						// Usamos colValorGlobal se foi a que sobrou do mapeamento dinâmico
						var valorCelular = ws.Cells[linhaFilha, colValorGlobal].Value;

						double valorConvertido=0; // Variável declarada, mas "vazia"
						if (valorCelular!=null && double.TryParse(valorCelular.ToString(), out valorConvertido))
						{
							somaTotal += valorConvertido;
						}

						// 2. CAPTURA DO CÓDIGO (Texto)
						// Usar as variável mapeada no MapearColunasPlanilha
						if (colCodigoOrigem > 0)
						{
							var cod = ws.Cells[linhaFilha, colCodigoOrigem].Value?.ToString();
							if (!string.IsNullOrEmpty(cod))
							{
								listaCodigos.Add(cod);
							}
						}

						// 3. CAPTURA DO CERTIFICADO (Texto)
						// Usamos a 'colCertificadoGlobal' já criada
						if (colCertificadoGlobal > 0)
						{
							var cert = ws.Cells[linhaFilha, colCertificadoGlobal].Value?.ToString();
							if (!string.IsNullOrEmpty(cert))
							{
								listaCertificados.Add(cert);
							}
						}
					}

					// ESCRITA COM TRATAMENTO DE ERRO LOCAL
					try
					{
						// ESCREVE NO EXCEL (Nas colunas mapeadas no MapearColunasPlanilha)
						// 1. Quantidade e Valor (Sempre)
						if (colQtd > 0)
							ws.Cells[linhaPai, colQtd].Value2 = quantidade;         // Value2 é mais rápido e seguro que .Value

						if (colDinheiro > 0)
						{
							ws.Cells[linhaPai, colDinheiro].Value2 = somaTotal;
							ws.Cells[linhaPai, colDinheiro].NumberFormat = "R$ #.##0,00";
						}

						// 2. Códigos (Forçando formato de texto)
						if (listaCodigos.Count > 0 && colResumoCodigos > 0)
						{
							Excel.Range rCod = ws.Cells[linhaPai, colResumoCodigos];
							rCod.NumberFormat = "@"; // @ força o formato "Texto" no Excel
													   //ws.Cells[linhaPai, colResumoCodigos].Value = string.Join(", ", listaCodigos);
							rCod.Value2 = string.Join(", ", listaCodigos);
						}

						// 3. Certificados
						if (listaCertificados.Count > 0 && colResumoCertificados > 0)
						{
							//ws.Cells[linhaPai, colResumoCertificados].Value = string.Join(", ", listaCertificados);
							Excel.Range rCert = ws.Cells[linhaPai, colResumoCertificados];
							rCert.NumberFormat = "@"; // @ força o formato "Texto" no Excel
							rCert.Value2 = string.Join(", ", listaCertificados);
						}
					}
					catch (Exception exLocal)
					{
						throw new Exception($"Erro ao escrever na Linha {linhaPai}: {exLocal.Message}");
					}
				}

				lblStatus.Text += " | Planilha atualizada!";
				lblStatus.ForeColor = Color.DarkBlue;
				//MessageBox.Show("Processamento finalizado!");
			}
			catch(Exception ex)
			{
				MessageBox.Show("Erro ao organizar: " + ex.Message);
			}

		}

		public class ItemGenerico
		{
			public int Linha { get; set; }
			public string Descricao { get;set; }
			public string Preco { get; set; }
		}

		public class ItemDetalhado
		{
			public bool Selecionado { get; set; }                   // Liga com a coluna de CheckBox
			public int Linha { get; set; }
			public string Descricao { get; set; }
			public string ValorUnitario { get; set; }
			public string NomeContrato { get; set; }
			// Exemplo de futuras colunas:
			public string Especificacao{ get; set; }
			public string Codigo { get; set; }
			public string Certificado { get; set; }

		}
		private void btnLimparItem_Click(object sender, EventArgs e)
		{
			if (dgvGenericos.SelectedRows.Count == 0) return;

			//  Identifica qual o item pai selecionado
			var itemPai = (ItemGenerico)dgvGenericos.SelectedRows[0].DataBoundItem;
			int indexPai = itemPai.Linha;

			//  Se ele existir no dicionário, removemos
			if(vinculos.ContainsKey(indexPai))
			{
				// Pegamos a lista de filhos para poder "descolorir" eles no Grid da direita
				List<int> filhosParaLimpar = vinculos[indexPai];

				// 1. NOVIDADE: Limpa a ocupaçao na memória global ---
				foreach(int linhaFilho in filhosParaLimpar)
				{
					//if(instrumentosOcupados.ContainsKey(linhaFilho))
						instrumentosOcupados.Remove(linhaFilho);
				}

				// 2. RESET VISUAL DA DIREITA (O SEGREDO AQUI)
				// Em vez de loop, vamos resetar o estilo padrão do Grid e invalidar
				// Isso força o evento CellFormatting a repintar TUDO do zero
				/*foreach (DataGridViewRow row in dgvDetalhes.Rows)
				{
					// Nota: agora usamos dgvDetalhes.Rows corretamente
					row.DefaultCellStyle.BackColor = Color.Empty;
					row.DefaultCellStyle.ForeColor = Color.Empty;
				}*/
				// 2. Remove do dicionário de vínculos
				vinculos.Remove(indexPai);

				// 3. Limpa as células no Excel
				if (wsAtiva != null)
				{
					try
					{
						wsAtiva.Cells[indexPai, colQtd].Value2 = null;
						wsAtiva.Cells[indexPai, colDinheiro].Value2 = null;
						wsAtiva.Cells[indexPai, colResumoCodigos].Value2 = null;
						wsAtiva.Cells[indexPai, colResumoCertificados].Value2 = null;
					}
					catch { /* Evita erro se o Excel estiver em modo de edição */ }
				}

				// 4. Remove do dicionário de vínculos
				//vinculos.Remove(indexPai);
				// --- O PULO DO GATO: RESET TOTAL DE ESTILOS---
				// Isso remove qualquer BackColor que tenha sido "fixado" manualmente nas linhas
				foreach(DataGridViewRow row in dgvDetalhes.Rows)
				{
					row.DefaultCellStyle = null;	// Reseta o objeto de estilo para o padrão do Grid
				}
				foreach(DataGridViewRow row in dgvGenericos.Rows)
				{
					row.DefaultCellStyle = null;
				}

				// Reset visual radical
				// 5. Volta a cor do Pai (Esquerda) para o padrão
				//dgvGenericos.SelectedRows[0].DefaultCellStyle.BackColor = Color.Empty;

				// E para a DIREITA, forçamos o Grid a "esquecer" as cores customizadas
				// Desvinculamos e vinculamos o DataSource rapidamente
				//dgvDetalhes.DataSource = null;
				//dgvDetalhes.DataSource = bsDetalhes; // bsDetalhes é o seu BindingSource global


				// Feedback visual via Refresh (CellFormatting fará o resto)
				lblStatus.Text = $"Vínculos de '{itemPai.Descricao}' removidos.";
				lblStatus.ForeColor = Color.OrangeRed;

				// 6. FORÇA O REDESENHO TOTAL
				//dgvDetalhes.Refresh();
				//dgvGenericos.Refresh();
				dgvDetalhes.Invalidate();	// Força repintura total
				dgvGenericos.Invalidate();
			}
		}
		

		private void dgvDetalhes_KeyDown(object sender, KeyEventArgs e)
		{
			// Se o usuário apertar a tecla ESPAÇO
			if(e.KeyCode == Keys.Space)
			{
				// Impede que o Grid role a página ou faça outra ação padrão
				e.Handled=true;
				e.SuppressKeyPress=true;

				if (dgvDetalhes.SelectedRows.Count > 0)
				{
					foreach (DataGridViewRow row in dgvDetalhes.SelectedRows)
					{
						// Pega o estado atual do checkbox e inverte (Toggle)
						bool marcado = false;
						if(row.Cells["chkColuna"].Value != null)
						{
							marcado = (bool)row.Cells["chkColuna"].Value;
						}

						row.Cells["chkColuna"].Value = !marcado;
					}
					// Força o Grid a processar a mudança visual imediatamente
					//dgvDetalhes.RefreshEdit();
					//dgvDetalhes.EndEdit();
					
					// Força a interface a atualizar as caixinhas visualmente
					dgvDetalhes.EndEdit();

					//e.Handled = true; // Diz ao Windows que já tratamos a tecla
				}
			}
		}

		private void txtPesquisa_TextChanged(object sender, EventArgs e)
		{
			string termo = txtPesquisa.Text.ToLower().Trim();

			// Se o TextBox estiver vazio, mostra tudo e PARA aqui (return)
			if (string.IsNullOrEmpty(termo))
			{
				bsDetalhes.RemoveFilter();  //Mostra tudo instantaneamente
				return;
			}

			// Filtra a lista na memória (Muito mais rápido que mexer na interface)
			var listaOriginal = (List<ItemDetalhado>)bsDetalhes.DataSource;

			var listaFiltrada = listaOriginal.Where(x =>
			(x.Descricao != null && x.Descricao.ToLower().Contains(termo)) ||
			(x.Especificacao != null && x.Especificacao.ToLower().Contains(termo)) ||
			(x.Codigo != null && x.Codigo.ToLower().Contains(termo)) ||
			(x.ValorUnitario!=null && x.ValorUnitario.Contains(termo))
			).ToList();

			// Atualiza o que o Grid mostra sem redesenhar as linhas uma a uma
			dgvDetalhes.DataSource = listaFiltrada;

			dgvDetalhes.Refresh();
		}

		private void btnProcessarSobras_Click(object sender, EventArgs e)
		{
			if (rangeContrato == null)
			{
				MessageBox.Show("Âncora 'CONTRATO' não localizada. Tente mapear a planilha novamente.");
				return;
			}
			// 1.  identifica as sobras usando LINQ
			var gruposParaCriar = ((List<ItemDetalhado>)bsDetalhes.DataSource)
				.Where(x => !instrumentosOcupados.ContainsKey(x.Linha))
				.GroupBy(x => new { x.Descricao, x.ValorUnitario })
				.Select(g => new
				{
					NomeBase = g.Key.Descricao,
					PrecoUnit = g.Key.ValorUnitario,
					Quantidade = g.Count(),
					LinhasFilhas = g.Select(i => i.Linha).ToList()
				}).ToList();

			if(gruposParaCriar.Count==0)
			{
				MessageBox.Show("Não há itens sobrando para agrupar.");
				return;
			}

			try
			{
				// 2. Localiza a linha do CONTRATO (a âncora)
				int linhaCorte = rangeContrato.Row;
				int qtdNovasLinhas = gruposParaCriar.Count;

				// 3. ABRE ESPAÇO NO EXCEL (Inserção em bloco)
				// Selecionamos o número de linhas necessárias acima do contrato
				Excel.Range rangeParaInserir = wsAtiva.Range[wsAtiva.Cells[linhaCorte, 1], wsAtiva.Cells[linhaCorte + qtdNovasLinhas - 1, 1]];
				rangeParaInserir.EntireRow.Insert(Excel.XlInsertShiftDirection.xlShiftDown);

				// --- LINHA MAIS IMPORTANTE: CORREÇÃO DE MEMÓRIA ---
				// Agora que o Excel empurrou tudo para baixo, avisamos nossos objetos
				CorrigirEnderecosAposInsercao(linhaCorte, qtdNovasLinhas);

				// 4. PREENCHE OS NOVOS ITENS NO EXCEL
				int linhaAtual = linhaCorte;
				string etiquetaStatus = "[A MAIS - SEM ITEM NO CONTRATO]";

				foreach(var grupo in gruposParaCriar)
				{
					// Nome do Item (descrição do grupo)
					wsAtiva.Cells[linhaAtual, rangeNamePrincipal.Column].Value2 = grupo.NomeBase;

					// O Preço na coluna "Valor unitário" na Lista 1 (mapeado no Load)
					if(colPrecoLista1>0)
					{
						// Escrever o preço que o LINQ trouxe na Lista 2
						wsAtiva.Cells[linhaAtual, colPrecoLista1].Value2 = grupo.PrecoUnit;
					}

					// Coluna de Status (2 colunas após Certificados para segurança)
					wsAtiva.Cells[linhaAtual, colResumoCertificados + 1].Value2 = etiquetaStatus;

					// 5. CRIA O VÍNCULO AUTOMÁTICO NA MEMÓRIA
					// Registrar o nomo "Pai" no dicionário de vínculos
					if (!vinculos.ContainsKey(linhaAtual))
						vinculos[linhaAtual] = new List<int>();

					foreach(int linhaFilho in grupo.LinhasFilhas)
					{
						// Como chamamos o 'CorrigirEnderecos' antes, 'linhaFilho' já está com o valor novo!
						vinculos[linhaAtual].Add(linhaFilho);
						instrumentosOcupados[linhaFilho] = linhaAtual;
					}

					linhaAtual++;
				}

				// 6. FINALIZAÇÃO
				// Atualiza a planilha (soma, certificados, etc) usando o método que já temos
				btnOrganizar_Click(null, null);

				// Regarrega a lista da Esquerda para mostrar os novos itens criados
				MapearColunasPlanilha();

				lblStatus.Text = $"Sucesso! {qtdNovasLinhas} novos grupos criados e vinculados.";
				lblStatus.ForeColor = Color.DarkGreen;
			}
			catch (Exception ex)
			{
				MessageBox.Show("Erro ao processar sobras: " + ex.Message);
			}
		}

		private void CorrigirEnderecosAposInsercao(int linhaCorte, int quantidadeInserida)
		{
			// 1. Atualiza a lista principal de dados (RAM)
			var listaCompleta = (List < ItemDetalhado >) bsDetalhes.DataSource;
			foreach(var item in listaCompleta.Where(x=>x.Linha >= linhaCorte))
			{
				item.Linha += quantidadeInserida;

			}

			// 2. Atualiza o dicionário de ocupação (RAM)
			// Criamos um novo para evitar erro de "coleção modificada" durante o loop
			var novoOcupados = new Dictionary<int, int>();
			foreach(var par in instrumentosOcupados)
			{
				int filho = (par.Key >= linhaCorte) ? par.Key + quantidadeInserida : par.Key;
				int pai = (par.Value >= linhaCorte) ? par.Value + quantidadeInserida : par.Value;
				novoOcupados.Add(filho, pai);
			}
			instrumentosOcupados = novoOcupados;

			// 3. Atualiza os vinculos existentes
			var novoVinculos = new Dictionary<int, List< int >> ();
			foreach(var par in vinculos)
			{
				int pai = (par.Key>=linhaCorte)?par.Key+quantidadeInserida:par.Key;
				var novosFilhos = par.Value.Select(f => f >= linhaCorte ? f + quantidadeInserida : f).ToList();
				novoVinculos.Add(pai, novosFilhos);
			}
			vinculos = novoVinculos;
		}
	}
}
