using Microsoft.Office.Core;
using Microsoft.Office.Interop.Word;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;
using System.Windows.Shapes;
using Task = System.Threading.Tasks.Task;
using Application = Microsoft.Office.Interop.Word.Application;
using System.IO;
using Path = System.IO.Path;
using System.Linq.Expressions;

namespace PeriTAB
{
    public partial class MyUserControl : UserControl
    {
        // Dicionário de instância para mapear o nome do estilo ao botão
        public readonly Dictionary<string, Button> Dicionario_Estilo_e_Botao = new Dictionary<string, Button>();
        public readonly Dictionary<Button, string> Dicionario_Botao_e_Estilo = new Dictionary<Button, string>();

        public Microsoft.Office.Tools.CustomTaskPane TaskPane { get; internal set; }
        public Document Document { get; internal set; }

        public MyUserControl()
        {
            InitializeComponent();

            // Define os estilos e botões associados
            var estilos_e_botoes = new (string, Button)[]
            {
                 ("01 - Sem Formatação (PeriTAB)", button_sem_formatacao)
                ,("02 - Corpo do Texto (PeriTAB)", button_corpo_do_texto)
                ,("03 - Parágrafo Numerado (PeriTAB)", button_paragrafo_numerado)
                ,("04 - Citações (PeriTAB)", button_citacoes)
                ,("05 - Seção_1 (PeriTAB)", button_secao_1)
                ,("06 - Seção_2 (PeriTAB)", button_secao_2)
                ,("07 - Seção_3 (PeriTAB)", button_secao_3)
                ,("08 - Seção_4 (PeriTAB)", button_secao_4)
                ,("09 - Seção_5 (PeriTAB)", button_secao_5)
                ,("10 - Enumerações (PeriTAB)", button_enumeracao)
                ,("11 - Figuras (PeriTAB)", button_figuras)
                ,("12 - Legendas de Figuras (PeriTAB)", button_legendas_de_figuras)
                ,("13 - Texto de Figuras (PeriTAB)", button_textos_de_figuras)
                ,("14 - Legendas de Tabelas (PeriTAB)", button_legendas_de_tabelas)
                ,("15 - Quesitos (PeriTAB)", button_quesitos)
                ,("16 - Fecho (PeriTAB)", button_fecho)
                ,("17 - Notas de rodapé (PeriTAB)", button_notas_de_rodape)
            };

            // Dicionário associando os botões aos seus estilos (Preenche o dicionário usando um loop)
            foreach (var item in estilos_e_botoes)
            {
                Dicionario_Estilo_e_Botao.Add(item.Item1, item.Item2);
            }

            // Implementa o dicionario invertido
            Dicionario_Botao_e_Estilo = Dicionario_Estilo_e_Botao.ToDictionary(par => par.Value, par => par.Key);
        }

        private void MyUserControl_Load(object sender, EventArgs e)
        {
        }

        private async void MyUserControl_Button_Click(object sender, EventArgs e)
        {
            Application Application = Globals.ThisAddIn.Application;

            Button Button = (Button)sender;
            Button.Invoke((Action)(() => Button.Enabled = false));

            try
            {
                Application.ScreenUpdating = false;
                Application.UndoRecord.StartCustomRecord("");

                Importa_todos_estilos();
                string estilo_nome = Dicionario_Botao_e_Estilo[sender as Button];


                List<Paragraph> list_Paragraph = new List<Paragraph>();
                foreach (Paragraph p in Application.Selection.Paragraphs)
                {
                    list_Paragraph.Add(p);
                }

                // Deletes
                foreach (Paragraph p in list_Paragraph)
                {
                    if (new List<string>
                {
                    "04 - Citações (PeriTAB)",
                    "05 - Seção_1 (PeriTAB)",
                    "06 - Seção_2 (PeriTAB)",
                    "07 - Seção_3 (PeriTAB)",
                    "08 - Seção_4 (PeriTAB)",
                    "09 - Seção_5 (PeriTAB)",
                    "11 - Figuras (PeriTAB)",
                    "12 - Legendas de Figuras (PeriTAB)",
                    "13 - Texto de Figuras (PeriTAB)",
                    "14 - Legendas de Tabelas (PeriTAB)",
                    "15 - Quesitos (PeriTAB)",
                    "16 - Fecho (PeriTAB)"
                }.Contains(estilo_nome))
                    {
                        Deleta_Paragrafos_Em_Branco(p, p.Previous());
                    }

                    if (new List<string>
                {
                    "04 - Citações (PeriTAB)",
                }.Contains(estilo_nome))
                    {
                        Deleta_Paragrafos_Em_Branco(p, p.Next());
                    }

                    if (new List<string>
                {
                    "05 - Seção_1 (PeriTAB)",
                    "06 - Seção_2 (PeriTAB)",
                    "07 - Seção_3 (PeriTAB)",
                    "08 - Seção_4 (PeriTAB)",
                    "09 - Seção_5 (PeriTAB)"
                }.Contains(estilo_nome))
                    {
                        Deleta_prefixo(p, new Regex(@"^\s*(M{0,3}(CM|CD|D?C{0,3})(XC|XL|L?X{0,3})(IX|IV|V?I{0,3})(\.\d+)*\s*[-\u2013]\s*)")); // Expressão regular para identificar prefixos de números romanos + ponto + número arabico + espaços + hífen ou en-dash + espaços
                    }
                }

                // Aplica Estilo
                foreach (Paragraph p in list_Paragraph)
                {
                    try { p.set_Style((object)estilo_nome); }
                    catch (System.Runtime.InteropServices.COMException) { } //Para impedir erro em parágrafos com modificação não permitida, como ContentControls
                }

                // Ajuste de formatação
                foreach (Paragraph p in list_Paragraph)
                {
                    if (new List<string>
                {
                    "05 - Seção_1 (PeriTAB)",
                    "06 - Seção_2 (PeriTAB)",
                    "07 - Seção_3 (PeriTAB)",
                    "08 - Seção_4 (PeriTAB)",
                    "09 - Seção_5 (PeriTAB)",
                    "14 - Legendas de Tabelas (PeriTAB)",
                    "15 - Quesitos (PeriTAB)"
                }.Contains(estilo_nome))
                    {
                        Zera_SpaceBefore_Se_paragrafo_anterior(p, new List<string> { "05 - Seção_1 (PeriTAB)", "06 - Seção_2 (PeriTAB)", "07 - Seção_3 (PeriTAB)", "08 - Seção_4 (PeriTAB)", "09 - Seção_5 (PeriTAB)" });
                        Zera_SpaceBefore_Se_paragrafo_anterior(p.Next(), new List<string> { "05 - Seção_1 (PeriTAB)", "06 - Seção_2 (PeriTAB)", "07 - Seção_3 (PeriTAB)", "08 - Seção_4 (PeriTAB)", "09 - Seção_5 (PeriTAB)" });
                    }
                    if (new List<string>
                {
                    "02 - Corpo do Texto (PeriTAB)"
                }.Contains(estilo_nome))
                    {
                        SpaceBefore18_Se_paragrafo_anterior_tabela_ou_figura(p);
                        SpaceAfter18_Se_paragrafo_seguinte_tabela(p);
                    }
                    if (new List<string>
                {
                    "10 - Enumerações (PeriTAB)"
                }.Contains(estilo_nome))
                    {
                        SpaceBefore18_Se_paragrafo_anterior_tabela_ou_figura(p);
                        SpaceAfter18_Se_paragrafo_seguinte_tabela(p);
                    }
                    if (new List<string>
                {
                    "12 - Legendas de Figuras (PeriTAB)"
                }.Contains(estilo_nome))
                    {
                        Alinha_Legenda_de_Figura(p);
                        if (p.Next() != null) Alinha_Texto_de_Figura(p.Next());
                    }
                    if (new List<string>
                {
                    "13 - Texto de Figuras (PeriTAB)"
                }.Contains(estilo_nome))
                    {
                        Alinha_Texto_de_Figura(p);
                    }
                    if (new List<string>
                {
                    "14 - Legendas de Tabelas (PeriTAB)"
                }.Contains(estilo_nome))
                    {
                        await Alinha_Legenda_de_Tabela(p);
                    }
                    if (new List<string>
                {
                    "15 - Quesitos (PeriTAB)"
                }.Contains(estilo_nome))
                    {
                        Ajusta_Quesito(p, new Regex(@"^\s*([a-zA-Z0-9]+\s*[-\u2013.)])\s*")); // Expressão regular para identificar numeração de quesitos
                    }
                }
            }
            finally
            {
                Application.UndoRecord.EndCustomRecord();
                Application.ScreenUpdating = true;
                Button.Invoke((Action)(() => Button.Enabled = true));
            }
        }

        public void Alinha_Legenda_de_Figura(Paragraph p)
        {
            PageSetup sectionPageSetup = p.Range.Sections[1].PageSetup;
            Paragraph previousParagraph = p.Previous();
            if (previousParagraph == null) return;

            float LeftMargin = sectionPageSetup.LeftMargin;
            float RightMargin = sectionPageSetup.RightMargin;
            float PageWidth = sectionPageSetup.PageWidth;

            float minLeftPosition = PageWidth;
            float maxRightPosition = 0;

            //await Forca_Recalculo_Layout_Word();

            // FIGURA(S) NO PARÁGRAFO ANTERIOR (SEM TABELAS)
            //if (previousParagraph.Range.InlineShapes.Count > 0)
            if (previousParagraph.Range.InlineShapes.Count > 0 && !previousParagraph.Range.Information[WdInformation.wdWithInTable] && !p.Range.Information[WdInformation.wdWithInTable])
            {
                foreach (InlineShape Imagem in previousParagraph.Range.InlineShapes)
                {
                    // ERRO NO CALCULO DA INFORMATION. NAO SEI POR QUE, MAS QUANDO CALCULA PELA SEGUNDA E/OU TERCEIRA VEZ, FUNCIONA. - AINDA ASSIM HÁ UM ERRO INTERMITENTE QUE NÃO CONSEGUI SOLUCIONAR
                    float LeftPosition = Imagem.Range.get_Information(WdInformation.wdHorizontalPositionRelativeToPage);
                    LeftPosition = Imagem.Range.get_Information(WdInformation.wdHorizontalPositionRelativeToPage);
                    LeftPosition = Imagem.Range.get_Information(WdInformation.wdHorizontalPositionRelativeToPage);
                    float RightPosition = LeftPosition + Imagem.Width;

                    minLeftPosition = Math.Min(minLeftPosition, LeftPosition);
                    maxRightPosition = Math.Max(maxRightPosition, RightPosition);
                }
                p.Range.ParagraphFormat.LeftIndent = minLeftPosition - LeftMargin;
                p.Range.ParagraphFormat.RightIndent = PageWidth - maxRightPosition - RightMargin;

                ////Ajuste para tabela
                //if (previousParagraph.Range.Information[WdInformation.wdWithInTable] && p.Range.Information[WdInformation.wdWithInTable])
                //{
                //    // Teste para mesma tabela
                //    Table Table1 = previousParagraph.Range.Tables[1];
                //    Table Table2 = p.Range.Tables[1];
                //    Table1.ID = "tabela 1";
                //    if (Table2.ID == "tabela 1")
                //    {
                //        Table tabela = Table1;

                //        // Teste para mesma celula
                //        Cell Cell1 = previousParagraph.Range.Cells[1];
                //        Cell Cell2 = p.Range.Cells[1];
                //        Cell1.ID = "celula 1";
                //        if (Cell2.ID == "celula 1")
                //        {
                //            Cell celula = Cell1;

                //            float larguraEsquerda = 0;
                //            for (int n = 1; n < celula.ColumnIndex; n++)
                //            {
                //                larguraEsquerda += tabela.Cell(celula.RowIndex, n).Width;
                //            }
                //            p.Range.ParagraphFormat.LeftIndent -= larguraEsquerda + tabela.LeftPadding;

                //            float larguraDireita = 0;
                //            for (int n = celula.ColumnIndex + 1; n <= tabela.Rows[1].Cells.Count; n++)
                //            {
                //                larguraDireita += tabela.Cell(celula.RowIndex, n).Width;
                //            }

                //            p.Range.ParagraphFormat.RightIndent -= larguraDireita + tabela.RightPadding;
                //        }
                //    }
                //}
            }
            // UMA TELA DE DESENHO NO PARÁGRAFO ANTERIOR (SEM TABELAS)
            if (previousParagraph.Range.ShapeRange.Count == 1 && !previousParagraph.Range.Information[WdInformation.wdWithInTable] && !p.Range.Information[WdInformation.wdWithInTable])
            {
                if (previousParagraph.Range.ShapeRange.Type == MsoShapeType.msoCanvas)
                {
                    // Obtém o recuo da tela de desenho
                    float Tela_LeftPosition = previousParagraph.Range.ShapeRange.Anchor.Information[WdInformation.wdHorizontalPositionRelativeToPage];
                    //Tela_LeftPosition = previousParagraph.Range.ShapeRange.Anchor.Information[WdInformation.wdHorizontalPositionRelativeToPage];
                    //Tela_LeftPosition = previousParagraph.Range.ShapeRange.Anchor.Information[WdInformation.wdHorizontalPositionRelativeToPage];

                    if (previousParagraph.Range.ShapeRange.Line.Style == MsoLineStyle.msoLineStyleMixed)
                    {
                        // Tela de desenho sem borda
                        foreach (Microsoft.Office.Interop.Word.Shape Imagem in previousParagraph.Range.ShapeRange[1].CanvasItems)
                        {
                            if (Imagem.Type == MsoShapeType.msoPicture)
                            {
                                float LeftPosition = Imagem.Left * 20; //ERRO NO CALCULO DA .LEFT. CORRIGIDO APÓS MULTIPLICAR POR 20. NÃO SE SABE POR QUE.
                                float RightPosition = LeftPosition + Imagem.Width;

                                minLeftPosition = Math.Min(minLeftPosition, LeftPosition);
                                maxRightPosition = Math.Max(maxRightPosition, RightPosition);
                            }
                        }

                        p.Range.ParagraphFormat.LeftIndent = Tela_LeftPosition + minLeftPosition - LeftMargin;
                        p.Range.ParagraphFormat.RightIndent = PageWidth - Tela_LeftPosition - maxRightPosition - RightMargin;
                    }
                    else
                    {
                        float Tela_Width = previousParagraph.Range.ShapeRange[1].Width;
                        // Tela de desenho com borda
                        p.Range.ParagraphFormat.LeftIndent = Tela_LeftPosition - LeftMargin;
                        p.Range.ParagraphFormat.RightIndent = PageWidth - Tela_LeftPosition - Tela_Width - RightMargin;
                    }
                }
            }
            //PARÁGRAFO DA LEGENDA E DA(S) FIGURA(S) COM TABELA
            if (previousParagraph.Range.Information[WdInformation.wdWithInTable] && p.Range.Information[WdInformation.wdWithInTable])
            {
                Paragraph _previousParagraph = previousParagraph;
                while (_previousParagraph.Range.Cells.Count == 0)
                {
                    _previousParagraph = _previousParagraph.Previous();
                }

                Table Table1 = _previousParagraph.Range.Tables[1];
                Table Table2 = p.Range.Tables[1];
                Table1.ID = "tabela 1";
                if (Table2.ID == "tabela 1")
                {
                    Table tabela = Table1;
                    //Cell Cell1 = _previousParagraph.Range.Cells[1];
                    //Cell Cell2 = p.Range.Cells[1];
                    //Cell1.ID = "celula 1";
                    Cell celula = _previousParagraph.Range.Cells[1];
                    // Legenda e Figura(s) na mesma célula
                    //if (Cell2.ID == "celula 1")
                    //{
                    bool encontrou_imagem = false;
                        foreach (InlineShape Imagem in celula.Range.InlineShapes)
                        {
                            // ERRO NO CALCULO DA INFORMATION. NAO SEI POR QUE, MAS QUANDO CALCULA PELA SEGUNDA E/OU TERCEIRA VEZ, FUNCIONA. - AINDA ASSIM HÁ UM ERRO INTERMITENTE QUE NÃO CONSEGUI SOLUCIONAR
                            float LeftPosition = Imagem.Range.get_Information(WdInformation.wdHorizontalPositionRelativeToPage);
                            LeftPosition = Imagem.Range.get_Information(WdInformation.wdHorizontalPositionRelativeToPage);
                            LeftPosition = Imagem.Range.get_Information(WdInformation.wdHorizontalPositionRelativeToPage);
                            float RightPosition = LeftPosition + Imagem.Width;

                            minLeftPosition = Math.Min(minLeftPosition, LeftPosition);
                            maxRightPosition = Math.Max(maxRightPosition, RightPosition);
                            encontrou_imagem = true;
                        }
                        if (encontrou_imagem)
                        {
                            p.Range.ParagraphFormat.LeftIndent = minLeftPosition - LeftMargin;
                            p.Range.ParagraphFormat.RightIndent = PageWidth - maxRightPosition - RightMargin;

                            float larguraEsquerda = 0;
                            for (int n = 1; n < celula.ColumnIndex; n++)
                            {
                                larguraEsquerda += tabela.Cell(celula.RowIndex, n).Width;
                            }
                            p.Range.ParagraphFormat.LeftIndent -= larguraEsquerda + tabela.LeftPadding;

                            float larguraDireita = 0;
                            for (int n = celula.ColumnIndex + 1; n <= tabela.Rows[1].Cells.Count; n++)
                            {
                                larguraDireita += tabela.Cell(celula.RowIndex, n).Width;
                            }

                            p.Range.ParagraphFormat.RightIndent -= larguraDireita + tabela.RightPadding;
                        }
                    //}
                    //// Legenda e Figura(s) em células diferentes
                    //else
                    //{
                    //    foreach (InlineShape Imagem in Cell1.Range.InlineShapes)
                    //    {
                    //        // ERRO NO CALCULO DA INFORMATION. NAO SEI POR QUE, MAS QUANDO CALCULA PELA SEGUNDA E/OU TERCEIRA VEZ, FUNCIONA. - AINDA ASSIM HÁ UM ERRO INTERMITENTE QUE NÃO CONSEGUI SOLUCIONAR
                    //        float LeftPosition = Imagem.Range.get_Information(WdInformation.wdHorizontalPositionRelativeToPage);
                    //        LeftPosition = Imagem.Range.get_Information(WdInformation.wdHorizontalPositionRelativeToPage);
                    //        LeftPosition = Imagem.Range.get_Information(WdInformation.wdHorizontalPositionRelativeToPage);
                    //        float RightPosition = LeftPosition + Imagem.Width;

                    //        minLeftPosition = Math.Min(minLeftPosition, LeftPosition);
                    //        maxRightPosition = Math.Max(maxRightPosition, RightPosition);
                    //    }
                    //    p.Range.ParagraphFormat.LeftIndent =  minLeftPosition - LeftMargin;
                    //    p.Range.ParagraphFormat.RightIndent = PageWidth - maxRightPosition - RightMargin;
                    //}
                }
            }
            // PARÁGRAFO DA LEGENDA SEM TABELA E PARÁGRAFO DA(S) FIGURA(S) COM TABELA
            if (!p.Range.Information[WdInformation.wdWithInTable] && previousParagraph.Range.Information[WdInformation.wdWithInTable])
            {
                Table tabela = previousParagraph.Range.Tables[1];

                // tabela sem borda
                if (tabela.Borders[WdBorderType.wdBorderTop].LineStyle == WdLineStyle.wdLineStyleNone &&
                    tabela.Borders[WdBorderType.wdBorderBottom].LineStyle == WdLineStyle.wdLineStyleNone)
                {
                    foreach (Cell Cell in tabela.Range.Cells)
                    {
                        foreach (InlineShape Imagem in Cell.Range.InlineShapes)
                        {
                            float PageLeftPosition = Imagem.Range.get_Information(WdInformation.wdHorizontalPositionRelativeToPage);
                            float TextLeftPosition = Imagem.Range.get_Information(WdInformation.wdHorizontalPositionRelativeToTextBoundary);
                            float LeftPosition = PageLeftPosition + TextLeftPosition;
                            float RightPosition = 0;

                            // O Word retorna posições diferentes para InlineShape em tabela: com uma única
                            // figura centralizada, é necessário considerar o deslocamento relativo ao texto;
                            // com várias figuras, a posição relativa à página já contém esse deslocamento.
                            // Esse IF corrige esse problema.
                            if (Cell.Range.InlineShapes.Count == 1) RightPosition = LeftPosition + Imagem.Width;
                            else RightPosition = PageLeftPosition + Imagem.Width;

                            minLeftPosition = Math.Min(minLeftPosition, LeftPosition);
                            maxRightPosition = Math.Max(maxRightPosition, RightPosition);
                        }
                    }

                    p.Range.ParagraphFormat.LeftIndent = minLeftPosition - LeftMargin;
                    p.Range.ParagraphFormat.RightIndent = PageWidth - maxRightPosition - RightMargin;
                }
                // tabela com borda
                else
                {
                    float PageLeftPosition = tabela.Range.get_Information(WdInformation.wdHorizontalPositionRelativeToPage);
                    float TextLeftPosition = tabela.Range.get_Information(WdInformation.wdHorizontalPositionRelativeToTextBoundary);

                    float maxTabela_Width = 0;
                    for (int i = 1; i <= Math.Min(10, tabela.Rows.Count); i++)
                    {
                        Row linha = tabela.Rows[i];

                        float larguraLinha = 0;
                        foreach (Cell celula in linha.Cells)
                        {
                            larguraLinha += celula.Width;
                        }

                        maxTabela_Width = Math.Max(maxTabela_Width, larguraLinha);
                    }

                    p.Range.ParagraphFormat.LeftIndent = PageLeftPosition - LeftMargin - tabela.LeftPadding - TextLeftPosition;
                    p.Range.ParagraphFormat.RightIndent = PageWidth - PageLeftPosition - maxTabela_Width - RightMargin + tabela.LeftPadding + TextLeftPosition;
                }
            }
        }

        public void Alinha_Texto_de_Figura(Paragraph p)
        {
            if ((((Microsoft.Office.Interop.Word.Style)p.get_Style()).NameLocal.ToString()) == "13 - Texto de Figuras (PeriTAB)")
            {
                if (p.Previous() != null)
                {
                    if ((((Microsoft.Office.Interop.Word.Style)p.Previous().get_Style()).NameLocal.ToString()) == "12 - Legendas de Figuras (PeriTAB)")
                    {
                        p.Range.ParagraphFormat.LeftIndent = p.Previous().Range.ParagraphFormat.LeftIndent;
                        p.Range.ParagraphFormat.RightIndent = p.Previous().Range.ParagraphFormat.RightIndent;
                        p.Previous().Range.ParagraphFormat.SpaceAfter = 0;
                        p.Previous().Range.ParagraphFormat.KeepWithNext = -1;
                    }
                }
            }
        }
        private async Task Alinha_Legenda_de_Tabela(Paragraph p)
        {
            PageSetup sectionPageSetup = p.Range.Sections[1].PageSetup;
            Paragraph nextParagraph = p.Next();
            if (nextParagraph == null) return;

            float LeftMargin = sectionPageSetup.LeftMargin;
            float RightMargin = sectionPageSetup.RightMargin;
            float PageWidth = sectionPageSetup.PageWidth;

            await Forca_Recalculo_Layout_Word();

            // UMA FIGURA NO PARÁGRAFO POSTERIOR
            if (nextParagraph.Range.InlineShapes.Count == 1)
            {
                InlineShape Imagem = nextParagraph.Range.InlineShapes[1];

                // ERRO NO CALCULO DA INFORMATION. NAO SEI POR QUE, MAS QUANDO CALCULA PELA SEGUNDA VEZ, FUNCIONA. - AINDA ASSIM HÁ UM ERRO INTERMITENTE QUE NÃO CONSEGUI SOLUCIONAR (adicionei um terceiro calculo de information para tentar solucionar o problema intermitente)
                // Teste: tirar coisas repetidas e colcoar a funcao Forca_Recalculo_Layout_Word
                //await Forca_Recalculo_Layout_Word();
                float LeftPosition = Imagem.Range.get_Information(WdInformation.wdHorizontalPositionRelativeToTextBoundary);
                //LeftPosition = Imagem.Range.get_Information(WdInformation.wdHorizontalPositionRelativeToPage);
                //LeftPosition = Imagem.Range.get_Information(WdInformation.wdHorizontalPositionRelativeToPage);
                float RightPosition = LeftPosition + Imagem.Width;

                p.Range.ParagraphFormat.LeftIndent = LeftPosition - LeftMargin;
                p.Range.ParagraphFormat.RightIndent = PageWidth - RightPosition - RightMargin;
            }
            // UMA TABELA NO PARÁGRAFO POSTERIOR
            if (nextParagraph.Range.Tables.Count == 1)
            {
                Table tabela = nextParagraph.Range.Tables[1];
                //await Forca_Recalculo_Layout_Word();
                float TextLeftPosition = tabela.Range.get_Information(WdInformation.wdHorizontalPositionRelativeToTextBoundary);
                float PageLeftPosition = tabela.Range.get_Information(WdInformation.wdHorizontalPositionRelativeToPage);
                //PageLeftPosition = tabela.Range.get_Information(WdInformation.wdHorizontalPositionRelativeToPage);

                float maxTabela_Width = 0;
                
                for (int row = 1; row <= Math.Min(10, tabela.Rows.Count); row++)
                {
                    float larguraLinha = 0;

                    for (int col = 1; col <= tabela.Columns.Count; col++)
                    {
                        try
                        {
                            Cell celula = tabela.Cell(row, col);

                            // Verifica se a célula realmente pertence à linha atual (não foi mesclada de outra linha)
                            if (celula.RowIndex == row)
                            {
                                larguraLinha += celula.Width;
                            }
                        }
                        catch (COMException)
                        {
                            // Célula não existe (por exemplo, foi mesclada e não está acessível)
                            continue;
                        }
                    }

                    maxTabela_Width = Math.Max(maxTabela_Width, larguraLinha);
                }


                p.Range.ParagraphFormat.LeftIndent = PageLeftPosition - LeftMargin - tabela.LeftPadding - TextLeftPosition;
                p.Range.ParagraphFormat.RightIndent = PageWidth - PageLeftPosition - maxTabela_Width - RightMargin + tabela.LeftPadding + TextLeftPosition;
            }
        }

        private async Task Forca_Recalculo_Layout_Word()
        {
            Application Application = Globals.ThisAddIn.Application;

            Application.ActiveDocument.Repaginate();
            Application.ScreenRefresh();

            await Task.Yield();
        }
        private void Zera_SpaceBefore_Se_paragrafo_anterior(Paragraph p, List<string> list)
        {
            if (p != null)
            {
                Paragraph PreviousParagraph = p.Previous();
                if (PreviousParagraph != null)
                {
                    if (list.Contains(p.Previous().get_Style().NameLocal))
                    {
                        p.Range.ParagraphFormat.SpaceBefore = 0;
                    }
                }
            }
        }

        private void SpaceBefore18_Se_paragrafo_anterior_tabela_ou_figura(Paragraph p)
        {
            if (p != null)
            {
                Paragraph PreviousParagraph = p.Previous();
                if (PreviousParagraph != null)
                {
                    if (PreviousParagraph.Range.Tables.Count > 0 || PreviousParagraph.Range.InlineShapes.Count > 0)
                    {
                        p.Range.ParagraphFormat.SpaceBefore = 18;
                    }
                }
            }
        }

        private void SpaceAfter18_Se_paragrafo_seguinte_tabela(Paragraph p)
        {
            if (p != null)
            {
                Paragraph NextParagraph = p.Next();
                if (NextParagraph != null)
                {
                    if (NextParagraph.Range.Tables.Count > 0)
                    {
                        p.Range.ParagraphFormat.SpaceAfter = 18;
                    }
                }
            }
        }

        public void Importa_todos_estilos()
        {
            Application Application = Globals.ThisAddIn.Application;
            string ActiveDocument_FullName = Application.ActiveDocument.FullName;
            try
            {
                Application.OrganizerCopy(Ribbon.Variables.Caminho_template, ActiveDocument_FullName, "Normal", WdOrganizerObject.wdOrganizerObjectStyles);
            } catch (COMException) 
            {
                if (!File.Exists(ActiveDocument_FullName))
                {
                    MessageBox.Show(
                        "Ocorreu um erro ao acessar o documento ativo.\n" +
                        "Isso pode ocorrer quando o documento está em um caminho muito longo.\n\n" +
                        "Caminho atual:\n" + ActiveDocument_FullName,
                        "PeriTAB - Caminho do documento ativo",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning
                    );
                }
                return;
            }
            Application.OrganizerCopy(Ribbon.Variables.Caminho_template, ActiveDocument_FullName, "Legenda", WdOrganizerObject.wdOrganizerObjectStyles);
            Application.OrganizerCopy(Ribbon.Variables.Caminho_template, ActiveDocument_FullName, "Texto de nota de rodapé", WdOrganizerObject.wdOrganizerObjectStyles);
            Application.OrganizerCopy(Ribbon.Variables.Caminho_template, ActiveDocument_FullName, "Rodapé", WdOrganizerObject.wdOrganizerObjectStyles);
            List<string> listaEstilos = Dicionario_Estilo_e_Botao.Keys.ToList();
            foreach (string estilo in listaEstilos)
            {
                Application.OrganizerCopy(Ribbon.Variables.Caminho_template, ActiveDocument_FullName, estilo, WdOrganizerObject.wdOrganizerObjectStyles);
            }
        }

        private void Deleta_Paragrafos_Em_Branco(Paragraph paragrafoInicial, Paragraph paragrafoDirecao) // pode ser p.Previous() ou p.Next()
        {
            Paragraph paragrafoAtual = paragrafoDirecao;

            while (paragrafoAtual != null && string.IsNullOrWhiteSpace(paragrafoAtual.Range.Text))
            {
                try
                {
                    paragrafoAtual.Range.Delete();
                    paragrafoAtual = (paragrafoAtual == paragrafoInicial.Next()) ? paragrafoAtual.Next() : paragrafoAtual.Previous();
                }
                catch { return; }
            }
        }
        private void Deleta_prefixo(Paragraph p, Regex prefixo)  //Deleta parágrafos anteriores em branco ou apenas com espaços
        {
            Match match = prefixo.Match(p.Range.Text);
            if (match.Success)
            {
                Range prefixRange = p.Range.Duplicate; // Cria um range duplicado para não afetar o original
                prefixRange.Fields.Unlink();
                prefixRange.Start = p.Range.Start;     // Início do range = início do parágrafo
                prefixRange.End = p.Range.Start + match.Length; // Final do range = tamanho do prefixo identificado
                prefixRange.Delete();
            }
        }
        private void Ajusta_Quesito(Paragraph p, Regex prefixo)  //Deleta parágrafos anteriores em branco ou apenas com espaços
        {
            Match match = prefixo.Match(p.Range.Text);
            if (match.Success)
            {
                p.Range.Font.Bold = 0; // Remove o negrito de todo o texto
                int prefixLength = match.Length; // Calcula o comprimento do prefixo
                for (int i = 1; i <= prefixLength; i++)
                {
                    p.Range.Characters[i].Bold = 1;
                }
            }
        }

        private bool EstaDentroDeTabela(Range range)
        {
            // 1º tentativa: Tables.Count
            try
            {
                if (range.Tables.Count > 0)
                    return true;
            }
            catch (COMException) { }

            // 2º tentativa: Cells.Count
            try
            {
                if (range.Cells.Count > 0)
                    return true;
            }
            catch (COMException) { }

            // 3º tentativa: Information(wdWithInTable)
            try
            {
                if ((bool)range.get_Information(WdInformation.wdWithInTable))
                    return true;
            }
            catch (COMException) { }

            return false;
        }

        //public async void Atualiza_Destaque_Botoes(Selection Selection, CancellationToken CancellationToken = default)
        //{
        //    await Task.Yield();

        //    Remove_Destaque_Botoes(CancellationToken);

        //    if (Globals.ThisAddIn.Application.Selection.Tables.Count == 0) // Inseri pq selecionar paragrafos com tabela causa problemas de seleção.
        //    {
        //        List<Paragraph> paragrafosSelecionados = Selection.Paragraphs.Cast<Paragraph>().ToList();

        //        foreach (Paragraph p in paragrafosSelecionados)
        //        {

        //            if (CancellationToken.IsCancellationRequested) return;

        //            Style estilo = null;
        //            if (p.Range.StoryType == WdStoryType.wdMainTextStory)
        //            {
        //                try { estilo = p.Range.get_Style(); } catch (System.Runtime.InteropServices.COMException) { }

        //                if (estilo != null && Dicionario_Estilo_e_Botao.ContainsKey(estilo.NameLocal))
        //                {
        //                    System.Windows.Forms.Button botao = Dicionario_Estilo_e_Botao[estilo.NameLocal];
        //                    Destaca(botao);
        //                }
        //            }
        //            if (p.Range.StoryType == WdStoryType.wdFootnotesStory)
        //            {
        //                Range Selecao_inicial = Selection.Range; //Salva a seleção inicial (Inseri pq estilo = p.Range.ParagraphFormat.get_Style(); estava modificando implicitamente a seleção)
        //                try { estilo = p.Range.ParagraphFormat.get_Style(); } catch (System.Runtime.InteropServices.COMException) { }
        //                Selecao_inicial.Select(); // Restaura a seleção inicial
        //                if (estilo != null && Dicionario_Estilo_e_Botao.ContainsKey(estilo.NameLocal))
        //                {
        //                    System.Windows.Forms.Button botao = Dicionario_Estilo_e_Botao[estilo.NameLocal];
        //                    Destaca(botao);
        //                }
        //            }
        //        }
        //    }
        //}
        private bool flag_reentrancia = false;
        public void Atualiza_Destaque_Botoes(Selection Selection, CancellationToken CancellationToken = default)
        {
            if (flag_reentrancia) return;
            try
            {
                flag_reentrancia = true;
                Remove_Destaque_Botoes(CancellationToken);

                if (Globals.ThisAddIn.Application.Selection.Tables.Count == 0) // Inseri pq selecionar paragrafos com tabela causa problemas de seleção.
                {
                    List<Paragraph> paragrafosSelecionados = Selection.Paragraphs.Cast<Paragraph>().ToList();

                    foreach (Paragraph p in paragrafosSelecionados)
                    {

                        if (CancellationToken.IsCancellationRequested) return;

                        Style estilo = null;
                        if (p.Range.StoryType == WdStoryType.wdMainTextStory)
                        {
                            try { estilo = p.Range.get_Style(); } catch (System.Runtime.InteropServices.COMException) { }

                            if (estilo != null && Dicionario_Estilo_e_Botao.ContainsKey(estilo.NameLocal))
                            {
                                System.Windows.Forms.Button botao = Dicionario_Estilo_e_Botao[estilo.NameLocal];
                                Destaca(botao);
                            }
                        }
                        if (p.Range.StoryType == WdStoryType.wdFootnotesStory)
                        {
                            Range Selecao_inicial = Selection.Range; //Salva a seleção inicial (Inseri pq estilo = p.Range.ParagraphFormat.get_Style(); estava modificando implicitamente a seleção)
                            try { estilo = p.Range.ParagraphFormat.get_Style(); } catch (System.Runtime.InteropServices.COMException) { }
                            Selecao_inicial.Select(); // Restaura a seleção inicial
                            if (estilo != null && Dicionario_Estilo_e_Botao.ContainsKey(estilo.NameLocal))
                            {
                                System.Windows.Forms.Button botao = Dicionario_Estilo_e_Botao[estilo.NameLocal];
                                Destaca(botao);
                            }
                        }
                    }
                }
            }
            finally
            {
                flag_reentrancia = false;
            }
        }

        private void Destaca(Button b)
        {
            b.BackColor = SystemColors.Highlight;
            b.ForeColor = SystemColors.HighlightText; 
        }

        private void Remove_Destaque_Botoes(CancellationToken CancellationToken = default)
        {
            foreach (var botao in this.Controls.OfType<Button>())
            {
                if (CancellationToken.IsCancellationRequested) return;
                botao.BackColor = SystemColors.Control;
                botao.ForeColor = SystemColors.ControlText;
            }
        }

    }
}

