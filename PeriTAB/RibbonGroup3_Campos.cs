using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Microsoft.Office.Core;
using Microsoft.Office.Interop.Word;
using Microsoft.Office.Tools.Ribbon;
using Task = System.Threading.Tasks.Task;


namespace PeriTAB
{
    public partial class Ribbon
    {
        private async void Button_inserir_sumario_Click(object sender, RibbonControlEventArgs e)
        {
            await Executar_Ribbon(sender, e, progress =>
            {
                Application Application = Globals.ThisAddIn.Application;
                string FullName = Globals.ThisAddIn.Application.ActiveDocument.FullName;
                Application.OrganizerCopy(Variables.Caminho_template, FullName, "Sumário 1", WdOrganizerObject.wdOrganizerObjectStyles);
                Application.OrganizerCopy(Variables.Caminho_template, FullName, "Sumário 2", WdOrganizerObject.wdOrganizerObjectStyles);
                Application.OrganizerCopy(Variables.Caminho_template, FullName, "Sumário 3", WdOrganizerObject.wdOrganizerObjectStyles);
                Application.OrganizerCopy(Variables.Caminho_template, FullName, "Sumário 4", WdOrganizerObject.wdOrganizerObjectStyles);
                Application.OrganizerCopy(Variables.Caminho_template, FullName, "Sumário 5", WdOrganizerObject.wdOrganizerObjectStyles);
                Globals.ThisAddIn.Application.Selection.Fields.Add(Globals.ThisAddIn.Application.Selection.Range, WdFieldType.wdFieldTOC, slash + "h " + slash + "z " + slash + "t " + quote + "05 - Seção_1 (PeriTAB);1;06 - Seção_2 (PeriTAB);2;07 - Seção_3 (PeriTAB);3;08 - Seção_4 (PeriTAB);4;09 - Seção_5 (PeriTAB);5" + quote, false);
                return Task.CompletedTask;
            });
        }

        private async void Button_inserir_pagina_Click(object sender, RibbonControlEventArgs e)
        {
            await Executar_Ribbon(sender, e, progress =>
            {
                Globals.ThisAddIn.Application.Selection.Fields.Add(Globals.ThisAddIn.Application.Selection.Range, WdFieldType.wdFieldEmpty, "PAGE", false);
                return Task.CompletedTask;
            });
        }

        private async void Button_inserir_pagina_extenso_Click(object sender, RibbonControlEventArgs e)
        {
            await Executar_Ribbon(sender, e, progress =>
            {
                Inserir_autotexto(Globals.ThisAddIn.Application.Selection.Range, "pagina_atual_por_extenso_PeriTAB");
                return Task.CompletedTask;
            });
        }

        private async void Button_inserir_paginas_Click(object sender, RibbonControlEventArgs e)
        {
            await Executar_Ribbon(sender, e, progress =>
            {
                Globals.ThisAddIn.Application.Selection.Fields.Add(Globals.ThisAddIn.Application.Selection.Range, WdFieldType.wdFieldEmpty, "NUMPAGES", false);
                return Task.CompletedTask;
            });
        }

        private async void Button_inserir_paginas_extenso_Click(object sender, RibbonControlEventArgs e)
        {
            await Executar_Ribbon(sender, e, progress =>
            {
                Inserir_autotexto(Globals.ThisAddIn.Application.Selection.Range, "paginas_por_extenso_PeriTAB");
                return Task.CompletedTask;
            });
        }

        private async void Button_inserir_ano_Click(object sender, RibbonControlEventArgs e)
        {
            await Executar_Ribbon(sender, e, progress =>
            {
                Globals.ThisAddIn.Application.Selection.Fields.Add(Globals.ThisAddIn.Application.Selection.Range, WdFieldType.wdFieldEmpty, "DATE " + slash + "@ " + quote + "yyyy" + quote, false);
                return Task.CompletedTask;
            });
        }

        private async void Button_inserir_numero_do_laudo_Click(object sender, RibbonControlEventArgs e)
        {
            await Executar_Ribbon(sender, e, progress =>
            {
                return Task.CompletedTask;
            });
        }
        private async void Button_inserir_ano_do_laudo_Click(object sender, RibbonControlEventArgs e)
        {
            await Executar_Ribbon(sender, e, progress =>
            {
                return Task.CompletedTask;
            });
        }
        private async void Button_inserir_unidade_do_laudo_Click(object sender, RibbonControlEventArgs e)
        {
            await Executar_Ribbon(sender, e, progress =>
            {
                return Task.CompletedTask;
            });
        }
        private async void Button_inserir_numero_completo_do_laudo_Click(object sender, RibbonControlEventArgs e)
        {
            await Executar_Ribbon(sender, e, progress =>
            {
                return Task.CompletedTask;
            });
        }
        private async void button_aninha_legenda_Click(object sender, RibbonControlEventArgs e)
        {
            await Executar_Ribbon(sender, e, progress =>
            {
                Range rangeSelecionado = Globals.ThisAddIn.Application.Selection.Range.Duplicate;

                Regex padraoCampoRef = new Regex(
                    @"^\s*REF\s+(_Ref\d{9})\s+\\h\s*$",
                    RegexOptions.CultureInvariant
                );

                Regex padraoCampoRefModificado = new Regex(
                    @"^\s*REF\s+(_Ref\d{9})\s+\\h\s+\\#\s*0\s*$",
                    RegexOptions.CultureInvariant
                );

                string[] iniciosPermitidos =
                {
        "figura",
        "tabela"
    };

                Dictionary<string, string> inicioPorReferencia =
                    new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

                foreach (Microsoft.Office.Interop.Word.Field campo in rangeSelecionado.Fields)
                {
                    string codigoOriginal = campo.Code.Text;
                    Match correspondencia = padraoCampoRef.Match(codigoOriginal);

                    if (!correspondencia.Success)
                    {
                        continue;
                    }

                    string resultadoAtual = campo.Result.Text;
                    string inicioEncontrado = null;

                    foreach (string inicio in iniciosPermitidos)
                    {
                        if (resultadoAtual.StartsWith(
                            inicio,
                            StringComparison.OrdinalIgnoreCase
                        ))
                        {
                            inicioEncontrado = resultadoAtual.Substring(0, inicio.Length);
                            break;
                        }
                    }

                    if (inicioEncontrado == null)
                    {
                        continue;
                    }

                    string referencia = correspondencia.Groups[1].Value;
                    string codigoModificado = codigoOriginal.TrimEnd() + @" \# 0 ";

                    try
                    {
                        campo.Code.Text = codigoModificado;
                        campo.Update();

                        inicioPorReferencia[referencia] = inicioEncontrado;
                    }
                    catch
                    {
                        campo.Code.Text = codigoOriginal;
                        campo.Update();
                    }
                }

                rangeSelecionado = Globals.ThisAddIn.Application.Selection.Range.Duplicate;

                List<Microsoft.Office.Interop.Word.Field> camposAlterados =
                    new List<Microsoft.Office.Interop.Word.Field>();

                List<string> referenciasAlteradas = new List<string>();
                List<string> iniciosAlterados = new List<string>();
                List<long> numerosAlterados = new List<long>();

                foreach (Microsoft.Office.Interop.Word.Field campo in rangeSelecionado.Fields)
                {
                    Match correspondencia =
                        padraoCampoRefModificado.Match(campo.Code.Text);

                    if (!correspondencia.Success)
                    {
                        continue;
                    }

                    string referencia = correspondencia.Groups[1].Value;

                    if (!inicioPorReferencia.ContainsKey(referencia))
                    {
                        continue;
                    }

                    camposAlterados.Add(campo);
                    referenciasAlteradas.Add(referencia);
                    iniciosAlterados.Add(inicioPorReferencia[referencia]);
                    numerosAlterados.Add(long.Parse(campo.Result.Text));
                }

                List<(
                    int inicio,
                    int fim,
                    string inicioExato,
                    string referenciaMenor,
                    string referenciaMaior,
                    long numeroMenor,
                    long numeroMaior
                )> pares = new List<(
                    int inicio,
                    int fim,
                    string inicioExato,
                    string referenciaMenor,
                    string referenciaMaior,
                    long numeroMenor,
                    long numeroMaior
                )>();

                int indice = 0;

                while (indice < camposAlterados.Count - 1)
                {
                    Microsoft.Office.Interop.Word.Field primeiroCampo =
                        camposAlterados[indice];

                    Microsoft.Office.Interop.Word.Field segundoCampo =
                        camposAlterados[indice + 1];

                    bool mesmoInicio = string.Equals(
                        iniciosAlterados[indice],
                        iniciosAlterados[indice + 1],
                        StringComparison.OrdinalIgnoreCase
                    );

                    int inicioCompletoPrimeiro = primeiroCampo.Code.Start - 1;
                    int fimCompletoPrimeiro = primeiroCampo.Result.End + 1;
                    int inicioCompletoSegundo = segundoCampo.Code.Start - 1;
                    int fimCompletoSegundo = segundoCampo.Result.End + 1;

                    bool imediatamenteColados =
                        fimCompletoPrimeiro == inicioCompletoSegundo;

                    Range rangeDosCampos = rangeSelecionado.Document.Range(
                        inicioCompletoPrimeiro,
                        fimCompletoSegundo
                    );

                    bool mesmoParagrafo = rangeDosCampos.Paragraphs.Count == 1;

                    if (mesmoInicio && imediatamenteColados && mesmoParagrafo)
                    {
                        long primeiroNumero = numerosAlterados[indice];
                        long segundoNumero = numerosAlterados[indice + 1];

                        string referenciaMenor;
                        string referenciaMaior;
                        long numeroMenor;
                        long numeroMaior;

                        if (primeiroNumero <= segundoNumero)
                        {
                            referenciaMenor = referenciasAlteradas[indice];
                            referenciaMaior = referenciasAlteradas[indice + 1];
                            numeroMenor = primeiroNumero;
                            numeroMaior = segundoNumero;
                        }
                        else
                        {
                            referenciaMenor = referenciasAlteradas[indice + 1];
                            referenciaMaior = referenciasAlteradas[indice];
                            numeroMenor = segundoNumero;
                            numeroMaior = primeiroNumero;
                        }

                        pares.Add((
                            inicioCompletoPrimeiro,
                            fimCompletoSegundo,
                            iniciosAlterados[indice],
                            referenciaMenor,
                            referenciaMaior,
                            numeroMenor,
                            numeroMaior
                        ));

                        indice += 2;
                    }
                    else
                    {
                        indice++;
                    }
                }

                for (int i = pares.Count - 1; i >= 0; i--)
                {
                    var par = pares[i];

                    string inicioPlural;

                    if (par.inicioExato == par.inicioExato.ToUpperInvariant())
                    {
                        inicioPlural = par.inicioExato + "S";
                    }
                    else
                    {
                        inicioPlural = par.inicioExato + "s";
                    }

                    string separador =
                        par.numeroMaior - par.numeroMenor == 1
                            ? " e "
                            : " a ";

                    Range rangeDoPar = rangeSelecionado.Document.Range(
                        par.inicio,
                        par.fim
                    );

                    rangeDoPar.Text = string.Empty;
                    rangeDoPar.Collapse(WdCollapseDirection.wdCollapseStart);

                    Microsoft.Office.Interop.Word.Field campoQuote =
                        rangeDoPar.Document.Fields.Add(
                            rangeDoPar,
                            WdFieldType.wdFieldQuote,
                            "\"" +
                            inicioPlural +
                            " MARCADOR_REF_MENOR" +
                            separador +
                            "MARCADOR_REF_MAIOR\"",
                            false
                        );

                    Range marcadorMenor = campoQuote.Code.Duplicate;

                    marcadorMenor.Find.ClearFormatting();
                    marcadorMenor.Find.Text = "MARCADOR_REF_MENOR";

                    if (marcadorMenor.Find.Execute())
                    {
                        marcadorMenor.Document.Fields.Add(
                            marcadorMenor,
                            WdFieldType.wdFieldRef,
                            par.referenciaMenor + @" \h \# 0 ",
                            false
                        );
                    }

                    Range marcadorMaior = campoQuote.Code.Duplicate;

                    marcadorMaior.Find.ClearFormatting();
                    marcadorMaior.Find.Text = "MARCADOR_REF_MAIOR";

                    if (marcadorMaior.Find.Execute())
                    {
                        marcadorMaior.Document.Fields.Add(
                            marcadorMaior,
                            WdFieldType.wdFieldRef,
                            par.referenciaMaior + @" \h \# 0 ",
                            false
                        );
                    }

                    campoQuote.Update();
                }
                return Task.CompletedTask;
            },  desabilitar_ScreenUpdating: true);
        }
        private async void Button_atualiza_campos_Click(object sender, RibbonControlEventArgs e)
        {
            await Executar_Ribbon(sender, e, progress =>
            {
                List<Field> campos = new List<Field>();

                // Coleta os campos em todas as StoryRanges
                foreach (Range storyRange in Globals.ThisAddIn.Application.ActiveDocument.StoryRanges)
                {
                    foreach (Field field in storyRange.Fields)
                    {
                        campos.Add(field);
                    }


                    // Coleta os campos dentro das caixas de texto
                    foreach (Microsoft.Office.Interop.Word.Shape shape in Globals.ThisAddIn.Application.ActiveDocument.Shapes)
                    {
                        if (shape.Type == MsoShapeType.msoTextBox)
                        {
                            foreach (Field field in shape.TextFrame.TextRange.Fields)
                            {
                                campos.Add(field);
                            }
                        }
                    }
                }

                // Atualiza os campos com barra de progresso
                for (int i = 0; i < campos.Count; i++)
                {
                    campos[i].Update();
                    progress?.Report((int)((i * 10.0) / campos.Count));
                }
                return Task.CompletedTask;
            }, barra_de_progresso: true, desabilitar_ScreenUpdating: true, desabilitar_TrackRevisions: true);
        }

        private void CheckBox_destaca_campos_Click(object sender, RibbonControlEventArgs e)
        {
            RibbonCheckBox RibbonCheckBox = (RibbonCheckBox)sender;
            if (RibbonCheckBox.Checked == true) Globals.ThisAddIn.Application.ActiveWindow.View.FieldShading = (WdFieldShading)1;
            if (RibbonCheckBox.Checked == false) Globals.ThisAddIn.Application.ActiveWindow.View.FieldShading = (WdFieldShading)2;
        }

        private void CheckBox_mostra_indicadores_Click(object sender, RibbonControlEventArgs e)
        {
            RibbonCheckBox RibbonCheckBox = (RibbonCheckBox)sender;
            if (RibbonCheckBox.Checked == true) Globals.ThisAddIn.Application.ActiveWindow.View.ShowBookmarks = true;
            if (RibbonCheckBox.Checked == false) Globals.ThisAddIn.Application.ActiveWindow.View.ShowBookmarks = false;
        }

    }
}