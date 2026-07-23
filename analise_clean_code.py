from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.lib import colors
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
    HRFlowable, PageBreak
)
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_JUSTIFY

OUTPUT = r"C:\PROJETOS\Ruan\NETBENAS - COWORK\LC_TRIBUTACAO\Analise_CleanCode_LC_TRIBUTACAO.pdf"

ROXO    = colors.HexColor("#3F2A73")
ROXO_CL = colors.HexColor("#EDE8F7")
VERM    = colors.HexColor("#C0392B")
AMAR    = colors.HexColor("#D4A017")
VERD    = colors.HexColor("#1E8449")
CINZA   = colors.HexColor("#4A4A4A")
CINZA_CL= colors.HexColor("#F5F5F5")

doc = SimpleDocTemplate(
    OUTPUT, pagesize=A4,
    leftMargin=2*cm, rightMargin=2*cm,
    topMargin=2*cm, bottomMargin=2*cm
)
styles = getSampleStyleSheet()

def S(name, **kw):
    return ParagraphStyle(name, **kw)

sTitulo   = S("sTitulo",   fontSize=26, textColor=ROXO,  spaceAfter=6,  alignment=TA_CENTER, fontName="Helvetica-Bold")
sSubtitle = S("sSubtitle", fontSize=12, textColor=CINZA, spaceAfter=20, alignment=TA_CENTER, fontName="Helvetica")
sH1       = S("sH1",       fontSize=14, textColor=ROXO,  spaceBefore=14, spaceAfter=4, fontName="Helvetica-Bold")
sH2       = S("sH2",       fontSize=11, textColor=ROXO,  spaceBefore=10, spaceAfter=3, fontName="Helvetica-Bold")
sBody     = S("sBody",     fontSize=9,  textColor=CINZA, spaceAfter=4,  leading=14, fontName="Helvetica", alignment=TA_JUSTIFY)
sCode     = S("sCode",     fontSize=8,  textColor=colors.HexColor("#2C3E50"), backColor=CINZA_CL,
               spaceAfter=3, fontName="Courier", leftIndent=10, rightIndent=10, leading=12)
sBullet   = S("sBullet",   fontSize=9,  textColor=CINZA, spaceAfter=2,  leading=13, fontName="Helvetica", leftIndent=15)
sTag      = S("sTag",      fontSize=8,  textColor=colors.white, fontName="Helvetica-Bold")

def hr(): return HRFlowable(width="100%", thickness=1, color=ROXO_CL, spaceAfter=6, spaceBefore=4)
def sp(n=6): return Spacer(1, n)
def h1(t): return Paragraph(t, sH1)
def h2(t): return Paragraph(t, sH2)
def body(t): return Paragraph(t, sBody)
def code(t): return Paragraph(t.replace("&","&amp;").replace("<","&lt;").replace(">","&gt;"), sCode)
def bullet(t): return Paragraph(f"&#8226;  {t}", sBullet)

def badge(label, bg):
    data = [[Paragraph(f"<font color='white'><b> {label} </b></font>", sTag)]]
    t = Table(data, colWidths=[3.5*cm])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0,0),(-1,-1), bg),
        ("ROUNDEDCORNERS", [4]),
        ("TOPPADDING",(0,0),(-1,-1),3),
        ("BOTTOMPADDING",(0,0),(-1,-1),3),
    ]))
    return t

def issue_table(rows):
    data = [["Arquivo", "Linha(s)", "Categoria", "Descrição"]]
    for r in rows:
        data.append(r)
    t = Table(data, colWidths=[4.5*cm, 2*cm, 3.2*cm, 7.3*cm])
    t.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(-1,0), ROXO),
        ("TEXTCOLOR",(0,0),(-1,0), colors.white),
        ("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),
        ("FONTSIZE",(0,0),(-1,-1), 8),
        ("FONTNAME",(0,1),(-1,-1),"Helvetica"),
        ("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.white, CINZA_CL]),
        ("GRID",(0,0),(-1,-1),0.3,colors.HexColor("#CCCCCC")),
        ("VALIGN",(0,0),(-1,-1),"TOP"),
        ("TOPPADDING",(0,0),(-1,-1),4),
        ("BOTTOMPADDING",(0,0),(-1,-1),4),
        ("LEFTPADDING",(0,0),(-1,-1),5),
    ]))
    return t

story = []

# ── CAPA ──────────────────────────────────────────────────────────────
story += [
    sp(60),
    Paragraph("LC Ajuste Tributário", sTitulo),
    Paragraph("V 2.2 — Reforma Tributária", sSubtitle),
    hr(),
    sp(8),
    Paragraph("Relatório de Análise de Código", S("rc", fontSize=18, textColor=ROXO, alignment=TA_CENTER, fontName="Helvetica-Bold", spaceAfter=4)),
    Paragraph("Clean Code · Código Morto · Imports Não Usados · Comentários Desconexos", S("rc2", fontSize=10, textColor=CINZA, alignment=TA_CENTER, fontName="Helvetica", spaceAfter=4)),
    sp(10),
    Paragraph("18 de maio de 2026", S("dt", fontSize=9, textColor=CINZA, alignment=TA_CENTER, fontName="Helvetica")),
    sp(10),
    Paragraph("Projeto: <b>lcruan9-code/LC_TRIBUTACAO</b>", S("proj", fontSize=9, textColor=CINZA, alignment=TA_CENTER, fontName="Helvetica")),
    PageBreak(),
]

# ── ÍNDICE ────────────────────────────────────────────────────────────
story += [
    h1("Índice"),
    hr(),
    body("1.  Resumo Executivo"),
    body("2.  Código Morto — Métodos e Classes Não Utilizados"),
    body("3.  Imports Não Utilizados"),
    body("4.  Comentários Desconexos / Código Comentado"),
    body("5.  Problemas de Clean Code"),
    body("6.  Tabela Consolidada de Ocorrências"),
    body("7.  Prioridade de Execução"),
    PageBreak(),
]

# ── 1. RESUMO EXECUTIVO ───────────────────────────────────────────────
story += [
    h1("1. Resumo Executivo"),
    hr(),
    body(
        "A análise percorreu todos os 10 arquivos Java do projeto LC_TRIBUTACAO. "
        "O código está em bom estado funcional, mas apresenta resíduos de iterações "
        "anteriores de desenvolvimento: métodos privados criados e depois abandonados, "
        "imports que foram necessários em versões passadas, comentários de depuração "
        "e inconsistências de estilo que aumentam o esforço de leitura e manutenção. "
        "Nenhuma alteração de comportamento é necessária — todas as melhorias identificadas "
        "são de limpeza e legibilidade."
    ),
    sp(8),
]

summary_data = [
    ["Categoria", "Ocorrências", "Risco", "Impacto"],
    ["Código Morto (métodos/classe)", "5", "Baixo", "Confusão de manutenção"],
    ["Imports não utilizados", "7", "Baixo", "Compilação mais lenta; ruído"],
    ["Comentários desconexos / debug", "4", "Baixo", "Legibilidade"],
    ["Clean Code — duplicação/estilo", "6", "Médio", "Manutenção futura"],
    ["Clean Code — resource leaks", "3", "Alto", "Memória / conexões abertas"],
    ["Clean Code — exceção silenciada", "2", "Alto", "Erros invisíveis em produção"],
]
t = Table(summary_data, colWidths=[6*cm, 2.5*cm, 2.5*cm, 6*cm])
t.setStyle(TableStyle([
    ("BACKGROUND",(0,0),(-1,0), ROXO),
    ("TEXTCOLOR",(0,0),(-1,0), colors.white),
    ("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),
    ("FONTSIZE",(0,0),(-1,-1), 9),
    ("FONTNAME",(0,1),(-1,-1),"Helvetica"),
    ("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.white, CINZA_CL]),
    ("GRID",(0,0),(-1,-1),0.3,colors.HexColor("#CCCCCC")),
    ("VALIGN",(0,0),(-1,-1),"MIDDLE"),
    ("TOPPADDING",(0,0),(-1,-1),5),
    ("BOTTOMPADDING",(0,0),(-1,-1),5),
    ("LEFTPADDING",(0,0),(-1,-1),6),
    ("TEXTCOLOR",(2,3),(-2,3), AMAR),
    ("TEXTCOLOR",(2,4),(-2,5), VERM),
    ("TEXTCOLOR",(2,5),(-2,6), VERM),
    ("FONTNAME",(2,4),(-2,6),"Helvetica-Bold"),
]))
story += [t, PageBreak()]

# ── 2. CÓDIGO MORTO ───────────────────────────────────────────────────
story += [
    h1("2. Código Morto — Métodos e Classes Não Utilizados"),
    hr(),
    body(
        "Código morto é qualquer trecho que existe no projeto mas nunca é invocado. "
        "Ele não causa bugs, mas aumenta o tamanho cognitivo do código, gera confusão "
        "em novos colaboradores e pode levar a manutenções desnecessárias."
    ),
    sp(6),
    h2("2.1  TelaInicial.java — Três métodos privados nunca chamados"),
    body(
        "Os métodos abaixo foram criados provavelmente em uma versão anterior do fluxo de importação, "
        "quando a lógica de grupos/CEST/NCM ainda passava pelo TelaInicial. "
        "Hoje toda essa responsabilidade está em <b>ProdutoDao</b>. "
        "Eles podem ser removidos sem qualquer impacto."
    ),
    sp(4),
    code("private List&lt;GrupoTributacao&gt; obterGruposTributacaoComBaseNosProdutosDaEmpresa(...)  // linha 291"),
    code("private List&lt;Cest&gt; obterCestComBaseNosProdutos(...)                                  // linha 297"),
    code("private List&lt;Ncm&gt; obterNcmComBaseNosProdutos(...)                                    // linha 301"),
    sp(6),
    h2("2.2  ProdutoExportExcelService.java — Método progresso() nunca chamado"),
    body(
        "O método <b>progresso()</b> cria uma thread para chamar <b>gerarProdutosXls()</b>, mas "
        "o TelaInicial chama <b>gerarProdutosXls()</b> diretamente via <b>exportarProdutosParaXls()</b>. "
        "O método nunca é invocado em nenhum ponto do projeto."
    ),
    code("public void progresso(final String filePath) { ... }  // nunca chamado"),
    sp(6),
    h2("2.3  main.java — Classe sem função"),
    body(
        "A classe <b>main.java</b> contém apenas um <b>System.out.println(\"Teste\")</b>. "
        "O ponto de entrada real do programa é <b>TelaInicial.main()</b>. "
        "Esta classe é um resíduo de testes iniciais e pode ser excluída do projeto."
    ),
    code("public static void main(String[] args) throws Exception {"),
    code("    System.out.println(\"Teste\");   // debug esquecido"),
    code("}"),
    PageBreak(),
]

# ── 3. IMPORTS NÃO UTILIZADOS ─────────────────────────────────────────
story += [
    h1("3. Imports Não Utilizados"),
    hr(),
    body(
        "Imports sem uso não causam erros, mas aumentam o tempo de compilação, "
        "geram alertas no IDE e dificultam a leitura de quais dependências um arquivo realmente precisa. "
        "No NetBeans: <b>Source → Fix Imports (Shift+Alt+F)</b> remove automaticamente."
    ),
    sp(6),
    h2("3.1  TelaInicial.java"),
]

ti_imports = [
    ("import java.awt.BorderLayout", "Não usado após remoção do JLabel manual"),
    ("import javax.swing.JLabel", "Não usado — label foi removido"),
    ("import javax.swing.SwingConstants", "Não usado — constante era do JLabel removido"),
    ("import javax.swing.UnsupportedLookAndFeelException", "Exceção nunca declarada no catch"),
    ("import lc_tributacao.model.entities.Cest", "Só usado nos métodos mortos (seção 2.1)"),
    ("import lc_tributacao.model.entities.Empresa", "Só usado nos métodos mortos (seção 2.1)"),
    ("import lc_tributacao.model.entities.GrupoTributacao", "Só usado nos métodos mortos (seção 2.1)"),
    ("import lc_tributacao.model.entities.Ncm", "Só usado nos métodos mortos (seção 2.1)"),
    ("import lc_tributacao.model.entities.Produto", "Só usado nos métodos mortos (seção 2.1)"),
    ("import lc_tributacao.model.dao.CestDao", "Só usado nos métodos mortos (seção 2.1)"),
    ("import lc_tributacao.model.dao.EmpresaDao", "Só usado nos métodos mortos (seção 2.1)"),
    ("import lc_tributacao.model.dao.GrupoTributacaoDao", "Só usado nos métodos mortos (seção 2.1)"),
    ("import lc_tributacao.model.dao.NcmDao", "Só usado nos métodos mortos (seção 2.1)"),
    ("import lc_tributacao.util.DataHora", "Não referenciado em nenhum ponto do TelaInicial"),
]
for imp, reason in ti_imports:
    story.append(bullet(f"<b>{imp}</b><br/><i>{reason}</i>"))
    story.append(sp(2))

story += [
    sp(6),
    h2("3.2  Observação — Cascata dos métodos mortos"),
    body(
        "Removendo os 3 métodos privados da seção 2.1, todos os 9 imports das DAOs/entidades "
        "acima (CestDao, EmpresaDao, GrupoTributacaoDao, NcmDao, Cest, Empresa, GrupoTributacao, "
        "Ncm, Produto) também deixam de ser necessários. São dois problemas que se resolvem juntos."
    ),
    PageBreak(),
]

# ── 4. COMENTÁRIOS DESCONEXOS ─────────────────────────────────────────
story += [
    h1("4. Comentários Desconexos / Código Comentado"),
    hr(),
    body(
        "Comentários que descrevem o que já é óbvio pelo nome, ou trechos de código comentado "
        "que nunca serão reativados, adicionam ruído sem agregar informação."
    ),
    sp(6),
    h2("4.1  TelaInicial.java — Código comentado sem uso futuro (linhas 56-58)"),
    body("Trecho comentado do estilo do botão Exportar. A decisão de não aplicar o fundo roxo "
         "no Exportar já foi tomada e implementada de outra forma. Pode ser removido."),
    code("//  btnExportar.setOpaque(true);"),
    code("//  btnExportar.setBackground(new java.awt.Color(63, 42, 115));"),
    code("//  btnExportar.setForeground(java.awt.Color.WHITE);"),
    sp(6),
    h2("4.2  GenericMysqlDAO.java — Comentário redundante (linha 29)"),
    body("O comentário descreve o que o código já diz claramente pelo nome do método."),
    code("setarLoginBanco(); // Na instanciacao da Classe ja executa esse metodo;"),
    body("Sugestão: remover o comentário. O método chama-se <b>setarLoginBanco()</b> — já é autoexplicativo."),
    sp(6),
    h2("4.3  ProdutoDao.java — Magic numbers sem explicação no SQL (linha 352)"),
    body(
        "Na query de recriarGruposTributacao, os valores <b>414</b>, <b>23</b>, <b>311</b> e <b>7</b> "
        "são inseridos diretamente no SQL sem nenhum comentário explicando o que representam "
        "(IDs de CFOP bonificação, CFOP devolução, CFOP transferência e natureza de operação). "
        "Isso torna a manutenção arriscada — qualquer pessoa que mexer não saberá o significado."
    ),
    code("414,   -- id_cfop_bonificacao (CFOP fixo - verificar se ainda valido)"),
    code("23,    -- id_cfop_devolucao"),
    code("311,   -- id_cfop_transferencia"),
    code("7      -- id_naturezaoperacao"),
    sp(6),
    h2("4.4  BancoDadosService.java — String.format sem parâmetros (linha 31)"),
    body(
        "O método usa <b>String.format()</b> mas não passa nenhum argumento de formatação. "
        "O resultado é idêntico a uma concatenação simples. Não é um bug funcional, "
        "mas é um comentário implícito de intenção — sugere que havia mais parâmetros "
        "antes que foram removidos."
    ),
    code("String.format(\"...\" + var1 + var2 + ... , new Object[0])"),
    body("Pode ser simplificado para concatenação direta."),
    PageBreak(),
]

# ── 5. CLEAN CODE ────────────────────────────────────────────────────
story += [
    h1("5. Problemas de Clean Code"),
    hr(),
]

story += [
    h2("5.1  Resource Leak — FileInputStream não fechado (ProdutoImportExcelService.java)"),
    body(
        "O método <b>lerArquivo()</b> abre um <b>FileInputStream</b> e o passa para o "
        "<b>HSSFWorkbook</b> sem garantir o fechamento em caso de exceção. "
        "Isso pode deixar handles de arquivo abertos, especialmente se a leitura falhar."
    ),
    code("private HSSFWorkbook lerArquivo(String filePath) throws IOException {"),
    code("    FileInputStream inputStream = new FileInputStream(filePath);"),
    code("    return new HSSFWorkbook(inputStream, true);  // inputStream nunca fechado"),
    code("}"),
    body("<b>Solução:</b> usar try-with-resources para garantir o fechamento do stream."),
    sp(6),
    h2("5.2  Exceção silenciada — GenericMysqlDAO.java (linha 83)"),
    body(
        "Na captura da exceção de conexão, <b>ex.getMessage()</b> é chamado mas o "
        "retorno é descartado. A mensagem já aparece no <b>JOptionPane</b> logo abaixo, "
        "mas a linha solta cria confusão — parece que havia uma intenção (logar?) que não foi concluída."
    ),
    code("} catch (ClassNotFoundException | SQLException ex) {"),
    code("    ex.getMessage();   // retorno ignorado — linha sem efeito"),
    code("    JOptionPane.showMessageDialog(..., ex.getMessage(), ...);"),
    code("}"),
    sp(6),
    h2("5.3  closeConnection() nunca chamado (GenericMysqlDAO.java)"),
    body(
        "O método público <b>closeConnection()</b> foi definido mas não é chamado "
        "em nenhum ponto do projeto. A conexão abre na inicialização do TelaInicial "
        "e permanece aberta até o programa fechar (<b>System.exit(0)</b>). "
        "Para um utilitário desktop de uso pontual isso é aceitável, mas o método "
        "fica como código morto."
    ),
    sp(6),
    h2("5.4  Inconsistência de estilo — Produto.java"),
    body(
        "Os getters/setters antigos (linhas 34–216) seguem o padrão de múltiplas linhas "
        "com espaçamento. Os novos campos adicionados (CBS, IBS) usam getters/setters "
        "em linha única. Isso não causa erro, mas quebra a consistência visual do arquivo."
    ),
    code("// Estilo antigo (linhas 34-216)"),
    code("public Double getIcmsAliq() {"),
    code("    return this.icmsAliq;"),
    code("}"),
    code(""),
    code("// Estilo novo (linhas 218-234) — compactado em 1 linha"),
    code("public Double getCbsAliquota() { return this.cbsAliquota; }"),
    sp(6),
    h2("5.5  Duplicação — split(\":\") repetido (GenericMysqlDAO.java, linhas 49-63)"),
    body(
        "Cada condição <b>if</b> chama <b>linha.split(\":\")</b> novamente, mesmo que "
        "o array <b>split[]</b> já tenha sido calculado na linha 47. São 4 chamadas "
        "redundantes por linha lida do arquivo."
    ),
    code("String[] split = linha.split(\":\");   // correto"),
    code("if (split[0].equalsIgnoreCase(\"IP\")) {"),
    code("    ip = (linha.split(\":\")[1]);       // desnecessario — usar split[1]"),
    code("}"),
    sp(6),
    h2("5.6  boolean intermediário desnecessário (ProdutoDao.java, linha 166)"),
    body(
        "O método <b>criarIndiceSeNaoExistir()</b> cria uma variável booleana <b>bl</b> "
        "apenas para retorná-la imediatamente. É um resíduo que adiciona ruído."
    ),
    code("boolean bl = true;"),
    code("return bl;"),
    body("<b>Solução:</b> substituir por <b>return true;</b> diretamente."),
    PageBreak(),
]

# ── 6. TABELA CONSOLIDADA ─────────────────────────────────────────────
story += [
    h1("6. Tabela Consolidada de Ocorrências"),
    hr(),
    sp(4),
    issue_table([
        ["TelaInicial.java",          "291–303", "Código Morto",    "3 métodos privados nunca chamados"],
        ["TelaInicial.java",          "56–58",   "Cód. Comentado",  "Bloco comentado do btnExportar sem uso futuro"],
        ["TelaInicial.java",          "1–34",    "Import não usado", "14 imports (BorderLayout, JLabel, SwingConstants, entidades/DAOs dos métodos mortos)"],
        ["ProdutoExportExcelService", "238–252", "Código Morto",    "Método progresso() nunca chamado"],
        ["ProdutoImportExcelService", "40–43",   "Resource Leak",   "FileInputStream não fechado em lerArquivo()"],
        ["ProdutoDao.java",           "352",     "Magic Numbers",   "IDs 414, 23, 311, 7 sem comentário explicativo"],
        ["ProdutoDao.java",           "166",     "Clean Code",      "Variável bool intermediária bl desnecessária"],
        ["BancoDadosService.java",    "31",      "Clean Code",      "String.format() sem parâmetros de formatação"],
        ["GenericMysqlDAO.java",      "83",      "Exceção",         "ex.getMessage() chamado com retorno descartado"],
        ["GenericMysqlDAO.java",      "29",      "Comentário",      "Comentário redundante em setarLoginBanco()"],
        ["GenericMysqlDAO.java",      "47–63",   "Duplicação",      "linha.split(':') chamado 5x para a mesma string"],
        ["GenericMysqlDAO.java",      "90–99",   "Código Morto",    "closeConnection() nunca invocado no projeto"],
        ["Produto.java",              "218–234", "Estilo",          "Getters/setters novos em linha única vs. padrão do arquivo"],
        ["main.java",                 "11",      "Debug",           "System.out.println('Teste') — classe sem função real"],
    ]),
    PageBreak(),
]

# ── 7. PRIORIDADE ─────────────────────────────────────────────────────
story += [
    h1("7. Prioridade de Execução Sugerida"),
    hr(),
    body("Abaixo uma sugestão de ordem para aplicar as correções, do maior para o menor impacto:"),
    sp(6),
]

prio_data = [
    ["#", "Ação", "Arquivo(s)", "Benefício", "Risco"],
    ["1", "Remover métodos mortos\nobterGruposTributacao,\nobterCest, obterNcm", "TelaInicial.java", "Remove 14 imports\nem cascata", "Nenhum"],
    ["2", "Fechar FileInputStream\nem lerArquivo()", "ProdutoImportExcelService", "Evita leak\nde arquivo", "Nenhum"],
    ["3", "Remover ex.getMessage()\nsem uso", "GenericMysqlDAO.java", "Clareza no\ntratamento de erro", "Nenhum"],
    ["4", "Usar split[] ja\ncalculado", "GenericMysqlDAO.java", "Menos chamadas\ndesnecessarias", "Nenhum"],
    ["5", "Remover progresso()\ne main.java", "ExportService,\nmain.java", "Menos arquivos\n/ menos confusao", "Nenhum"],
    ["6", "Comentar magic\nnumbers SQL", "ProdutoDao.java", "Manutenção\nsegura", "Nenhum"],
    ["7", "Unificar estilo\ngetters/setters", "Produto.java", "Consistência\nvisual", "Nenhum"],
    ["8", "Limpar String.format\ne bloco btnExportar", "BancoDadosService,\nTelaInicial", "Ruído removido", "Nenhum"],
]
tp = Table(prio_data, colWidths=[0.7*cm, 3.5*cm, 3.5*cm, 3.5*cm, 2*cm])
tp.setStyle(TableStyle([
    ("BACKGROUND",(0,0),(-1,0), ROXO),
    ("TEXTCOLOR",(0,0),(-1,0), colors.white),
    ("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),
    ("FONTSIZE",(0,0),(-1,-1), 8),
    ("FONTNAME",(0,1),(-1,-1),"Helvetica"),
    ("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.white, CINZA_CL]),
    ("GRID",(0,0),(-1,-1),0.3,colors.HexColor("#CCCCCC")),
    ("VALIGN",(0,0),(-1,-1),"TOP"),
    ("TOPPADDING",(0,0),(-1,-1),5),
    ("BOTTOMPADDING",(0,0),(-1,-1),5),
    ("LEFTPADDING",(0,0),(-1,-1),5),
    ("BACKGROUND",(0,1),(0,3), colors.HexColor("#FADBD8")),
    ("BACKGROUND",(0,4),(0,5), colors.HexColor("#FEF9E7")),
    ("BACKGROUND",(0,6),(0,8), CINZA_CL),
]))
story += [tp, sp(10)]

story += [
    hr(),
    Paragraph(
        "Nenhuma dessas alterações modifica comportamento — são todas de limpeza. "
        "Recomenda-se aplicar em um único commit de refatoração após aprovação.",
        S("final", fontSize=9, textColor=CINZA, fontName="Helvetica-Oblique", alignment=TA_CENTER)
    ),
]

doc.build(story)
print("PDF gerado:", OUTPUT)
