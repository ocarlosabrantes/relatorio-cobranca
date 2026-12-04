//Bibliotecas
#Include "Protheus.ch"
#Include "TopConn.ch"
#INCLUDE "FONT.CH"

//Constantes
#Define STR_PULA CHR(13)+CHR(10)
#Define STR_TITULO "Relatorio de Cobranca" 

/*/{Protheus.doc} FWEXPSE1
Relatório de Cobrança (contas a receber / SE1) exportado para Excel com FWMsExcelEx.
Versão adaptada da Sestini para a Sunnyvale:
 - Arquivo gerado no servidor e copiado para a máquina do usuário (ambiente T-Cloud)
@author carlos.abrantes
@since 23/11/2026
@version 2.0
@example
u_FWEXPSE1()
/*/
User Function FWEXPSE1()

LoadParam()

Return

/*/{Protheus.doc} LoadParam
Monta a tela de parâmetros (ParamBox) e chama a geração do relatório.
@type function
@author carlos.abrantes
/*/
Static Function LoadParam()
Local aParamBox  := {}
// Local aPergRet   := {}
// Local bOk        := {|| .T.}
// Local aButtons   := {}
Local lCentered  := .T.
Local nPosx      := NIL
Local nPosy      := NIL
Local cLoad      := "FWEXPSE1"
Local lCanSave   := .T.
Local lUserSave  := .T.
Local dData      := CTOD("  /  /  ")
Local aTipos     := {"1-" + "Em aberto" , "2-" +"Liquidados", "3-" +"Ambos" }
Local aTpessoa   := {"1-" + "Juridica" , "2-" +"Fisica", "3-" +"Ambos" }

Private cAlias   := "SE1"
Private nReg	 := 0
Private nOpc	 := 2

//Ferase(GetTempPath()+'exporta.xml')

// /*mv_par01*/AADD(aParamBox,{1,"Filial De"           ,"     "      ,""  ,""  ,"SM0"   ,""   ,50,.F.})
// /*mv_par02*/AADD(aParamBox,{1,"Filial Até"          ,"     "      ,""  ,""  ,"SM0"   ,""   ,50,.F.})
// /*mv_par09*/AADD(aParamBox,{1,"Liquidação De"       ,dData        ,""  ,""  ,""      ,""   ,50,.F.})
// /*mv_par10*/AADD(aParamBox,{1,"Liquidação Até"      ,dData        ,""  ,""  ,""      ,""   ,50,.F.})
// /*mv_par13*/AADD(aParamBox,{1,"Vendedor De"         ,"      "     ,"@!",""  ,"SA3"   ,".T.",4 ,.F.})
// /*mv_par14*/AADD(aParamBox,{1,"Vendedor Até"        ,"ZZZZZZ"     ,"@!",""  ,"SA3"   ,".T.",4 ,.F.})
// /*mv_par17*/AADD(aParamBox,{1,"Não imprimir cliente","ZZZZZZZZ"   ,"@!",""  ,""      ,".T.",4 ,.F.})
/*mv_par01*/AADD(aParamBox,{1,"Emissão De"          ,dData        ,""  ,""  ,""      ,""   ,50,.T.})
/*mv_par02*/AADD(aParamBox,{1,"Emissão Até"         ,dData        ,""  ,""  ,""      ,""   ,50,.T.})
/*mv_par03*/AADD(aParamBox,{1,"Vcto. Vencto De"     ,dData        ,""  ,""  ,""      ,""   ,50,.T.})
/*mv_par04*/AADD(aParamBox,{1,"Vcto. Vencto Até"    ,dData        ,""  ,""  ,""      ,""   ,50,.T.})
/*mv_par05*/AADD(aParamBox,{1,"Vcto. Real De"       ,dData        ,""  ,""  ,""      ,""   ,50,.T.})
/*mv_par06*/AADD(aParamBox,{1,"Vcto. Real Até"      ,dData        ,""  ,""  ,""      ,""   ,50,.T.})
/*mv_par07*/AADD(aParamBox,{1,"Prefixo De"          ,"   "        ,"@!",""  ,""      ,".T.",4 ,.F.})
/*mv_par08*/AADD(aParamBox,{1,"Prefixo Até"         ,"ZZZ"        ,"@!",""  ,""      ,".T.",4 ,.F.})
/*mv_par09*/AADD(aParamBox,{1,"Cod.do Cliente"      ,"ZZZZZZZZ"   ,"@!",""  ,"SA1"   ,".T.",4 ,.T.})
/*mv_par10*/AADD(aParamBox,{1,"Tipo"                ,"ZZZ"        ,"@!",""  ,"05"    ,".T.",4 ,.T.})
/*mv_par11*/AADD(aParamBox,{2,"Quais titulos"       ,"1-Aberto"	  ,aTipos   ,60,""   ,.T.})
/*mv_par12*/AADD(aParamBox,{2,"Tipo Pessoa"         ,"1-Juridica" ,aTpessoa ,60,""   ,.T.})

If !ParamBox(aParamBox, STR_TITULO, /*aPergRet*/, /*bOk*/, /*aButtons*/, lCentered, nPosx, nPosy, /*oMainDlg*/, cLoad, lCanSave, lUserSave)
	Return(.F.)
EndIf

Processa({|| ExportXLS()}, "Analisando Dados...")

Return(.T.)

/*/{Protheus.doc} ExportXLS
Busca os títulos no SE1 e gera a planilha Excel.
@type function
@author carlos.abrantes
/*/
Static Function ExportXLS()
Local cPasta     := "C:\temp\"
Local cNomeArq   := "cobranca_" + DtoS(Date()) + "_" + StrTran(Time(),":","") + ".xls"
Local cArquivo   := cPasta + cNomeArq
// Local cArquivo  := GetTempPath() + cNomeArq
// Local cArquivo  := GetTempPath()+'exporta.xml'
Local oFWMSEx 	 := FWMsExcelEx():New()
Local oExcel
// Local nI         := 0
Local _cQuery    := ""
Local _cVenc     := ""
Local _nValor    := 0
Local _nVlCruz   := 0
Local _nVlSaldo  := 0
Local _nDias     := 0
Local _nReg      := 0
Local _nTotRegua := 0
Local dData      := Date()

//----------------------------------------------------------------
// Montando consulta de dados
//----------------------------------------------------------------
_cQuery += " SELECT SA3.A3_COD, " + CHR(13)+CHR(10)
_cQuery += " CASE WHEN SA3.A3_NOME IS NULL THEN 'SEM VENDEDOR' ELSE SA3.A3_NOME END AS A3_NOME, " + CHR(13)+CHR(10)
_cQuery += " SA1.A1_VEND, " + CHR(13)+CHR(10)
_cQuery += " SE1.E1_FILIAL, SE1.E1_IDCNAB, SE1.E1_VENCTO, SE1.E1_EMISSAO, SE1.E1_VENCREA, SE1.E1_BAIXA, SE1.E1_DECRESC, SE1.E1_ACRESC, " + CHR(13)+CHR(10)
_cQuery += " SA1.A1_NREDUZ, SA1.A1_DTCAD, SA1.A1_PESSOA, SA1.A1_COD, SA1.A1_LOJA, SA1.A1_CGC, SA1.A1_NOME, SA1.A1_END, " + CHR(13)+CHR(10)
_cQuery += " SA1.A1_BAIRRO, SA1.A1_EST, SA1.A1_CEP, SA1.A1_TEL, SA1.A1_EMAIL, SA1.A1_EMAIL2, SA1.A1_MUN, " + CHR(13)+CHR(10)
_cQuery += " SE1.E1_PREFIXO, SE1.E1_NUM, SE1.E1_PARCELA, SE1.E1_PORTADO, SE1.E1_TIPO, SE1.E1_HIST, " + CHR(13)+CHR(10)
_cQuery += " SE1.E1_SITUACA, SE1.E1_NUMBCO, SE1.E1_VALOR, SE1.E1_VLCRUZ, SE1.E1_DESCONT, SE1.E1_JUROS, SE1.E1_SALDO, " + CHR(13)+CHR(10)
_cQuery += " SE1.E1_CLIENTE, SE1.E1_LOJA, SE1.E1_NOMCLI, SE1.E1_PEDIDO, SE4.E4_DESCRI " + CHR(13)+CHR(10)
_cQuery += " FROM " + RetSqlName("SE1") + " SE1 WITH (NOLOCK) " + CHR(13)+CHR(10)
_cQuery += " INNER JOIN " + RetSqlName("SA1") + " SA1 WITH (NOLOCK) ON (SA1.D_E_L_E_T_ = ' ' AND SA1.A1_COD = SE1.E1_CLIENTE AND SA1.A1_LOJA = SE1.E1_LOJA) " + CHR(13)+CHR(10)
_cQuery += " LEFT OUTER JOIN " + RetSqlName("SA3") + " SA3 WITH (NOLOCK) ON (SA3.D_E_L_E_T_ = ' ' AND SA3.A3_COD = SE1.E1_VEND1) " + CHR(13)+CHR(10)
_cQuery += " LEFT JOIN " + RetSqlName("SC5") + " SC5 WITH (NOLOCK) ON (SC5.D_E_L_E_T_ = ' ' AND SC5.C5_NUM = SE1.E1_PEDIDO AND SC5.C5_FILIAL = SE1.E1_FILIAL) " + CHR(13)+CHR(10)
_cQuery += " LEFT JOIN " + RetSqlName("SE4") + " SE4 WITH (NOLOCK) ON (SE4.D_E_L_E_T_ = ' ' AND SE4.E4_CODIGO = SC5.C5_CONDPAG) " + CHR(13)+CHR(10)
_cQuery += " WHERE SE1.D_E_L_E_T_ = ' ' " + CHR(13)+CHR(10)
//_cQuery += " AND SE1.E1_FILIAL  BETWEEN '" + mv_par01 + "' AND '" + mv_par02 + "' " + CHR(13)+CHR(10)
_cQuery += " AND SE1.E1_EMISSAO BETWEEN '" + Dtos(mv_par01) + "' AND '" + Dtos(mv_par02) + "' " + CHR(13)+CHR(10)
_cQuery += " AND SE1.E1_VENCTO  BETWEEN '" + Dtos(mv_par03) + "' AND '" + Dtos(mv_par04) + "' " + CHR(13)+CHR(10)
_cQuery += " AND SE1.E1_VENCREA BETWEEN '" + Dtos(mv_par05) + "' AND '" + Dtos(mv_par06) + "' " + CHR(13)+CHR(10)
// _cQuery += " AND SE1.E1_PREFIXO BETWEEN '" + mv_par11 + "' AND '" + mv_par12 + "' " + CHR(13)+CHR(10)
// _cQuery += " AND SE1.E1_VEND1   BETWEEN '" + mv_par13 + "' AND '" + mv_par14 + "' " + CHR(13)+CHR(10)

//Cliente específico (ZZZZZZZZ = todos)
If !Empty(mv_par09) .And. !(AllTrim(mv_par09) == "ZZZZZZZZ")
	_cQuery += " AND SE1.E1_CLIENTE = '" + AllTrim(mv_par09) + "' " + CHR(13)+CHR(10)
EndIf

//Tipo do título (ZZZ = todos)
If AllTrim(mv_par10) == "ZZZ"
	_cQuery += " AND SE1.E1_TIPO BETWEEN '   ' AND 'ZZZ' " + CHR(13)+CHR(10)
Else
	_cQuery += " AND SE1.E1_TIPO = '" + mv_par10 + "' " + CHR(13)+CHR(10)
EndIf

//Quais títulos
If AllTrim(mv_par11) == "1-Em aberto" // Em aberto
	_cQuery += " AND SE1.E1_SALDO > 0 " + CHR(13)+CHR(10)
ElseIf mv_par11 == "2-Liquidados"
	_cQuery += " AND SE1.E1_SALDO <= 0 " + CHR(13)+CHR(10)
	// _cQuery += " AND E1_BAIXA   BETWEEN '"+Dtos(mv_par09)+"' AND '"+Dtos(mv_par10)+"' "+CHR(13)+CHR(10)
EndIf

//Tipo de pessoa
If mv_par12 == "1-Juridica"
	_cQuery += " AND A1_PESSOA = 'J' "
ElseIf mv_par12 == "2-Fisica"
	_cQuery += " AND A1_PESSOA = 'F' "
EndIf

//Não imprimir cliente (texto contido no nome)   
// If !Empty(mv_par17)
// 	_cQuery += " AND SE1.E1_NOMCLI NOT LIKE '%" + AllTrim(mv_par17) + "%' " + CHR(13)+CHR(10)
// 	_cQuery += " AND SA1.A1_NOME   NOT LIKE '%" + AllTrim(mv_par17) + "%' " + CHR(13)+CHR(10)
// EndIf

_cQuery += " ORDER BY SE1.E1_FILIAL, SE1.E1_NOMCLI "

TCSQLExec(_cQuery)

If Select("EXP") > 0
	EXP->(dbCloseArea())
EndIf

dbUseArea(.T.,"TOPCONN",TcGenQry(,,_cQuery),"EXP",.T.,.T.)

If EXP->(Eof())
	MsgInfo("Não existem dados conforme os parametros informados","Info")
	EXP->(dbCloseArea())
	Return
EndIf

//Conta quantos registros existem, e seta no tamanho da régua
Count To _nTotRegua

//----------------------------------------------------------------
// Planilha: aba, tabela e colunas
//----------------------------------------------------------------

//Criando a Aba Principal
oFWMSEx:AddworkSheet(STR_TITULO)
//Criando a Tabela
oFWMSEx:AddTable(STR_TITULO,STR_TITULO)

// oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Cond. Pgto"  	     ,1,1)
// oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Num.Tit.Bco"        ,1,1)
// oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Filial"             ,1,1)
// oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Cod.Vendedor Tit."  ,1,1)
// oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Nome Vendedor Tit." ,1,1)
// oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Cod.Vendedor Cad."  ,1,1)
// oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Nome Vendedor Cad." ,1,1)
// oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Ap"                 ,1,1)
// oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Liquidacao"         ,1,1)
// oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Dt.Cadastro"        ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Vencimento"         ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Venc.Real"          ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Emissao"            ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Parcial"            ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Dt.Ult.Pagto"       ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Nome_Abrev"         ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Codigo Cli."        ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Loja"               ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Pessoa"             ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "CNPJ"               ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Razao Social"       ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Logradouro"         ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Bairro"             ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Municipio"          ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Historico"          ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Dias Vencidos"      ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Estado"             ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Numero Pedido"      ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "CEP"                ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Telefone"           ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Email"              ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Email. Secund."     ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Prefixo"            ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Numero"             ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Parcela"            ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Portador"           ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Tipo"               ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Situacao"           ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Valor Original"     ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Valor Real"         ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Desconto"           ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Juros"              ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Acrescimo"          ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Decrescimo"         ,1,1)
oFWMSEx:AddColumn(STR_TITULO, STR_TITULO, "Saldo"              ,1,1)

//----------------------------------------------------------------
// Linhas
//----------------------------------------------------------------
dbSelectArea("EXP")
dbGotop()

ProcRegua(_nTotRegua)

While !EXP->(Eof())

	_nReg++

	IncProc("Gerando planilha " + cValToChar(_nReg) + " de " + cValToChar(_nTotRegua) + " ...")

	//Alterando atributos da linha e adicionando
	oFWMSEx:SetCelBold(.T.)
	oFWMSEx:SetCelFont('Arial')
	oFWMSEx:SetCelItalic(.T.)
	oFWMSEx:SetCelUnderLine(.T.)
	oFWMSEx:SetCelSizeFont(10)
	_nValor   := 0
	_nVlCruz  := 0
	_nVlSaldo := 0
	_nDias    := 0

	//Títulos de crédito/abatimento entram negativos
	If Rtrim(EXP->E1_TIPO) $ "NCC/RA/AB-"
		_nValor   := EXP->E1_VALOR*-1
		_nVlCruz  := EXP->E1_VLCRUZ*-1
		_nVlSaldo := EXP->E1_SALDO*-1
	Else
		_nValor   := EXP->E1_VALOR
		_nVlCruz  := EXP->E1_VLCRUZ
		_nVlSaldo := EXP->E1_SALDO
	EndIf

	If EXP->E1_DECRESC > 0
		_nVlSaldo := _nVlSaldo - EXP->E1_DECRESC
	ElseIf EXP->E1_ACRESC > 0
		_nVlSaldo := _nVlSaldo + EXP->E1_ACRESC
	EndIf

	If StoD(EXP->E1_VENCREA) >= dData
		_cVenc := "A Vencer"
	Else
		_nDias := (dData - StoD(EXP->E1_VENCREA))
	EndIf

	oFWMSEx:AddRow(STR_TITULO,STR_TITULO, { STOD(EXP->E1_VENCTO),;
		STOD(EXP->E1_VENCREA),;
		STOD(EXP->E1_EMISSAO),;
		IIF(!Empty(EXP->E1_BAIXA) .And. EXP->E1_SALDO > 0,"Sim",""),;
		IIF(!Empty(EXP->E1_BAIXA) .And. EXP->E1_SALDO > 0,DTOC(STOD(EXP->E1_BAIXA)),"  /  /  "),;
		EXP->A1_NREDUZ,;
		EXP->A1_COD,;
		EXP->A1_LOJA,;
		EXP->A1_PESSOA,;
		EXP->A1_CGC,;
		EXP->A1_NOME,;
		EXP->A1_END,;
		EXP->A1_BAIRRO,;
		EXP->A1_MUN,;
		EXP->E1_HIST,;
		IIF(_nDias>0,_nDias,_cVenc),;
		EXP->A1_EST,;
		EXP->E1_PEDIDO,;
		EXP->A1_CEP,;
		EXP->A1_TEL,;
		EXP->A1_EMAIL,;
		EXP->A1_EMAIL2,;
		EXP->E1_PREFIXO,;
		EXP->E1_NUM,;
		EXP->E1_PARCELA,;
		EXP->E1_PORTADO,;
		EXP->E1_TIPO,;
		EXP->E1_SITUACA+"-"+GetAdvFval("FRV","FRV_DESCRI",xFilial("FRV")+EXP->E1_SITUACA,1),;
		_nValor,;
		_nVlCruz,;
		EXP->E1_DESCONT,;
		EXP->E1_JUROS,;
		EXP->E1_ACRESC,;
		EXP->E1_DECRESC,;
		_nVlSaldo})

	EXP->(dbSkip())

EndDo

EXP->(dbCloseArea())

		// EXP->E1_FILIAL,;
		// EXP->A3_COD,;
		// EXP->A3_NOME,;
		// EXP->A1_VEND,;
		// IIF(!Empty(EXP->A1_VEND),POSICIONE("SA3",1,xFilial("SA3")+EXP->A1_VEND,"A3_NOME"),"SEM VENDEDOR"),;
		// EXP->E1_IDCNAB,;
		// IIF(!Empty(EXP->E1_BAIXA) .And. EXP->E1_SALDO > 0,"  /  /  ",DTOC(STOD(EXP->E1_BAIXA))),;
		// STOD(EXP->A1_DTCAD),;
		// EXP->E1_NUMBCO,;
		// EXP->E4_DESCRI,;

//Cria a pasta se não existir
If !ExistDir(cPasta)
	If MakeDir(cPasta) <> 0
		MsgStop("Não foi possível criar a pasta " + cPasta, "Erro")
		Return
	EndIf
EndIf

//Criando o XML
oFWMSEx:Activate()
oFWMSEx:GetXMLFile(cArquivo)

//Abrindo o excel e abrindo o arquivo xml
oExcel := MsExcel():New()             	//Abre uma nova conexão com Excel
oExcel:WorkBooks:Open(cArquivo)     	//Abre uma planilha
oExcel:SetVisible(.T.)                  //Visualiza a planilha
oExcel:Destroy()                        //Encerra o processo do gerenciador de tarefas

MsgInfo("Termino","Info")

Return
