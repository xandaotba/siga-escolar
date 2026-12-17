"""Apresentação do histórico sem modificar os registros originais de auditoria."""
import re

MODULOS = {
    'pregoes': 'Certames', 'documentos': 'Documentos e contratos',
    'cadastros': 'Cadastros', 'execucao': 'Execução do pregão',
    'aquisicoes': 'Aquisições', 'usuarios': 'Usuários',
    'importacoes': 'Importações e exportações', 'auditoria': 'Auditoria',
    'core': 'Sistema', 'auth': 'Acesso ao sistema', 'login': 'Acesso ao sistema',
    'logout': 'Acesso ao sistema', 'admin': 'Administração',
}
# A descrição técnica identifica a solicitação, não o resultado da transação.
TECNICA = r'^(GET|POST|PUT|PATCH|DELETE|HEAD|OPTIONS)( em)? /'
# Expressões compatíveis com Python, PostgreSQL e SQLite. Os grupos nomeados
# são usados apenas no Python; na consulta SQL os nomes são removidos.
ROTAS = [
    (r'/login/?', 'Entrada no sistema'),
    (r'/logout/?', 'Saída do sistema'),
    (r'/recuperar-acesso/.*', 'Recuperação de acesso'),
    (r'/redefinir-senha/.*', 'Redefinição de senha'),
    (r'/pregoes/?', 'Cadastro de certame'),
    (r'/pregoes/(?P<pregao_id>[0-9]+)/editar/?', 'Edição do cadastro do certame'),
    (r'/pregoes/(?P<pregao_id>[0-9]+)/ordenador-despesas/?', 'Alteração do ordenador de despesas'),
    (r'/pregoes/(?P<pregao_id>[0-9]+)/relacao-fornecedores/?', 'Geração da relação de fornecedores'),
    (r'/pregoes/quantitativo-pregao/?', 'Quantitativo por certame'),
    (r'/pregoes/quantitativo-escola/?', 'Quantitativo por escola'),
    (r'/pregoes/media-precos/?', 'Média de preços dos produtos do certame'),
    (r'/pregoes/propostas-iniciais/?', 'Propostas iniciais dos fornecedores'),
    (r'/pregoes/propostas-iniciais/gerar-link-digital/?', 'Geração do link de proposta digital'),
    (r'/pregoes/propostas-iniciais/controle-propostas-digitais/[0-9]+/invalidar/?', 'Invalidação de proposta digital'),
    (r'/pregoes/propostas-iniciais/localizar-proposta-digital/?', 'Localização de proposta digital'),
    (r'/pregoes/propostas-iniciais/controle-propostas-digitais/?', 'Controle de propostas digitais'),
    (r'/pregoes/proposta-digital/[^/]+/finalizar/?', 'Envio de proposta digital'),
    (r'/pregoes/proposta-digital/[^/]+/consultar-cnpj/?', 'Consulta de CNPJ da proposta digital'),
    (r'/pregoes/proposta-digital/[^/]+/?', 'Preenchimento de proposta digital'),
    (r'/pregoes/relatorio-distribuicao/?', 'Relatório de distribuição'),
    (r'/documentos/chamada-publica/projetos-venda/(?P<pregao_id>[0-9]+)/registrar/?', 'Registro de nova adjudicação da Chamada Pública'),
    (r'/documentos/chamada-publica/projetos-venda/(?P<projeto_id>[0-9]+)/editar/?', 'Edição de adjudicação da Chamada Pública'),
    (r'/documentos/chamada-publica/projetos-venda/(?P<projeto_id>[0-9]+)/cancelar/?', 'Cancelamento de adjudicação da Chamada Pública'),
    (r'/documentos/chamada-publica/projetos-venda/(?P<projeto_id>[0-9]+)/visualizar/?', 'Consulta de adjudicação da Chamada Pública'),
    (r'/documentos/chamada-publica/adjudicacao/?', 'Execução da Chamada Pública'),
    (r'/documentos/chamada-publica/projetos-venda/?', 'Adjudicações da Chamada Pública'),
    (r'/documentos/chamada-publica/resultado/?', 'Resultado da Chamada Pública'),
    (r'/documentos/chamada-publica/resultado/(?P<pregao_id>[0-9]+)/cadastro-reserva/(cadastrar|salvar)/?', 'Cadastro de fornecedores reserva da Chamada Pública'),
    (r'/documentos/chamada-publica/cadastro-reserva/[0-9]+/distrato-item/[0-9]+/adjudicar/?', 'Adjudicação de fornecedor reserva'),
    (r'/documentos/chamada-publica/cadastro-reserva/distrato-item/[0-9]+/adjudicar/?', 'Adjudicação de fornecedor reserva'),
    (r'/documentos/chamada-publica/cadastro-reserva/[0-9]+/desistir/?', 'Registro de desistência de fornecedor reserva'),
    (r'/documentos/chamada-publica/cadastro-reserva/[0-9]+/editar/?', 'Edição de cadastro reserva'),
    (r'/documentos/chamada-publica/cadastro-reserva/[0-9]+/cancelar/?', 'Cancelamento de cadastro reserva'),
    (r'/documentos/chamada-publica/contratos/?', 'Geração de contratos da Chamada Pública'),
    (r'/documentos/chamada-publica/contratos/(?P<pregao_id>[0-9]+)/?', 'Geração de contratos da Chamada Pública'),
    (r'/documentos/contratos/(?P<contrato_id>[0-9]+)/cancelar/?', 'Cancelamento de contrato'),
    (r'/documentos/contratos/(?P<contrato_id>[0-9]+)/distrato/?', 'Registro de distrato de contrato'),
    (r'/documentos/contratos/(?P<contrato_id>[0-9]+)/visualizar/?', 'Visualização de contrato'),
    (r'/documentos/contratos/(?P<contrato_id>[0-9]+)/(word|pdf)/?', 'Geração de contrato'),
    (r'/documentos/contratos/(?P<contrato_id>[0-9]+)/termo-rescisao-(word|pdf)/?', 'Geração de termo de rescisão'),
    (r'/documentos/pregoes-finalizados/(?P<pregao_id>[0-9]+)/contratos/(?P<escola_id>[0-9]+)/(?P<fornecedor_id>[0-9]+)/registrar/?', 'Registro de contrato do pregão'),
    (r'/documentos/pregoes-finalizados/(?P<pregao_id>[0-9]+)/contratos/lote/?', 'Geração de contratos em lote'),
    (r'/documentos/pregoes-finalizados/(?P<pregao_id>[0-9]+)/contratos/?', 'Contratos do pregão'),
    (r'/documentos/contratos-gerados/lote/[^/]+/download/?', 'Download de contratos em lote'),
    (r'/documentos/contratos-gerados/?', 'Contratos gerados'),
    (r'/documentos/realinhamento-precos/?', 'Realinhamento de preços de contratos'),
    (r'/documentos/realinhamentos/[0-9]+/termo-aditivo/?', 'Registro de termo aditivo de realinhamento'),
    (r'/documentos/troca-marca/?', 'Troca de marca de produtos contratados'),
    (r'/documentos/troca-marca/[0-9]+/termo-aditivo/?', 'Registro de termo aditivo de troca de marca'),
    (r'/aquisicoes/adicionar-manualmente/?', 'Registro manual de aquisição / nota fiscal'),
    (r'/aquisicoes/upload-xml/?', 'Importação de XML da nota fiscal'),
    (r'/aquisicoes/chave-acesso/?', 'Consulta ou registro de nota fiscal pela chave de acesso'),
    (r'/aquisicoes/colar-tabela/?', 'Importação de itens da nota fiscal por tabela'),
    (r'/aquisicoes/notas-fiscais/nova/?', 'Cadastro de nota fiscal'),
    (r'/aquisicoes/notas-fiscais/(?P<nota_id>[0-9]+)/editar/?', 'Edição de nota fiscal'),
    (r'/aquisicoes/notas-fiscais/(?P<nota_id>[0-9]+)/confirmar/?', 'Confirmação de nota fiscal'),
    (r'/aquisicoes/notas-fiscais/(?P<nota_id>[0-9]+)/cancelar/?', 'Cancelamento de nota fiscal'),
    (r'/aquisicoes/notas-fiscais/(?P<nota_id>[0-9]+)/?', 'Consulta de nota fiscal'),
    (r'/aquisicoes/(notas-fiscais/?)?', 'Notas fiscais cadastradas'),
    (r'/aquisicoes/relatorios/saldo-aquisicoes/?', 'Relatório de saldo de aquisições'),
    (r'/usuarios/minha-conta/?', 'Alteração dos dados da própria conta'),
    (r'/usuarios/novo/?', 'Cadastro de usuário'),
    (r'/usuarios/[0-9]+/editar/?', 'Edição de usuário'),
    (r'/usuarios/[0-9]+/senha/?', 'Alteração de senha de usuário'),
    (r'/usuarios/[0-9]+/status/?', 'Alteração da situação de usuário'),
    (r'/usuarios/?', 'Gerenciamento de usuários'),
]
for caminho, rotulo in [('fornecedores','fornecedores'), ('escolas','escolas'), ('itens','produtos'), ('municipios','municípios'), ('unidades-medida','unidades de medida')]:
    ROTAS.extend([
        (rf'/cadastros/{caminho}/?', f'Cadastro de {rotulo}'),
        (rf'/cadastros/{caminho}/[0-9]+/editar/?', f'Edição no cadastro de {rotulo}'),
        (rf'/cadastros/{caminho}/[0-9]+/excluir/?', f'Exclusão no cadastro de {rotulo}'),
    ])
for caminho, rotulo in [('resultado','Resultado final'), ('ata-adjudicacao','Ata de adjudicação'), ('ata-fornecedores-participantes','Ata de fornecedores participantes'), ('fornecedores-adjudicados-reserva','Relação de adjudicados e reservas'), ('certidao-regularidade','Certidão de regularidade'), ('despacho-homologacao','Despacho de homologação'), ('extrato-homologacao','Extrato de homologação'), ('extrato-contrato','Extrato de contrato')]:
    sufixo = '' if caminho == 'resultado' else '/' + caminho
    ROTAS.append((rf'/documentos/chamada-publica/resultado/(?P<pregao_id>[0-9]+){sufixo}/(word|pdf)/?', f'Geração de {rotulo.lower()} da Chamada Pública'))
for caminho in ['calendario-certames','quantitativo-certame','quantitativo-escola','media-precos-certame','saldo-certame','saldo-escola','contratos-por-escola','contratos-por-fornecedor','itens-sem-contrato','resumo-financeiro-certame','resumo-financeiro-escola','distratos','realinhamentos','consolidado-chamada-publica']:
    rotulo = caminho.replace('-', ' ').replace('media', 'média').replace('precos', 'preços')
    ROTAS.append((rf'/documentos/relatorios/{caminho}/?', 'Relatório: ' + rotulo))
ROTAS.append((r'/execucao/abrir/(?P<pregao_id>[0-9]+)/?', 'Abertura da execução do pregão'))
for sufixo, rotulo in [('', 'Disputa de lances do item'), ('/alterar', 'Alteração de item na conferência'), ('/lance/[0-9]+/alterar', 'Alteração de lance na conferência'), ('/lance/[0-9]+/excluir', 'Exclusão de lance na conferência'), ('/beneficio-me-epp/[0-9]+/exercer', 'Exercício do benefício ME/EPP'), ('/beneficio-me-epp/[0-9]+/recusar', 'Recusa do benefício ME/EPP')]:
    ROTAS.append((rf'/execucao/pregao/(?P<pregao_id>[0-9]+)/item/[0-9]+{sufixo}/?', rotulo))
for sufixo, rotulo in [('proximo-item', 'Avanço para o próximo item'), ('fim', 'Encerramento da disputa'), ('conferencia', 'Conferência do pregão'), ('finalizar', 'Finalização do pregão'), ('finalizado', 'Consulta do pregão finalizado')]:
    ROTAS.append((rf'/execucao/pregao/(?P<pregao_id>[0-9]+)/{sufixo}/?', rotulo))
for sufixo, rotulo in [('resultado-final', 'Resultado final do pregão'), ('fornecedores-vencedores', 'Relação de fornecedores vencedores'), ('planilha-lances', 'Planilha de lances'), ('ata-sessao-credenciamento', 'Ata de credenciamento'), ('ata-sessao-adjudicacao', 'Ata de adjudicação do pregão'), ('ata-sessao-lances-classificacao', 'Ata de lances e classificação'), ('ata-registro-precos', 'Ata de registro de preços'), ('extrato-contrato', 'Extrato de contrato do pregão'), ('despacho-homologacao', 'Despacho de homologação do pregão'), ('extrato-homologacao', 'Extrato de homologação do pregão')]:
    ROTAS.append((rf'/documentos/pregoes-finalizados/(?P<pregao_id>[0-9]+)/{sufixo}(/(word|pdf))/?', rotulo))
ROTAS.extend([(r'/execucao/.*', 'Operação na execução do pregão'), (r'/importacoes/.*', 'Operação de importação, exportação ou backup')])

REFERENCIAS = {'pregao_id': 'Certame', 'projeto_id': 'Adjudicação', 'contrato_id': 'Contrato', 'nota_id': 'Nota fiscal', 'escola_id': 'Escola', 'fornecedor_id': 'Fornecedor'}


def caminho_registro(registro):
    caminho = registro.caminho or ''
    if not caminho and re.match(TECNICA, registro.descricao or '', re.I):
        caminho = (registro.descricao or '').split(' ', 2)[-1] if ' em /' in registro.descricao else registro.descricao.split(' ', 1)[-1]
    return caminho.split('?', 1)[0]


def descrever(registro):
    original = registro.descricao or ''
    caminho = caminho_registro(registro)
    modulo = MODULOS.get(registro.modulo, registro.modulo.replace('_', ' ').capitalize() if registro.modulo else 'Sistema')
    tecnico = not original.strip() or bool(re.match(TECNICA, original, re.I))
    ids = {}
    rotulo = None
    for padrao, nome in ROTAS:
        match = re.fullmatch(padrao, caminho)
        if match:
            rotulo = nome
            ids = match.groupdict()
            break
    # Somente IDs explicitamente registrados; nunca inferir pelo registro anterior.
    if isinstance(registro.dados, dict):
        for chave in REFERENCIAS:
            valor = registro.dados.get(chave)
            if chave not in ids and type(valor) in (str, int) and re.fullmatch(r'[0-9]{1,18}', str(valor)):
                ids[chave] = str(valor)
    ids = {k: int(v) for k, v in ids.items() if v and len(str(v)) <= 18 and int(v) > 0}
    if tecnico:
        if registro.acao == 'acesso_bloqueado':
            titulo = 'Acesso bloqueado: ' + (rotulo or modulo)
        else:
            titulo = 'Solicitação: ' + (rotulo or modulo)
    else:
        titulo = original
    return {'titulo': titulo, 'tecnico': tecnico, 'ids': ids, 'modulo': modulo}


def padrao_sql(padrao):
    return '^' + re.sub(r'\(\?P<[^>]+>', '(', padrao) + '$'
