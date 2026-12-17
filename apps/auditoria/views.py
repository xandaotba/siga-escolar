from django.contrib.auth.decorators import login_required, user_passes_test
from django.core.paginator import Paginator
from django.db.models import Q
from django.shortcuts import render

from .models import RegistroAuditoria
from .descricoes import MODULOS, ROTAS, TECNICA, REFERENCIAS, descrever, padrao_sql


def usuario_pode_ver_auditoria(user):
    if not user.is_authenticated:
        return False
    if user.is_superuser:
        return True
    perfil = getattr(user, 'perfil_acesso', None)
    return bool(perfil and perfil.perfil == 'administrador' and user.is_active)


def filtro_busca(busca):
    """Pesquisa também pelos títulos traduzidos, antes da paginação."""
    filtro = (Q(descricao__icontains=busca) | Q(objeto_repr__icontains=busca)
              | Q(caminho__icontains=busca) | Q(view_name__icontains=busca))
    termo = busca.casefold()
    genericos = Q(descricao__iregex=TECNICA) | Q(descricao='')
    for padrao, rotulo in ROTAS:
        if termo in ('Solicitação: ' + rotulo).casefold() or termo in ('Acesso bloqueado: ' + rotulo).casefold():
            filtro |= genericos & (Q(caminho__regex=padrao_sql(padrao)) |
                                  Q(caminho='', descricao__iregex=TECNICA + padrao_sql(padrao)[2:]))
    for modulo, rotulo in MODULOS.items():
        if termo in rotulo.casefold():
            filtro |= Q(modulo=modulo)
    return filtro


def preparar_registros(registros):
    """Referências atuais, explicitamente distinguidas de fatos históricos."""
    from apps.pregoes.models import Pregao
    from apps.documentos.models import ProjetoVenda, ContratoGerado
    from apps.aquisicoes.models import AquisicaoNotaFiscal
    from apps.cadastros.models import Escola, Fornecedor

    linhas = [(r, descrever(r)) for r in registros]
    ids = {k: {d['ids'][k] for _, d in linhas if k in d['ids']} for k in REFERENCIAS}
    def certame(p):
        tipo = 'Chamada Pública' if p.tipo_certame == 'chamada_publica' else 'Pregão'
        return f'{tipo} {p.numero}/{p.ano}'
    referencias = {
        'pregao_id': {p.pk: certame(p) for p in Pregao.objects.filter(pk__in=ids['pregao_id'])},
        'projeto_id': {p.pk: f'{certame(p.pregao)} — {p.fornecedor.razao_social}' for p in ProjetoVenda.objects.filter(pk__in=ids['projeto_id']).select_related('pregao', 'fornecedor')},
        'contrato_id': {c.pk: f'{c.numero_contrato or "Sem número"} — {c.escola.nome_escola}' for c in ContratoGerado.objects.filter(pk__in=ids['contrato_id']).select_related('escola')},
        'nota_id': {n.pk: f'{n.numero_nota or "Sem número"} — {n.escola.nome_escola}' for n in AquisicaoNotaFiscal.objects.filter(pk__in=ids['nota_id']).select_related('escola')},
        'escola_id': {e.pk: e.nome_escola for e in Escola.objects.filter(pk__in=ids['escola_id'])},
        'fornecedor_id': {f.pk: f.razao_social for f in Fornecedor.objects.filter(pk__in=ids['fornecedor_id'])},
    }
    for registro, dados in linhas:
        registro.descricao_amigavel = dados['titulo']
        registro.registro_tecnico = dados['tecnico']
        registro.modulo_amigavel = dados['modulo']
        registro.referencias_auditoria = []
        for chave, valor in dados['ids'].items():
            atual = referencias[chave].get(valor)
            texto = f'{REFERENCIAS[chave]} — ID interno {valor}'
            if atual:
                texto += f' · Referência atual: {atual}'
            registro.referencias_auditoria.append(texto)
        # Não exibir tokens de redefinição de senha no detalhe da tabela.
        registro.caminho_exibicao = registro.caminho
        registro.descricao_original_exibicao = registro.descricao
        if '/redefinir-senha/' in (registro.caminho or '') or '/redefinir-senha/' in (registro.descricao or ''):
            registro.caminho_exibicao = '/redefinir-senha/[oculto]/'
            if registro.registro_tecnico:
                registro.descricao_original_exibicao = 'Solicitação de redefinição de senha (token oculto).'
    return [r for r, _ in linhas]


@login_required
@user_passes_test(usuario_pode_ver_auditoria, login_url='dashboard')
def historico(request):
    registros = RegistroAuditoria.objects.select_related('usuario').all()
    usuario = request.GET.get('usuario', '').strip()
    acao = request.GET.get('acao', '').strip()
    modulo = request.GET.get('modulo', '').strip()
    busca = request.GET.get('busca', '').strip()
    data_inicial = request.GET.get('data_inicial', '').strip()
    data_final = request.GET.get('data_final', '').strip()
    if usuario:
        registros = registros.filter(Q(usuario_username__icontains=usuario) | Q(usuario_nome__icontains=usuario))
    if acao:
        registros = registros.filter(acao=acao)
    if modulo:
        registros = registros.filter(modulo__icontains=modulo)
    if busca:
        registros = registros.filter(filtro_busca(busca))
    if data_inicial:
        registros = registros.filter(criado_em__date__gte=data_inicial)
    if data_final:
        registros = registros.filter(criado_em__date__lte=data_final)
    paginator = Paginator(registros, 30)
    page_obj = paginator.get_page(request.GET.get('page'))
    page_obj.object_list = preparar_registros(page_obj.object_list)
    modulos = RegistroAuditoria.objects.exclude(modulo='').values_list('modulo', flat=True).distinct().order_by('modulo')
    parametros = request.GET.copy()
    parametros.pop('page', None)
    return render(request, 'auditoria/historico.html', {
        'page_obj': page_obj, 'acoes': RegistroAuditoria.ACAO_CHOICES,
        'modulos': [(m, MODULOS.get(m, m)) for m in modulos],
        'query_filtros': parametros.urlencode(),
        'filtros': {'usuario': usuario, 'acao': acao, 'modulo': modulo, 'busca': busca,
                    'data_inicial': data_inicial, 'data_final': data_final},
    })
