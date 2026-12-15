from django.contrib import messages
from django.shortcuts import redirect
from django.urls import Resolver404, resolve, reverse
from django.contrib.auth.views import redirect_to_login
from django.http import HttpResponseForbidden
from django.utils.cache import add_never_cache_headers


def obter_perfil_usuario(user):
    if not user.is_authenticated or not user.is_active:
        return None

    if user.is_superuser:
        return "administrador"

    perfil = getattr(user, "perfil_acesso", None)

    if not perfil:
        return None

    return perfil.perfil


def usuario_pode_acessar_caminho(user, request):
    """
    Controle central de permissões por perfil.

    Administrador:
    - acesso total.

    Pregoeiro:
    - dashboard;
    - pregões;
    - execução;
    - documentos de apoio do pregão e contratos em modo operacional;
    - não acessa cadastros nem usuários.

    Consulta/Escola:
    - dashboard;
    - documentos, contratos e relatórios apenas em modo consulta/download;
    - não pode enviar POST para criar/alterar/excluir dados.
    """

    if not user.is_authenticated or not user.is_active:
        return False

    if user.is_superuser:
        return True

    perfil = obter_perfil_usuario(user)
    caminho = request.path_info
    metodo = request.method.upper()

    caminhos_gerais = [
        reverse("dashboard"),
        reverse("logout"),
        # Todo usuário autenticado pode editar a própria conta.
        reverse("usuarios:minha_conta"),
    ]

    if request.path in caminhos_gerais:
        return True

    if perfil == "administrador":
        return True

    if not perfil:
        return False

    if perfil == "pregoeiro":
        caminhos_permitidos = [
            "/pregoes/",
            "/execucao/",
            "/documentos/pregoes-finalizados/",
            "/documentos/contratos-gerados/",
            "/documentos/contratos/",
        ]

        caminhos_bloqueados = [
            "/usuarios/",
            "/cadastros/",
            "/documentos/realinhamento-precos/",
            "/documentos/realinhamentos/",
            "/documentos/troca-marca/",
        ]

        if any(caminho.startswith(item) for item in caminhos_bloqueados):
            return False

        trechos_bloqueados_contratos = [
            "/distrato/",
            "/cancelar/",
        ]

        if caminho.startswith("/documentos/contratos/") and any(
            trecho in caminho for trecho in trechos_bloqueados_contratos
        ):
            return False

        return any(caminho.startswith(item) for item in caminhos_permitidos)

    if perfil == "consulta_escola":
        if metodo not in ["GET", "HEAD", "OPTIONS"]:
            return False

        caminhos_permitidos = [
            "/documentos/pregoes-finalizados/",
            "/documentos/contratos-gerados/",
            "/documentos/contratos/",
            "/pregoes/relatorio-distribuicao/",
        ]

        caminhos_bloqueados = [
            "/documentos/realinhamento-precos/",
            "/documentos/realinhamentos/",
            "/documentos/troca-marca/",
            "/documentos/contratos-lote/",
            "/documentos/ajax/",
            "/usuarios/",
            "/cadastros/",
            "/execucao/",
        ]

        if any(caminho.startswith(item) for item in caminhos_bloqueados):
            return False

        trechos_bloqueados_contratos = [
            "/distrato/",
            "/cancelar/",
        ]

        if caminho.startswith("/documentos/contratos/") and any(
            trecho in caminho for trecho in trechos_bloqueados_contratos
        ):
            return False

        return any(caminho.startswith(item) for item in caminhos_permitidos)

    return False


# Somente rotas explicitamente públicas. Não liberar prefixos de URLs,
# STATIC_URL ou MEDIA_URL: um prefixo raiz liberaria todas as páginas.
ROTAS_PUBLICAS = frozenset({
    "login",
    "password_reset",
    "password_reset_done",
    "password_reset_confirm",
    "password_reset_complete",
    "admin:login",
    "pregoes:proposta_digital_publica",
    "pregoes:proposta_digital_publica_amigavel",
    "pregoes:consultar_cnpj_proposta_digital",
    "pregoes:finalizar_proposta_digital",
})


class LoginRequiredMiddleware:
    """Exige autenticação e autorização por padrão, inclusive em POST e AJAX."""

    def __init__(self, get_response):
        self.get_response = get_response

    def __call__(self, request):
        try:
            rota = resolve(request.path_info, urlconf=getattr(request, "urlconf", None))
        except Resolver404:
            rota = None

        nome_rota = rota.view_name if rota is not None else None
        if nome_rota in ROTAS_PUBLICAS:
            return self.get_response(request)

        user = request.user
        if not user.is_authenticated or not user.is_active:
            resposta = redirect_to_login(request.get_full_path())
        elif rota is not None and rota.namespace == "admin":
            # O admin mantém suas próprias verificações por modelo e ação.
            if user.is_staff:
                resposta = self.get_response(request)
            else:
                resposta = HttpResponseForbidden("Acesso não autorizado.")
        elif rota is None:
            # Deixa Django tratar URLs inexistentes (404/APPEND_SLASH).
            resposta = self.get_response(request)
        elif not usuario_pode_acessar_caminho(user, request):
            messages.error(request, "Você não tem permissão para acessar esta área do sistema.")
            resposta = redirect("dashboard")
        else:
            resposta = self.get_response(request)

        # Evita reutilizar páginas privadas de cache após sair da conta.
        add_never_cache_headers(resposta)
        return resposta
