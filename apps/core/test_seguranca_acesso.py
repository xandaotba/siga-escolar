"""Testes de regressão do controle de acesso, sem gravar no banco de dados."""
from types import SimpleNamespace
from unittest.mock import Mock, patch
from uuid import UUID

from django.http import HttpResponse
from django.test import RequestFactory, SimpleTestCase
from django.urls import reverse

from .middleware import LoginRequiredMiddleware, usuario_pode_acessar_caminho


class SegurancaAcessoTests(SimpleTestCase):
    def setUp(self):
        self.factory = RequestFactory()
        self.destino = Mock(side_effect=lambda request: HttpResponse("OK"))
        self.middleware = LoginRequiredMiddleware(self.destino)

    def usuario(self, perfil=None, *, autenticado=True, ativo=True, staff=False, superuser=False):
        return SimpleNamespace(
            is_authenticated=autenticado, is_active=ativo,
            is_staff=staff, is_superuser=superuser,
            perfil_acesso=SimpleNamespace(perfil=perfil, escola_id=1) if perfil else None,
        )

    def requisicao(self, url, user, metodo="GET"):
        request = self.factory.generic(metodo, url)
        request.user = user
        return request

    def test_anonimo_nao_chega_a_view_privada(self):
        anonimo = self.usuario(autenticado=False, ativo=False)
        rotas = [
            reverse("dashboard"), reverse("pregoes:pregoes"),
            reverse("pregoes:editar_pregao", args=[1]),
            reverse("pregoes:media_precos"), reverse("pregoes:quantitativo_pregao"),
            reverse("pregoes:quantitativo_escola"), reverse("usuarios:usuarios"),
            reverse("pregoes:gerar_link_proposta_digital"),
            reverse("pregoes:escolas_por_pregao", args=[1]),
            reverse("aquisicoes:chave_acesso"),
        ]
        for rota in rotas:
            for metodo in ("GET", "POST", "DELETE"):
                with self.subTest(rota=rota, metodo=metodo):
                    resposta = self.middleware(self.requisicao(rota, anonimo, metodo))
                    self.assertEqual(resposta.status_code, 302)
                    self.assertTrue(resposta.url.startswith(reverse("login") + "?"))
        self.destino.assert_not_called()

    def test_rotas_publicas_explicitas(self):
        anonimo = self.usuario(autenticado=False, ativo=False)
        token = UUID("00000000-0000-4000-8000-000000000001")
        rotas = [
            (reverse("login"), "GET"),
            (reverse("password_reset"), "POST"),
            (reverse("password_reset_done"), "GET"),
            (reverse("password_reset_confirm", args=["MQ", "set-password"]), "GET"),
            (reverse("password_reset_complete"), "GET"),
            (reverse("pregoes:proposta_digital_publica", args=[token]), "GET"),
            (reverse("pregoes:proposta_digital_publica_amigavel", args=["15", 2027]), "GET"),
            (reverse("pregoes:consultar_cnpj_proposta_digital", args=[token]), "GET"),
            (reverse("pregoes:finalizar_proposta_digital", args=[token]), "POST"),
        ]
        for rota, metodo in rotas:
            with self.subTest(rota=rota):
                self.assertEqual(self.middleware(self.requisicao(rota, anonimo, metodo)).status_code, 200)
        self.assertEqual(self.destino.call_count, len(rotas))

    def test_consulta_nao_herda_permissao_do_dashboard(self):
        consulta = self.usuario("consulta_escola")
        self.assertTrue(usuario_pode_acessar_caminho(consulta, self.requisicao(reverse("dashboard"), consulta)))
        with patch("apps.core.middleware.messages.error"):
            for metodo in ("GET", "POST"):
                resposta = self.middleware(self.requisicao(reverse("pregoes:pregoes"), consulta, metodo))
                self.assertEqual(resposta.status_code, 302)
                self.assertEqual(resposta.url, reverse("dashboard"))
        self.destino.assert_not_called()

    def test_pregoeiro_e_administrador(self):
        pregoeiro = self.usuario("pregoeiro")
        admin = self.usuario("administrador")
        for user in (pregoeiro, admin):
            resposta = self.middleware(self.requisicao(reverse("pregoes:pregoes"), user))
            self.assertEqual(resposta.status_code, 200)
            self.assertIn("no-store", resposta["Cache-Control"])
        with patch("apps.core.middleware.messages.error"):
            resposta = self.middleware(self.requisicao(reverse("usuarios:usuarios"), pregoeiro))
            self.assertEqual(resposta.status_code, 302)
        self.assertEqual(self.destino.call_count, 2)

    def test_usuario_inativo_e_admin_django(self):
        inativo = self.usuario("administrador", ativo=False)
        self.assertEqual(self.middleware(self.requisicao(reverse("pregoes:pregoes"), inativo)).status_code, 302)
        consulta = self.usuario("consulta_escola")
        self.assertEqual(self.middleware(self.requisicao(reverse("admin:index"), consulta)).status_code, 403)
        self.destino.assert_not_called()

    def test_minha_conta_exata_e_consulta_sem_escrita(self):
        consulta = self.usuario("consulta_escola")
        self.assertTrue(usuario_pode_acessar_caminho(consulta, self.requisicao(reverse("usuarios:minha_conta"), consulta, "POST")))
        self.assertTrue(usuario_pode_acessar_caminho(consulta, self.requisicao(reverse("pregoes:relatorio_distribuicao"), consulta)))
        self.assertFalse(usuario_pode_acessar_caminho(consulta, self.requisicao(reverse("pregoes:relatorio_distribuicao"), consulta, "POST")))
