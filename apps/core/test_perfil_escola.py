from datetime import date
from types import SimpleNamespace
from unittest.mock import patch

from django.contrib.auth import get_user_model
from django.test import SimpleTestCase, RequestFactory, TestCase
from django.urls import reverse
from django.http import Http404, HttpResponse

from .middleware import usuario_pode_acessar_caminho
from apps.cadastros.models import Municipio, Escola, Fornecedor
from apps.pregoes.models import Pregao, PregaoMunicipio
from apps.documentos.models import ContratoGerado
from apps.aquisicoes.models import AquisicaoNotaFiscal
from apps.usuarios.models import PerfilUsuario
from apps.documentos import views as docs
from apps.aquisicoes import views as aq


class RotasConsultaEscolaTests(SimpleTestCase):
    def setUp(self):
        self.rf = RequestFactory()
        self.user = SimpleNamespace(is_authenticated=True, is_active=True,
            is_superuser=False, perfil_acesso=SimpleNamespace(perfil="consulta_escola", escola_id=1))

    def permitido(self, nome, metodo="GET", args=()):
        request = self.rf.generic(metodo, reverse(nome, args=args))
        request.user = self.user
        return usuario_pode_acessar_caminho(self.user, request)

    def test_leitura_permitida_sem_escrita(self):
        for nome, args in [("documentos:resultado_chamada_publica", ()),
                           ("documentos:gerar_resultado_chamada_publica_pdf", (1,)),
                           ("documentos:visualizar_projeto_venda", (1,)),
                           ("documentos:contratos_gerados", ()),
                           ("documentos:visualizar_contrato", (1,)),
                           ("documentos:relatorios_consolidado_chamada_publica", ()),
                           ("documentos:relatorios_calendario_certames", ()),
                           ("documentos:documentos_escolas_por_pregao", (1,)),
                           ("pregoes:relatorio_distribuicao", ())]:
            with self.subTest(nome=nome):
                self.assertTrue(self.permitido(nome, args=args))
                self.assertFalse(self.permitido(nome, "POST", args))

    def test_aquisicoes_operacionais(self):
        for nome, args in [("aquisicoes:aquisicao_manual_nova", ()),
                           ("aquisicoes:upload_xml", ()),
                           ("aquisicoes:chave_acesso", ()),
                           ("aquisicoes:nota_fiscal_editar", (1,)),
                           ("aquisicoes:nota_fiscal_cancelar", (1,))]:
            self.assertTrue(self.permitido(nome, "GET", args))
            self.assertTrue(self.permitido(nome, "POST", args))
        self.assertTrue(self.permitido("aquisicoes:notas_fiscais"))
        self.assertTrue(self.permitido("aquisicoes:relatorio_saldo_aquisicoes"))

    def test_acoes_proibidas_mesmo_por_url(self):
        for nome, args in [("documentos:registrar_projeto_venda", (1,)),
                           ("documentos:editar_projeto_venda", (1,)),
                           ("documentos:cancelar_projeto_venda", (1,)),
                           ("documentos:gerar_resultado_chamada_publica_word", (1,)),
                           ("documentos:cadastrar_fornecedores_reserva_chamada_publica", (1,)),
                           ("documentos:cancelar_contrato", (1,)),
                           ("documentos:registrar_distrato_contrato", (1,)),
                           ("pregoes:pregoes", ()),
                           ("aquisicoes:colar_tabela", ())]:
            for metodo in ("GET", "POST"):
                self.assertFalse(self.permitido(nome, metodo, args), nome)
        self.user.perfil_acesso.escola_id = None
        self.assertFalse(self.permitido("aquisicoes:notas_fiscais"))
        self.assertFalse(self.permitido("aquisicoes:chave_acesso", "GET"))
        self.assertFalse(self.permitido("aquisicoes:chave_acesso", "POST"))


class IsolamentoConsultaEscolaTests(TestCase):
    @classmethod
    def setUpTestData(cls):
        m1 = Municipio.objects.create(nome="Município A", uf="MT")
        m2 = Municipio.objects.create(nome="Município B", uf="MT")
        cls.e1 = Escola.objects.create(nome_escola="Escola A", municipio=m1, cnpj="11.222.333/0001-81")
        cls.e2 = Escola.objects.create(nome_escola="Escola B", municipio=m1)
        cls.e3 = Escola.objects.create(nome_escola="Escola C", municipio=m2)
        cls.p1 = Pregao.objects.create(numero="1", ano=2026, data_pregao=date(2026, 1, 1), tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA)
        cls.p2 = Pregao.objects.create(numero="2", ano=2026, data_pregao=date(2026, 1, 1), tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA)
        PregaoMunicipio.objects.create(pregao=cls.p1, municipio=m1)
        PregaoMunicipio.objects.create(pregao=cls.p2, municipio=m2)
        cls.f1 = Fornecedor.objects.create(razao_social="Fornecedor A")
        cls.f2 = Fornecedor.objects.create(razao_social="Fornecedor B")
        cls.c1 = ContratoGerado.objects.create(pregao=cls.p1, escola=cls.e1, fornecedor=cls.f1)
        cls.c2 = ContratoGerado.objects.create(pregao=cls.p1, escola=cls.e2, fornecedor=cls.f2)
        cls.n2 = AquisicaoNotaFiscal.objects.create(pregao=cls.p1, escola=cls.e2, fornecedor=cls.f2, contrato=cls.c2)
        cls.user = get_user_model().objects.create_user(username="escola_teste", password="teste-seguro-123")
        PerfilUsuario.objects.update_or_create(usuario=cls.user, defaults={"perfil":"consulta_escola", "escola":cls.e1})

    def setUp(self):
        self.client.force_login(self.user)
        self.rf = RequestFactory()

    def request(self):
        request = self.rf.get("/")
        request.user = self.user
        return request

    def test_escopo_municipio_chamada_e_escola_contrato(self):
        req = self.request()
        self.assertEqual(set(docs.chamadas_permitidas_resultado(req, Pregao.objects.all()).values_list("pk", flat=True)), {self.p1.pk})
        self.assertEqual(set(docs.aplicar_restricao_escola_contratos(req, ContratoGerado.objects.all()).values_list("pk", flat=True)), {self.c1.pk})
        self.assertEqual(set(aq.contratos_permitidos(req).values_list("pk", flat=True)), {self.c1.pk})
        self.assertFalse(aq.aquisicoes_permitidas(req).filter(pk=self.n2.pk).exists())

    def test_acessos_diretos_outro_municipio_e_nova_adjudicacao(self):
        rota = reverse("documentos:resultado_chamada_publica")
        self.assertEqual(self.client.get(rota, {"pregao":self.p2.pk}).status_code, 404)
        self.assertEqual(self.client.get(rota, {"pregao":self.p1.pk,"aba":"nova_adjudicacao"}).status_code, 403)
        self.assertEqual(self.client.get(reverse("documentos:gerar_resultado_chamada_publica_pdf", args=[self.p2.pk])).status_code, 404)

    def test_ajax_e_notas_de_outra_escola(self):
        resposta = self.client.get(reverse("documentos:documentos_escolas_por_pregao", args=[self.p1.pk]))
        self.assertEqual({v["id"] for v in resposta.json()["escolas"]}, {self.e1.pk})
        resposta = self.client.get(reverse("documentos:documentos_fornecedores_por_pregao", args=[self.p1.pk]))
        self.assertEqual({v["id"] for v in resposta.json()["fornecedores"]}, {self.f1.pk})
        self.assertEqual(self.client.get(reverse("aquisicoes:nota_fiscal_detalhe", args=[self.n2.pk])).status_code, 404)
        self.assertEqual(self.client.post(reverse("aquisicoes:nota_fiscal_cancelar", args=[self.n2.pk])).status_code, 404)
        self.n2.refresh_from_db()
        self.assertNotEqual(self.n2.status, AquisicaoNotaFiscal.STATUS_CANCELADA)
        self.assertEqual(self.client.get(reverse("aquisicoes:ajax_itens_contrato", args=[self.c2.pk])).status_code, 404)

    def test_chave_acesso_contrato_de_outra_escola(self):
        rota = reverse("aquisicoes:chave_acesso")
        with patch.object(aq, "validar_chave_acesso_nfe", return_value=(True, "1" * 44, "")), patch.object(aq, "consultar_xml_consultadanfe") as consulta:
            resposta = self.client.post(rota, {"contrato": self.c2.pk, "chave_acesso": "1" * 44})
            self.assertEqual(resposta.status_code, 404)
            consulta.assert_not_called()

    def test_chave_acesso_destinatario(self):
        rota = reverse("aquisicoes:chave_acesso")
        dados = {"chave": "1" * 44, "destinatario": {"cnpj": "99999999000199"}}
        with patch.object(aq, "validar_chave_acesso_nfe", return_value=(True, "1" * 44, "")), patch.object(aq, "consultar_xml_consultadanfe", return_value={"codigo_xml": "<xml/>"}), patch.object(aq, "extrair_dados_xml_nfe", return_value=dados), patch.object(aq, "renderizar_revisao_xml", return_value=HttpResponse("revisao")) as revisao:
            resposta = self.client.post(rota, {"contrato": self.c1.pk, "chave_acesso": "1" * 44})
            self.assertContains(resposta, "não possui o CNPJ da sua escola")
            revisao.assert_not_called()
            dados["destinatario"]["cnpj"] = "11222333000181"
            resposta = self.client.post(rota, {"contrato": self.c1.pk, "chave_acesso": "1" * 44})
            self.assertEqual(resposta.status_code, 200)
            revisao.assert_called_once()

    def test_chave_acesso_confirmacao_destinatario(self):
        rota = reverse("aquisicoes:chave_acesso")
        dados_token = {"contrato_id": self.c1.pk, "origem_revisao": "chave_acesso"}
        dados = {"chave": "1" * 44, "destinatario": {"cnpj": "99999999000199"}}
        with patch.object(aq, "ler_token_xml_temporario", return_value=(dados_token, b"<xml/>")), patch.object(aq, "extrair_dados_xml_nfe", return_value=dados), patch.object(aq, "renderizar_revisao_xml") as revisao:
            antes = AquisicaoNotaFiscal.objects.count()
            resposta = self.client.post(rota, {"acao": "confirmar_xml", "token_importacao": "teste"})
            self.assertEqual(resposta.status_code, 302)
            self.assertEqual(AquisicaoNotaFiscal.objects.count(), antes)
            revisao.assert_not_called()
