from types import SimpleNamespace
from unittest import TestCase
import re
from .descricoes import descrever, ROTAS, padrao_sql, TECNICA

class DescricoesTest(TestCase):
    def registro(self, caminho, descricao=None, **kwargs):
        valores = dict(caminho=caminho, descricao=descricao if descricao is not None else 'POST em ' + caminho, modulo='documentos', acao='post', dados={})
        valores.update(kwargs)
        return SimpleNamespace(**valores)

    def test_registro_adjudicacao(self):
        d = descrever(self.registro('/documentos/chamada-publica/projetos-venda/17/registrar/'))
        self.assertIn('Registro de nova adjudicação', d['titulo'])
        self.assertEqual(d['ids'], {'pregao_id': 17})
        self.assertTrue(d['tecnico'])

    def test_edicao_adjudicacao(self):
        d = descrever(self.registro('/documentos/chamada-publica/projetos-venda/89/editar/'))
        self.assertEqual(d['ids'], {'projeto_id': 89})
        self.assertIn('Edição de adjudicação', d['titulo'])

    def test_media_precos_sem_identificador(self):
        d = descrever(self.registro('/pregoes/media-precos/', modulo='pregoes'))
        self.assertIn('Média de preços', d['titulo'])
        self.assertFalse(d['ids'])

    def test_descricao_detalhada_preservada(self):
        texto = 'Substituição de item: arroz → feijão'
        d = descrever(self.registro('/pregoes/quantitativo-pregao/', texto, dados={'pregao_id': 12}))
        self.assertEqual(d['titulo'], texto)
        self.assertFalse(d['tecnico'])
        self.assertEqual(d['ids'], {'pregao_id': 12})

    def test_caminho_prevalece(self):
        d = descrever(self.registro('/pregoes/17/editar/', dados={'pregao_id': 99}))
        self.assertEqual(d['ids']['pregao_id'], 17)

    def test_bloqueio(self):
        d = descrever(self.registro('/pregoes/17/editar/', acao='acesso_bloqueado'))
        self.assertTrue(d['titulo'].startswith('Acesso bloqueado:'))

    def test_caminho_na_descricao(self):
        d = descrever(self.registro('', 'POST em /pregoes/17/editar/'))
        self.assertEqual(d['ids']['pregao_id'], 17)

    def test_rota_desconhecida(self):
        d = descrever(self.registro('/documentos/outra-rota/'))
        self.assertEqual(d['titulo'], 'Solicitação: Documentos e contratos')

    def test_padrao_busca(self):
        for padrao, _ in ROTAS:
            re.compile(padrao_sql(padrao))
        padrao, _ = next((p, r) for p, r in ROTAS if 'Registro de nova adjudicação' in r)
        self.assertTrue(re.search(TECNICA + padrao_sql(padrao)[2:], 'POST em /documentos/chamada-publica/projetos-venda/17/registrar/'))
