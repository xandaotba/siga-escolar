

from decimal import Decimal, InvalidOperation
from datetime import datetime
from collections import defaultdict
from copy import deepcopy

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.shortcuts import get_object_or_404, redirect, render
from django.urls import reverse
from django.db.models import Sum, Max, Count
from django.db import models
from django.db import transaction, IntegrityError
from django.core.exceptions import ValidationError
from django.core import signing
from django.utils import timezone

from apps.cadastros.models import Escola, Fornecedor, Item
from apps.execucao.models import BeneficioMEEPP
from apps.pregoes.models import (
    Lance,
    Pregao,
    PregaoFornecedor,
    PregaoItem,
    ResultadoItem,
    PropostaInicialItem,
    QuantitativoEscola,
    QuantitativoPregao,
)

from .models import (
    ContratoGerado,
    ContratoItemGerado,
    DistratoContrato,
    DistratoContratoItem,
    RealinhamentoPreco,
    RealinhamentoPrecoItem,
    TrocaMarca,
    TrocaMarcaItem,
    ProjetoVenda,
    ProjetoVendaItem,
    ResultadoChamadaPublicaItem,
    CadastroReservaChamadaPublica,
    AdjudicacaoReservaChamadaPublica,
)

from io import BytesIO
from pathlib import Path

from django.conf import settings
from django.http import HttpResponse, JsonResponse, Http404, HttpResponseForbidden
from docx import Document
from docx.text.paragraph import Paragraph
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.section import WD_ORIENT
from docx.shared import Pt, Cm, Inches, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from num2words import num2words
import re
import os
import shutil
import subprocess
import tempfile
import logging
from zipfile import ZipFile, ZIP_DEFLATED

logger = logging.getLogger(__name__)


# ============================================================
# CONTROLE DE VISUALIZAÇÃO POR ESCOLA - PERFIL CONSULTA/ESCOLA
# ============================================================

def usuario_eh_consulta_escola(request):
    if not getattr(request, "user", None) or not request.user.is_authenticated:
        return False

    if request.user.is_superuser:
        return False

    perfil = getattr(request.user, "perfil_acesso", None)

    return bool(perfil and perfil.perfil == "consulta_escola")


def escola_vinculada_usuario(request):
    perfil = getattr(request.user, "perfil_acesso", None)

    if not perfil:
        return None

    return perfil.escola


def aplicar_restricao_escola_contratos(request, queryset):
    """
    Para usuários Consulta/Escola, limita contratos somente à escola
    vinculada no cadastro do usuário.
    """
    if not usuario_eh_consulta_escola(request):
        return queryset

    escola = escola_vinculada_usuario(request)

    if not escola:
        return queryset.none()

    return queryset.filter(escola=escola)


def aplicar_restricao_escola_pregoes(request, queryset):
    """
    Para usuários Consulta/Escola, mostra apenas pregões que possuem
    quantitativo ou contrato da escola vinculada ao usuário.
    """
    if not usuario_eh_consulta_escola(request):
        return queryset

    escola = escola_vinculada_usuario(request)

    if not escola:
        return queryset.none()

    return queryset.filter(
        models.Q(contratos_gerados__escola=escola)
        | models.Q(quantitativos_escola__escola=escola)
    ).distinct()


def chamadas_permitidas_resultado(request, queryset):
    if not usuario_eh_consulta_escola(request):
        return queryset
    escola = escola_vinculada_usuario(request)
    if not escola or not escola.municipio_id:
        return queryset.none()
    return queryset.filter(municipios__id=escola.municipio_id).distinct()


def usuario_pode_acessar_contrato(request, contrato):
    if not usuario_eh_consulta_escola(request):
        return True

    escola = escola_vinculada_usuario(request)

    if not escola:
        messages.error(
            request,
            "Seu usuário Consulta/Escola não possui escola vinculada. Solicite o vínculo ao administrador.",
        )
        return False

    if contrato.escola_id != escola.id:
        messages.error(
            request,
            "Você não tem permissão para visualizar documentos de outra escola.",
        )
        return False

    return True


def usuario_pode_acessar_pregao_documentos(request, pregao):
    if not usuario_eh_consulta_escola(request):
        return True

    escola = escola_vinculada_usuario(request)

    if not escola:
        messages.error(
            request,
            "Seu usuário Consulta/Escola não possui escola vinculada. Solicite o vínculo ao administrador.",
        )
        return False

    possui_contrato = ContratoGerado.objects.filter(
        pregao=pregao,
        escola=escola,
    ).exists()

    possui_quantitativo = QuantitativoEscola.objects.filter(
        pregao=pregao,
        escola=escola,
    ).exists()

    if not possui_contrato and not possui_quantitativo:
        messages.error(
            request,
            "Você não tem permissão para visualizar documentos deste pregão.",
        )
        return False

    return True


@login_required
def pregoes_finalizados(request):
    pregoes = (
        Pregao.objects.filter(
            status=Pregao.STATUS_FINALIZADO
        )
        .prefetch_related("municipios")
        .order_by("-ano", "-numero")
    )

    pregoes = aplicar_restricao_escola_pregoes(request, pregoes)

    return render(
        request,
        "documentos/pregoes_finalizados.html",
        {
            "pregoes": pregoes,
        },
    )

def selecionar_lances_para_planilha(lances):
    """
    A planilha oficial possui espaço para apenas 10 lances.

    Regra:
    - Até 10 lances: mostra todos.
    - Mais de 10 lances: mostra os 7 primeiros e os 3 últimos.
    """

    lances = list(lances)

    if len(lances) <= 10:
        return lances

    return lances[:7] + lances[-3:]

@login_required
def planilha_lances(request, pregao_id):
    pregao = get_object_or_404(Pregao, id=pregao_id)

    if not usuario_pode_acessar_pregao_documentos(request, pregao):
        return redirect("documentos:pregoes_finalizados")

    itens = (
        PregaoItem.objects.filter(pregao=pregao)
        .select_related("item")
        .order_by("ordem")
    )

    relatorio = []

    # Compatibilidade com benefícios ME/EPP:
    # - benefícios novos normalmente já são registrados também como Lance;
    # - benefícios antigos podem existir apenas em BeneficioMEEPP.nova_oferta.
    # Mantemos um mapa para acrescentar a oferta somente quando ela ainda não
    # estiver no histórico de Lance, evitando duplicidade.
    ofertas_beneficio_me_epp = {
        (beneficio.pregao_item_id, beneficio.fornecedor_id): beneficio.nova_oferta
        for beneficio in BeneficioMEEPP.objects.filter(
            pregao=pregao,
            status=BeneficioMEEPP.STATUS_EXERCIDO,
            nova_oferta__isnull=False,
        )
    }

    for item_pregao in itens:
        linhas_fornecedores = []

        # Itens desertos aparecem mesmo sem propostas iniciais.
        if item_pregao.status == PregaoItem.STATUS_DESERTO:
            linhas_fornecedores.append(
                {
                    "fornecedor": None,
                    "fornecedor_nome": "DESERTO",
                    "marca": "",
                    "preco_inicial": "",
                    "lances": [""] * 10,
                    "tem_lance": False,
                    "status_especial": "DESERTO",
                }
            )

            relatorio.append(
                {
                    "item_pregao": item_pregao,
                    "linhas_fornecedores": linhas_fornecedores,
                }
            )

            continue

        # Itens fracassados aparecem mesmo sem propostas iniciais.
        if item_pregao.status == PregaoItem.STATUS_FRACASSADO:
            linhas_fornecedores.append(
                {
                    "fornecedor": None,
                    "fornecedor_nome": "FRACASSADO",
                    "marca": "",
                    "preco_inicial": "",
                    "lances": [""] * 10,
                    "tem_lance": False,
                    "status_especial": "FRACASSADO",
                }
            )

            relatorio.append(
                {
                    "item_pregao": item_pregao,
                    "linhas_fornecedores": linhas_fornecedores,
                }
            )

            continue

        propostas_do_item = (
            PropostaInicialItem.objects.filter(
                pregao=pregao,
                pregao_item=item_pregao,
            )
            .select_related("fornecedor")
            .order_by("fornecedor__razao_social")
        )

        for proposta in propostas_do_item:
            fornecedor = proposta.fornecedor

            # Se não tiver marca nem preço inicial, não aparece na planilha.
            if not proposta.marca and proposta.preco_inicial is None:
                continue

            lances_fornecedor = list(
                Lance.objects.filter(
                    pregao=pregao,
                    pregao_item=item_pregao,
                    fornecedor=fornecedor,
                )
                .order_by("ordem_lance")
                .values_list("valor_lance", flat=True)
            )

            oferta_beneficio = ofertas_beneficio_me_epp.get(
                (item_pregao.id, fornecedor.id)
            )

            if (
                oferta_beneficio is not None
                and oferta_beneficio not in lances_fornecedor
            ):
                lances_fornecedor.append(oferta_beneficio)

            lances_10 = selecionar_lances_para_planilha(lances_fornecedor)

            while len(lances_10) < 10:
                lances_10.append("")

            tem_lance = any(lances_fornecedor)

            linhas_fornecedores.append(
                {
                    "fornecedor": fornecedor,
                    "fornecedor_nome": fornecedor.razao_social,
                    "marca": proposta.marca,
                    "preco_inicial": proposta.preco_inicial,
                    "lances": lances_10,
                    "tem_lance": tem_lance,
                    "status_especial": "",
                }
            )

        if linhas_fornecedores:
            relatorio.append(
                {
                    "item_pregao": item_pregao,
                    "linhas_fornecedores": linhas_fornecedores,
                }
            )

    return render(
        request,
        "documentos/planilha_lances.html",
        {
            "pregao": pregao,
            "relatorio": relatorio,
        },
    )

@login_required
def fornecedores_vencedores(request, pregao_id):
    pregao = get_object_or_404(Pregao, id=pregao_id)

    if not usuario_pode_acessar_pregao_documentos(request, pregao):
        return redirect("documentos:pregoes_finalizados")

    itens = (
        PregaoItem.objects.filter(pregao=pregao)
        .select_related("item")
        .order_by("ordem")
    )

    resultados = {
        resultado.pregao_item_id: resultado
        for resultado in ResultadoItem.objects.filter(
            pregao=pregao
        ).select_related(
            "primeiro_fornecedor",
            "segundo_fornecedor",
            "terceiro_fornecedor",
        )
    }

    propostas = {
        (proposta.pregao_item_id, proposta.fornecedor_id): proposta
        for proposta in PropostaInicialItem.objects.filter(
            pregao=pregao
        ).select_related("fornecedor", "pregao_item")
    }

    relatorio = []

    for item_pregao in itens:
        resultado = resultados.get(item_pregao.id)

        primeiro = {
            "fornecedor": "",
            "marca": "",
            "preco": "",
        }

        segundo = {
            "fornecedor": "",
            "marca": "",
            "preco": "",
        }

        terceiro = {
            "fornecedor": "",
            "marca": "",
            "preco": "",
        }

        if item_pregao.status == PregaoItem.STATUS_DESERTO:
            primeiro["fornecedor"] = "DESERTO -"
            segundo["fornecedor"] = "DESERTO -"
            terceiro["fornecedor"] = "DESERTO -"

        elif item_pregao.status == PregaoItem.STATUS_FRACASSADO:
            primeiro["fornecedor"] = "FRACASSADO -"
            segundo["fornecedor"] = "FRACASSADO -"
            terceiro["fornecedor"] = "FRACASSADO -"

        elif resultado:
            if resultado.primeiro_fornecedor:
                proposta = propostas.get(
                    (item_pregao.id, resultado.primeiro_fornecedor_id)
                )

                primeiro = {
                    "fornecedor": f"{resultado.primeiro_fornecedor.razao_social} - {resultado.primeiro_fornecedor.cnpj}",
                    "marca": proposta.marca if proposta else "",
                    "preco": resultado.primeiro_valor,
                }

            if resultado.segundo_fornecedor:
                proposta = propostas.get(
                    (item_pregao.id, resultado.segundo_fornecedor_id)
                )

                segundo = {
                    "fornecedor": f"{resultado.segundo_fornecedor.razao_social} - {resultado.segundo_fornecedor.cnpj}",
                    "marca": proposta.marca if proposta else "",
                    "preco": resultado.segundo_valor,
                }
            

            if resultado.terceiro_fornecedor:
                proposta = propostas.get(
                    (item_pregao.id, resultado.terceiro_fornecedor_id)
                )

                terceiro = {
                    "fornecedor": f"{resultado.terceiro_fornecedor.razao_social} - {resultado.terceiro_fornecedor.cnpj}",
                    "marca": proposta.marca if proposta else "",
                    "preco": resultado.terceiro_valor,
                }
            

        relatorio.append(
            {
                "ordem": item_pregao.ordem,
                "item": item_pregao.item,
                "unidade": item_pregao.item.get_unidade_medida_display(),
                "quantidade": item_pregao.quantidade_total,
                "primeiro": primeiro,
                "segundo": segundo,
                "terceiro": terceiro,
            }
        )

    municipios = pregao.municipios.all().order_by("nome")

    return render(
        request,
        "documentos/fornecedores_vencedores.html",
        {
            "pregao": pregao,
            "municipios": municipios,
            "relatorio": relatorio,
        },
    )



def montar_contratos_possiveis_lote(pregao, escola_id=None, fornecedor_id=None, escolher_apenas_primeiro_substituto=True):
    """
    Monta uma lista plana de contratos possíveis para geração em lote.

    Regras:
    - usa a mesma lógica de saldo da Base para Geração de Contratos;
    - considera distratos parciais/totais;
    - por padrão, quando houver 2º e 3º colocados disponíveis por distrato,
      seleciona apenas o primeiro substituto disponível para evitar gerar contratos duplicados.
    """
    if isinstance(escola_id, str) and not escola_id.strip():
        escola_id = None

    if isinstance(fornecedor_id, str) and not fornecedor_id.strip():
        fornecedor_id = None

    escola_id = int(escola_id) if escola_id else None
    fornecedor_id = int(fornecedor_id) if fornecedor_id else None

    itens_pregao = {
        pregao_item.item_id: pregao_item
        for pregao_item in PregaoItem.objects.filter(
            pregao=pregao
        ).select_related("item")
    }

    resultados = {
        resultado.pregao_item_id: resultado
        for resultado in ResultadoItem.objects.filter(
            pregao=pregao,
            primeiro_fornecedor__isnull=False,
        ).select_related(
            "pregao_item",
            "pregao_item__item",
            "primeiro_fornecedor",
            "segundo_fornecedor",
            "terceiro_fornecedor",
        )
    }

    propostas = {
        (proposta.pregao_item_id, proposta.fornecedor_id): proposta
        for proposta in PropostaInicialItem.objects.filter(
            pregao=pregao
        ).select_related("fornecedor", "pregao_item")
    }

    quantitativos_query = QuantitativoEscola.objects.filter(
        pregao=pregao,
        quantidade__gt=0,
    )

    if escola_id:
        quantitativos_query = quantitativos_query.filter(escola_id=escola_id)

    quantitativos_escolas = (
        quantitativos_query
        .select_related(
            "escola",
            "escola__municipio",
            "item",
        )
        .order_by(
            "escola__nome_escola",
            "item__nome_item",
        )
    )

    contratos_dict = {}

    for quantitativo in quantitativos_escolas:
        escola = quantitativo.escola
        item = quantitativo.item
        quantidade_escola = quantitativo.quantidade or Decimal("0")

        item_pregao = itens_pregao.get(item.id)

        if not item_pregao:
            continue

        resultado = resultados.get(item_pregao.id)

        if not resultado or not resultado.primeiro_fornecedor:
            continue

        quantidade_ja_contratada = obter_quantidade_ja_contratada(quantitativo)
        saldo_disponivel = quantidade_escola - quantidade_ja_contratada

        if saldo_disponivel <= 0:
            continue

        quantidade_distratada_primeiro = obter_quantidade_distratada_primeiro_colocado(
            quantitativo,
            resultado.primeiro_fornecedor,
        )
        quantidade_substituta_ja_contratada = obter_quantidade_ja_contratada_substituta(
            quantitativo,
            resultado.primeiro_fornecedor,
        )
        saldo_substituicao_disponivel = quantidade_distratada_primeiro - quantidade_substituta_ja_contratada

        if saldo_substituicao_disponivel < 0:
            saldo_substituicao_disponivel = Decimal("0")

        opcoes_fornecedores = obter_opcoes_fornecedores_para_contrato(
            resultado,
            quantitativo,
        )

        if fornecedor_id:
            opcoes_fornecedores = [
                opcao for opcao in opcoes_fornecedores
                if opcao["fornecedor"].id == fornecedor_id
            ]
        elif escolher_apenas_primeiro_substituto and len(opcoes_fornecedores) > 1:
            # Em contratação por distrato, a lista pode trazer 2º e 3º colocados.
            # Na geração em lote usamos apenas o primeiro substituto disponível,
            # normalmente o 2º colocado, evitando contratar o mesmo saldo duas vezes.
            opcoes_fornecedores = opcoes_fornecedores[:1]

        if not opcoes_fornecedores:
            continue

        for opcao in opcoes_fornecedores:
            fornecedor = opcao["fornecedor"]
            valor_unitario = opcao["valor_unitario"]

            if opcao["contratacao_substituta"]:
                saldo_opcao = min(saldo_disponivel, saldo_substituicao_disponivel)
            else:
                saldo_opcao = saldo_disponivel

            if saldo_opcao <= 0:
                continue

            valor_total_disponivel_item = saldo_opcao * valor_unitario
            proposta = propostas.get((item_pregao.id, fornecedor.id))
            marca = proposta.marca if proposta else ""

            chave = (escola.id, fornecedor.id)

            if chave not in contratos_dict:
                contratos_dict[chave] = {
                    "escola": escola,
                    "fornecedor": fornecedor,
                    "itens": [],
                    "valor_total_contrato": Decimal("0"),
                    "tem_substituicao": False,
                }

            contrato_grupo = contratos_dict[chave]

            if opcao["contratacao_substituta"]:
                contrato_grupo["tem_substituicao"] = True

            contrato_grupo["itens"].append(
                {
                    "quantitativo": quantitativo,
                    "quantitativo_escola_id": quantitativo.id,
                    "ordem": item_pregao.ordem,
                    "item": item,
                    "marca": marca,
                    "unidade": item.get_unidade_medida_display(),
                    "quantidade_contratar": saldo_opcao,
                    "valor_unitario": valor_unitario,
                    "valor_total_item": valor_total_disponivel_item,
                    "posicao_fornecedor": opcao["posicao_rotulo"],
                    "contratacao_substituta": opcao["contratacao_substituta"],
                }
            )

            contrato_grupo["valor_total_contrato"] += valor_total_disponivel_item

    contratos_lote = list(contratos_dict.values())
    contratos_lote.sort(
        key=lambda grupo: (
            grupo["escola"].nome_escola,
            grupo["fornecedor"].razao_social,
        )
    )

    return contratos_lote


def registrar_contrato_lote_item(pregao, escola, fornecedor, itens_para_salvar):
    valor_total_contrato = sum(
        (item["valor_total_item"] for item in itens_para_salvar),
        Decimal("0"),
    )

    numero_sequencial, ano_contrato, numero_contrato = gerar_numero_contrato_por_escola_ano(
        escola,
        pregao.ano,
    )

    contrato = ContratoGerado.objects.create(
        pregao=pregao,
        escola=escola,
        fornecedor=fornecedor,
        numero_contrato=numero_contrato,
        numero_sequencial=numero_sequencial,
        ano_contrato=ano_contrato,
        valor_total=valor_total_contrato,
        status=ContratoGerado.STATUS_GERADO,
    )

    for item in itens_para_salvar:
        ContratoItemGerado.objects.create(
            contrato=contrato,
            quantitativo_escola=item["quantitativo"],
            item=item["item"],
            marca=item["marca"],
            unidade=item["unidade"],
            quantidade_contratada=item["quantidade_contratar"],
            valor_unitario=item["valor_unitario"],
            valor_total=item["valor_total_item"],
        )

    return contrato


def montar_contratos_lote_por_selecao(pregao, post_data, escola_id=None, fornecedor_id=None):
    """
    Monta contratos em lote usando exatamente os itens marcados e as quantidades
    informadas na tela Base para Geração de Contratos.

    Cada item selecionado vem no formato:
    escola_id|fornecedor_id|quantitativo_escola_id
    """
    selecionados = post_data.getlist("lote_item")

    if not selecionados:
        raise ValueError("Selecione pelo menos um item na Base para Geração de Contratos.")

    contratos_possiveis = montar_contratos_possiveis_lote(
        pregao,
        escola_id=escola_id,
        fornecedor_id=fornecedor_id,
        escolher_apenas_primeiro_substituto=False,
    )

    itens_possiveis = {}

    for grupo in contratos_possiveis:
        escola = grupo["escola"]
        fornecedor = grupo["fornecedor"]

        for item in grupo["itens"]:
            chave = (
                str(escola.id),
                str(fornecedor.id),
                str(item["quantitativo_escola_id"]),
            )

            itens_possiveis[chave] = {
                "grupo": grupo,
                "item": item,
            }

    contratos_dict = {}
    erros = []
    quantidade_por_quantitativo = defaultdict(Decimal)
    limite_por_quantitativo = {}

    for valor_selecionado in selecionados:
        partes = str(valor_selecionado or "").split("|")

        if len(partes) != 3:
            erros.append("Um dos itens selecionados possui identificação inválida.")
            continue

        escola_id_item, fornecedor_id_item, quantitativo_id = partes
        chave = (escola_id_item, fornecedor_id_item, quantitativo_id)
        dados = itens_possiveis.get(chave)

        if not dados:
            erros.append("Um dos itens selecionados não possui mais saldo disponível.")
            continue

        grupo_original = dados["grupo"]
        item_original = dados["item"]

        campo_quantidade = f"lote_quantidade_{escola_id_item}_{fornecedor_id_item}_{quantitativo_id}"
        quantidade_texto = (post_data.get(campo_quantidade) or "").strip()

        if not quantidade_texto:
            erros.append(f"Informe a quantidade do item {item_original['item'].nome_item}.")
            continue

        try:
            quantidade = converter_quantidade_contrato(
                quantidade_texto,
                formato_br=post_data.get("formato_quantidade") == "br",
            )
        except InvalidOperation:
            erros.append(f"A quantidade informada para o item {item_original['item'].nome_item} é inválida.")
            continue

        if quantidade <= 0:
            erros.append(f"A quantidade do item {item_original['item'].nome_item} deve ser maior que zero.")
            continue

        saldo_disponivel = item_original["quantidade_contratar"]

        if quantidade > saldo_disponivel:
            erros.append(
                f"A quantidade do item {item_original['item'].nome_item} ultrapassa o saldo disponível. "
                f"Saldo disponível: {formatar_quantidade_contrato_br(saldo_disponivel)}."
            )
            continue

        # Evita que o mesmo saldo seja selecionado para mais de um fornecedor
        # quando houver 2º e 3º colocados disponíveis por distrato.
        quantidade_por_quantitativo[quantitativo_id] += quantidade
        limite_por_quantitativo[quantitativo_id] = max(
            limite_por_quantitativo.get(quantitativo_id, Decimal("0")),
            saldo_disponivel,
        )

        if quantidade_por_quantitativo[quantitativo_id] > limite_por_quantitativo[quantitativo_id]:
            erros.append(
                f"A quantidade total selecionada para o item {item_original['item'].nome_item} "
                "ultrapassa o saldo disponível para contratação."
            )
            continue

        item_ajustado = dict(item_original)
        item_ajustado["quantidade_contratar"] = quantidade
        item_ajustado["valor_total_item"] = quantidade * item_original["valor_unitario"]

        chave_contrato = (grupo_original["escola"].id, grupo_original["fornecedor"].id)

        if chave_contrato not in contratos_dict:
            contratos_dict[chave_contrato] = {
                "escola": grupo_original["escola"],
                "fornecedor": grupo_original["fornecedor"],
                "itens": [],
                "valor_total_contrato": Decimal("0"),
                "tem_substituicao": grupo_original.get("tem_substituicao", False),
            }

        contratos_dict[chave_contrato]["itens"].append(item_ajustado)
        contratos_dict[chave_contrato]["valor_total_contrato"] += item_ajustado["valor_total_item"]

    if erros:
        raise ValueError("\n".join(erros))

    contratos_lote = list(contratos_dict.values())
    contratos_lote.sort(
        key=lambda grupo: (
            grupo["escola"].nome_escola,
            grupo["fornecedor"].razao_social,
        )
    )

    if not contratos_lote:
        raise ValueError("Nenhum item válido foi selecionado para geração em lote.")

    return contratos_lote


@login_required
def contratos_lote(request, pregao_id):
    pregao = get_object_or_404(Pregao, id=pregao_id)

    if usuario_eh_consulta_escola(request):
        messages.error(request, "Seu perfil permite apenas consultar contratos e documentos da escola vinculada.")
        return redirect(f"{reverse('documentos:contratos_gerados')}?pregao={pregao.id}")

    escola_id = request.GET.get("escola") or request.POST.get("escola")
    fornecedor_id = request.GET.get("fornecedor") or request.POST.get("fornecedor")

    municipios_ids = pregao.municipios.values_list("id", flat=True)

    escolas = (
        Escola.objects.filter(
            ativo=True,
            municipio_id__in=municipios_ids,
        )
        .select_related("municipio")
        .order_by("nome_escola")
    )

    fornecedores = pregao.fornecedores.filter(ativo=True).order_by("razao_social")

    if request.method == "POST":
        contratos_gerados = []
        itens_selecionados_tela_base = request.POST.getlist("lote_item")

        try:
            with transaction.atomic():
                if itens_selecionados_tela_base:
                    contratos_possiveis = montar_contratos_lote_por_selecao(
                        pregao,
                        request.POST,
                        escola_id=escola_id,
                        fornecedor_id=fornecedor_id,
                    )

                    for grupo in contratos_possiveis:
                        contrato = registrar_contrato_lote_item(
                            pregao,
                            grupo["escola"],
                            grupo["fornecedor"],
                            grupo["itens"],
                        )
                        contratos_gerados.append(contrato)

                else:
                    # Modo antigo: gera todos os contratos possíveis da tela de lote.
                    # Recalcula contrato por contrato dentro da transação para respeitar
                    # saldos já consumidos durante a própria geração em lote.
                    while True:
                        contratos_possiveis = montar_contratos_possiveis_lote(
                            pregao,
                            escola_id=escola_id,
                            fornecedor_id=fornecedor_id,
                        )

                        if not contratos_possiveis:
                            break

                        grupo = contratos_possiveis[0]
                        contrato = registrar_contrato_lote_item(
                            pregao,
                            grupo["escola"],
                            grupo["fornecedor"],
                            grupo["itens"],
                        )
                        contratos_gerados.append(contrato)

                        # Evita laço infinito em caso de inconsistência inesperada.
                        if len(contratos_gerados) > 500:
                            raise ValueError(
                                "A geração em lote foi interrompida por segurança. Verifique os saldos dos contratos."
                            )
        except ValueError as erro:
            for linha in str(erro).splitlines():
                if linha.strip():
                    messages.error(request, linha.strip())
            return redirect("documentos:contratos_pregao", pregao_id=pregao.id)

        if contratos_gerados:
            messages.success(
                request,
                f"{len(contratos_gerados)} contrato(s) gerado(s) em lote com sucesso.",
            )
            return redirect("documentos:contratos_pregao", pregao_id=pregao.id)

        messages.warning(
            request,
            "Nenhum contrato com saldo disponível foi encontrado para geração em lote.",
        )
        return redirect("documentos:contratos_lote", pregao_id=pregao.id)

    contratos_possiveis = montar_contratos_possiveis_lote(
        pregao,
        escola_id=escola_id,
        fornecedor_id=fornecedor_id,
    )

    total_itens = sum(len(grupo["itens"]) for grupo in contratos_possiveis)
    valor_total = sum(
        (grupo["valor_total_contrato"] for grupo in contratos_possiveis),
        Decimal("0"),
    )

    return render(
        request,
        "documentos/contratos_lote.html",
        {
            "pregao": pregao,
            "escolas": escolas,
            "fornecedores": fornecedores,
            "contratos_possiveis": contratos_possiveis,
            "total_contratos": len(contratos_possiveis),
            "total_itens": total_itens,
            "valor_total": valor_total,
            "filtros": {
                "escola": escola_id,
                "fornecedor": fornecedor_id,
            },
        },
    )

def limpar_nome_arquivo(texto):
    texto = str(texto or "").strip()
    texto = re.sub(r"[\\/:*?\"<>|]+", "-", texto)
    texto = re.sub(r"\s+", " ", texto)
    return texto[:120] or "arquivo"


def nome_arquivo_contrato(contrato, extensao):
    nome = (
        f"Contrato_{contrato.numero_contrato}_{contrato.escola.nome_escola}_{contrato.fornecedor.razao_social}"
    )
    return f"{limpar_nome_arquivo(nome)}.{extensao}"


def filtrar_contratos_para_download_lote(request):
    contratos = (
        ContratoGerado.objects.select_related(
            "pregao",
            "escola",
            "escola__municipio",
            "fornecedor",
        )
        .filter(
            status__in=[
                ContratoGerado.STATUS_GERADO,
                ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
            ]
        )
        .order_by("escola__nome_escola", "numero_sequencial", "fornecedor__razao_social")
    )

    pregao_id = request.GET.get("pregao")
    escola_id = request.GET.get("escola")
    fornecedor_id = request.GET.get("fornecedor")
    status = request.GET.get("status")
    data_inicio = request.GET.get("data_inicio")
    data_fim = request.GET.get("data_fim")

    if pregao_id:
        contratos = contratos.filter(pregao_id=pregao_id)

    if escola_id:
        contratos = contratos.filter(escola_id=escola_id)

    if fornecedor_id:
        contratos = contratos.filter(fornecedor_id=fornecedor_id)

    if status:
        contratos = contratos.filter(status=status)

    if data_inicio:
        contratos = contratos.filter(criado_em__date__gte=data_inicio)

    if data_fim:
        contratos = contratos.filter(criado_em__date__lte=data_fim)

    return contratos


@login_required
def baixar_contratos_lote(request, formato):
    formato = (formato or "").lower()

    if formato not in ["word", "pdf"]:
        messages.error(request, "Formato inválido para download em lote.")
        return redirect("documentos:contratos_gerados")

    contratos = list(filtrar_contratos_para_download_lote(request))

    if not contratos:
        messages.error(
            request,
            "Nenhum contrato ativo ou parcialmente distratado foi encontrado para download em lote.",
        )
        return redirect("documentos:contratos_gerados")

    if formato == "pdf":
        libreoffice = encontrar_libreoffice()

        if not libreoffice:
            messages.error(
                request,
                "LibreOffice não encontrado. Instale o LibreOffice ou verifique se o comando libreoffice/soffice está disponível no PATH.",
            )
            return redirect("documentos:contratos_gerados")

    zip_buffer = BytesIO()

    with ZipFile(zip_buffer, "w", ZIP_DEFLATED) as zip_file:
        with tempfile.TemporaryDirectory() as pasta_temp:
            pasta_temp_path = Path(pasta_temp)

            for contrato in contratos:
                try:
                    documento = montar_documento_contrato_word(contrato)
                except Exception as erro:
                    # Inclui um arquivo de erro no ZIP para o usuário saber qual contrato falhou,
                    # sem interromper todos os demais.
                    pasta_escola = limpar_nome_arquivo(contrato.escola.nome_escola)
                    nome_erro = limpar_nome_arquivo(
                        f"ERRO_Contrato_{contrato.numero_contrato}_{contrato.fornecedor.razao_social}.txt"
                    )
                    zip_file.writestr(
                        f"{pasta_escola}/{nome_erro}",
                        str(erro),
                    )
                    continue

                pasta_escola = limpar_nome_arquivo(contrato.escola.nome_escola)

                if formato == "word":
                    arquivo_saida = BytesIO()
                    documento.save(arquivo_saida)
                    arquivo_saida.seek(0)

                    zip_file.writestr(
                        f"{pasta_escola}/{nome_arquivo_contrato(contrato, 'docx')}",
                        arquivo_saida.getvalue(),
                    )
                else:
                    nome_base = limpar_nome_arquivo(
                        f"Contrato_{contrato.numero_contrato}_{contrato.escola.nome_escola}_{contrato.fornecedor.razao_social}"
                    )
                    caminho_docx = pasta_temp_path / f"{nome_base}.docx"
                    caminho_pdf = pasta_temp_path / f"{nome_base}.pdf"

                    documento.save(caminho_docx)

                    comando = [
                        libreoffice,
                        "--headless",
                        "--convert-to",
                        "pdf",
                        "--outdir",
                        str(pasta_temp_path),
                        str(caminho_docx),
                    ]

                    resultado = subprocess.run(
                        comando,
                        stdout=subprocess.PIPE,
                        stderr=subprocess.PIPE,
                        text=True,
                        timeout=60,
                    )

                    if resultado.returncode != 0 or not caminho_pdf.exists():
                        pasta_escola = limpar_nome_arquivo(contrato.escola.nome_escola)
                        nome_erro = limpar_nome_arquivo(
                            f"ERRO_Contrato_{contrato.numero_contrato}_{contrato.fornecedor.razao_social}.txt"
                        )
                        zip_file.writestr(
                            f"{pasta_escola}/{nome_erro}",
                            resultado.stderr or resultado.stdout or "PDF não gerado pelo LibreOffice.",
                        )
                        continue

                    zip_file.write(
                        caminho_pdf,
                        f"{pasta_escola}/{nome_arquivo_contrato(contrato, 'pdf')}",
                    )

                    try:
                        caminho_docx.unlink(missing_ok=True)
                        caminho_pdf.unlink(missing_ok=True)
                    except TypeError:
                        if caminho_docx.exists():
                            caminho_docx.unlink()
                        if caminho_pdf.exists():
                            caminho_pdf.unlink()

    zip_buffer.seek(0)

    sufixo = "Word" if formato == "word" else "PDF"
    nome_zip = f"Contratos_em_Lote_{sufixo}.zip"

    response = HttpResponse(
        zip_buffer.getvalue(),
        content_type="application/zip",
    )
    response["Content-Disposition"] = f'attachment; filename="{nome_zip}"'

    return response


def formatar_moeda_br(valor):
    if valor is None:
        valor = Decimal("0")

    valor = Decimal(valor)

    texto = f"{valor:,.2f}"
    texto = texto.replace(",", "X").replace(".", ",").replace("X", ".")

    return f"R$ {texto}"


def formatar_numero_br(valor):
    if valor is None:
        return ""

    texto = f"{Decimal(valor):,.3f}"
    texto = texto.replace(",", "X").replace(".", ",").replace("X", ".")

    if texto.endswith(",000"):
        texto = texto[:-4]

    return texto


@login_required
def resultado_final(request, pregao_id):
    pregao = get_object_or_404(Pregao, id=pregao_id)

    if not usuario_pode_acessar_pregao_documentos(request, pregao):
        return redirect("documentos:pregoes_finalizados")

    itens = (
        PregaoItem.objects.filter(pregao=pregao)
        .select_related("item")
        .order_by("ordem")
    )

    resultados = {
        resultado.pregao_item_id: resultado
        for resultado in ResultadoItem.objects.filter(
            pregao=pregao
        ).select_related("primeiro_fornecedor")
    }

    propostas = {
        (proposta.pregao_item_id, proposta.fornecedor_id): proposta
        for proposta in PropostaInicialItem.objects.filter(
            pregao=pregao
        ).select_related("fornecedor", "pregao_item")
    }

    relatorio = []
    valor_total_pregao = Decimal("0")

    for item_pregao in itens:
        resultado = resultados.get(item_pregao.id)

        marca = ""
        fornecedor = ""
        valor_unitario = Decimal("0")
        valor_total = Decimal("0")

        if item_pregao.status == PregaoItem.STATUS_DESERTO:
            fornecedor = "DESERTO -"

        elif item_pregao.status == PregaoItem.STATUS_FRACASSADO:
            fornecedor = "FRACASSADO -"

        elif resultado and resultado.primeiro_fornecedor:
            proposta = propostas.get(
                (item_pregao.id, resultado.primeiro_fornecedor_id)
            )

            marca = proposta.marca if proposta else ""

            fornecedor = (
                f"{resultado.primeiro_fornecedor.razao_social} - "
                f"{resultado.primeiro_fornecedor.cnpj}"
            )

            valor_unitario = resultado.primeiro_valor or Decimal("0")
            valor_total = item_pregao.quantidade_total * valor_unitario

        valor_total_pregao += valor_total

        relatorio.append(
            {
                "ordem": item_pregao.ordem,
                "genero": item_pregao.item.nome_item,
                "unidade": item_pregao.item.get_unidade_medida_display(),
                "quantidade": formatar_numero_br(item_pregao.quantidade_total),
                "marca": marca,
                "fornecedor": fornecedor,
                "valor_unitario": formatar_moeda_br(valor_unitario),
                "valor_total": formatar_moeda_br(valor_total),
                "status": item_pregao.status,
            }
        )

    municipios = pregao.municipios.all().order_by("nome")
    municipios_texto = ", ".join(
        [
            f"{municipio.nome}/{municipio.uf}" if getattr(municipio, "uf", "") else municipio.nome
            for municipio in municipios
        ]
    )

    valor_total_formatado = formatar_moeda_br(valor_total_pregao)

    return render(
        request,
        "documentos/resultado_final.html",
        {
            "pregao": pregao,
            "municipios": municipios,
            "municipios_texto": municipios_texto,
            "relatorio": relatorio,
            "valor_total_pregao": valor_total_formatado,
        },
    )


# ============================================================
# WORD - FORNECEDORES VENCEDORES / RESULTADO FINAL
# ============================================================

def _word_definir_fonte(run, nome="Arial", tamanho=9, negrito=False):
    run.font.name = nome
    run.font.size = Pt(tamanho)
    run.bold = negrito

    # Compatibilidade de fonte no Word/LibreOffice.
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.rFonts
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)

    r_fonts.set(qn("w:ascii"), nome)
    r_fonts.set(qn("w:hAnsi"), nome)
    r_fonts.set(qn("w:eastAsia"), nome)


def _word_aplicar_fonte_paragrafo(paragrafo, nome="Arial", tamanho=9, negrito=False):
    if not paragrafo.runs:
        run = paragrafo.add_run("")
        _word_definir_fonte(run, nome, tamanho, negrito)
        return

    for run in paragrafo.runs:
        _word_definir_fonte(run, nome, tamanho, negrito)


def _word_sombrear_celula(celula, preenchimento):
    tc_pr = celula._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))

    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)

    shd.set(qn("w:fill"), preenchimento)


def _word_margens_celula(celula, top=40, start=55, bottom=40, end=55):
    tc = celula._tc
    tc_pr = tc.get_or_add_tcPr()

    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)

    for margem, valor in (
        ("top", top),
        ("start", start),
        ("bottom", bottom),
        ("end", end),
    ):
        node = tc_mar.find(qn(f"w:{margem}"))
        if node is None:
            node = OxmlElement(f"w:{margem}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(valor))
        node.set(qn("w:type"), "dxa")


def _word_preencher_celula(
    celula,
    texto,
    nome_fonte="Arial",
    tamanho=8,
    negrito=False,
    alinhamento=WD_ALIGN_PARAGRAPH.LEFT,
):
    celula.text = ""

    paragrafo = celula.paragraphs[0]
    paragrafo.alignment = alinhamento
    paragrafo.paragraph_format.space_before = Pt(0)
    paragrafo.paragraph_format.space_after = Pt(0)
    paragrafo.paragraph_format.line_spacing = 1

    run = paragrafo.add_run("" if texto is None else str(texto))
    _word_definir_fonte(run, nome_fonte, tamanho, negrito)

    celula.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    _word_margens_celula(celula)


def _word_configurar_tabela(tabela):
    tabela.alignment = WD_TABLE_ALIGNMENT.CENTER
    tabela.autofit = False

    tbl_pr = tabela._tbl.tblPr
    layout = tbl_pr.first_child_found_in("w:tblLayout")
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        tbl_pr.append(layout)
    layout.set(qn("w:type"), "fixed")


def _word_bordas_tabela(tabela, cor="000000", tamanho="4"):
    tbl = tabela._tbl
    tbl_pr = tbl.tblPr

    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)

    for nome in ("top", "left", "bottom", "right", "insideH", "insideV"):
        borda = borders.find(qn(f"w:{nome}"))
        if borda is None:
            borda = OxmlElement(f"w:{nome}")
            borders.append(borda)

        borda.set(qn("w:val"), "single")
        borda.set(qn("w:sz"), tamanho)
        borda.set(qn("w:space"), "0")
        borda.set(qn("w:color"), cor)


def _word_resposta(documento, nome_arquivo):
    arquivo = BytesIO()
    documento.save(arquivo)
    arquivo.seek(0)

    response = HttpResponse(
        arquivo.getvalue(),
        content_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )
    response["Content-Disposition"] = f'attachment; filename="{nome_arquivo}"'
    return response


def _dados_fornecedores_vencedores_word(pregao):
    itens = (
        PregaoItem.objects.filter(pregao=pregao)
        .select_related("item")
        .order_by("ordem")
    )

    resultados = {
        resultado.pregao_item_id: resultado
        for resultado in ResultadoItem.objects.filter(
            pregao=pregao
        ).select_related(
            "primeiro_fornecedor",
            "segundo_fornecedor",
            "terceiro_fornecedor",
        )
    }

    propostas = {
        (proposta.pregao_item_id, proposta.fornecedor_id): proposta
        for proposta in PropostaInicialItem.objects.filter(
            pregao=pregao
        ).select_related("fornecedor", "pregao_item")
    }

    relatorio = []

    for item_pregao in itens:
        resultado = resultados.get(item_pregao.id)

        primeiro = {"fornecedor": "", "marca": "", "preco": ""}
        segundo = {"fornecedor": "", "marca": "", "preco": ""}
        terceiro = {"fornecedor": "", "marca": "", "preco": ""}

        if item_pregao.status == PregaoItem.STATUS_DESERTO:
            primeiro["fornecedor"] = "DESERTO -"
            segundo["fornecedor"] = "DESERTO -"
            terceiro["fornecedor"] = "DESERTO -"

        elif item_pregao.status == PregaoItem.STATUS_FRACASSADO:
            primeiro["fornecedor"] = "FRACASSADO -"
            segundo["fornecedor"] = "FRACASSADO -"
            terceiro["fornecedor"] = "FRACASSADO -"

        elif resultado:
            if resultado.primeiro_fornecedor:
                proposta = propostas.get(
                    (item_pregao.id, resultado.primeiro_fornecedor_id)
                )
                primeiro = {
                    "fornecedor": (
                        f"{resultado.primeiro_fornecedor.razao_social} - "
                        f"{resultado.primeiro_fornecedor.cnpj}"
                    ),
                    "marca": proposta.marca if proposta else "",
                    "preco": resultado.primeiro_valor,
                }

            if resultado.segundo_fornecedor:
                proposta = propostas.get(
                    (item_pregao.id, resultado.segundo_fornecedor_id)
                )
                segundo = {
                    "fornecedor": (
                        f"{resultado.segundo_fornecedor.razao_social} - "
                        f"{resultado.segundo_fornecedor.cnpj}"
                    ),
                    "marca": proposta.marca if proposta else "",
                    "preco": resultado.segundo_valor,
                }

            if resultado.terceiro_fornecedor:
                proposta = propostas.get(
                    (item_pregao.id, resultado.terceiro_fornecedor_id)
                )
                terceiro = {
                    "fornecedor": (
                        f"{resultado.terceiro_fornecedor.razao_social} - "
                        f"{resultado.terceiro_fornecedor.cnpj}"
                    ),
                    "marca": proposta.marca if proposta else "",
                    "preco": resultado.terceiro_valor,
                }

        relatorio.append(
            {
                "ordem": item_pregao.ordem,
                "item": item_pregao.item,
                "unidade": item_pregao.item.get_unidade_medida_display(),
                "quantidade": item_pregao.quantidade_total,
                "primeiro": primeiro,
                "segundo": segundo,
                "terceiro": terceiro,
            }
        )

    return relatorio


@login_required
def fornecedores_vencedores_word(request, pregao_id):
    pregao = get_object_or_404(Pregao, id=pregao_id)

    if not usuario_pode_acessar_pregao_documentos(request, pregao):
        return redirect("documentos:pregoes_finalizados")

    relatorio = _dados_fornecedores_vencedores_word(pregao)
    municipios = pregao.municipios.all().order_by("nome")

    documento = Document()
    secao = documento.sections[0]
    secao.orientation = WD_ORIENT.LANDSCAPE
    secao.page_width = Cm(29.7)
    secao.page_height = Cm(21)
    secao.top_margin = Cm(0.8)
    secao.bottom_margin = Cm(0.8)
    secao.left_margin = Cm(0.8)
    secao.right_margin = Cm(0.8)

    estilo_normal = documento.styles["Normal"]
    estilo_normal.font.name = "Arial"
    estilo_normal.font.size = Pt(8)

    cabecalho = documento.add_table(rows=2, cols=1)
    _word_configurar_tabela(cabecalho)
    _word_bordas_tabela(cabecalho)

    _word_preencher_celula(
        cabecalho.cell(0, 0),
        "CÂMARA DE NEGÓCIOS DA ALIMENTAÇÃO ESCOLAR DA DIRETORIA REGIONAL DE EDUCAÇÃO",
        tamanho=9,
        negrito=True,
        alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
    )
    _word_preencher_celula(
        cabecalho.cell(1, 0),
        f"FORNECEDORES VENCEDORES - PREGÃO PRESENCIAL Nº {pregao.numero}/{pregao.ano}",
        tamanho=9,
        negrito=True,
        alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
    )

    p = documento.add_paragraph()
    p.paragraph_format.space_after = Pt(2)

    dados = documento.add_table(rows=2, cols=3)
    _word_configurar_tabela(dados)
    _word_bordas_tabela(dados)

    _word_preencher_celula(
        dados.cell(0, 0),
        f"Pregão: {pregao.numero}/{pregao.ano}",
        tamanho=8,
    )
    _word_preencher_celula(
        dados.cell(0, 1),
        f"Data: {pregao.data_pregao.strftime('%d/%m/%Y') if pregao.data_pregao else ''}",
        tamanho=8,
    )
    _word_preencher_celula(
        dados.cell(0, 2),
        f"Pregoeiro: {pregao.nome_pregoeiro or ''}",
        tamanho=8,
    )

    municipios_texto = ", ".join(
        [
            f"{municipio.nome}/{municipio.uf}"
            if getattr(municipio, "uf", "")
            else municipio.nome
            for municipio in municipios
        ]
    )

    celula_municipios = dados.cell(1, 0).merge(dados.cell(1, 2))
    _word_preencher_celula(
        celula_municipios,
        f"Município(s): {municipios_texto or '-'}",
        tamanho=8,
    )

    p = documento.add_paragraph()
    p.paragraph_format.space_after = Pt(2)

    tabela = documento.add_table(rows=2, cols=13)
    _word_configurar_tabela(tabela)
    _word_bordas_tabela(tabela)

    # Cabeçalho principal com mesclas.
    tabela.cell(0, 0).merge(tabela.cell(1, 0))
    tabela.cell(0, 1).merge(tabela.cell(1, 1))
    tabela.cell(0, 2).merge(tabela.cell(1, 2))
    tabela.cell(0, 3).merge(tabela.cell(1, 3))

    tabela.cell(0, 4).merge(tabela.cell(0, 6))
    tabela.cell(0, 7).merge(tabela.cell(0, 9))
    tabela.cell(0, 10).merge(tabela.cell(0, 12))

    cabecalhos_fixos = [
        (0, "Nº"),
        (1, "Gênero Alimentício"),
        (2, "Unid."),
        (3, "Quant."),
    ]

    for coluna, texto in cabecalhos_fixos:
        _word_preencher_celula(
            tabela.cell(0, coluna),
            texto,
            tamanho=7,
            negrito=True,
            alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
        )
        _word_sombrear_celula(tabela.cell(0, coluna), "D9D9D9")

    for coluna, titulo in ((4, "1º vencedor"), (7, "2º vencedor"), (10, "3º vencedor")):
        _word_preencher_celula(
            tabela.cell(0, coluna),
            titulo,
            tamanho=7,
            negrito=True,
            alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
        )
        _word_sombrear_celula(tabela.cell(0, coluna), "CFE2F3")

    subcabecalhos = [
        "Fornecedor", "Marca", "Preço",
        "Fornecedor", "Marca", "Preço",
        "Fornecedor", "Marca", "Preço",
    ]

    for idx, texto in enumerate(subcabecalhos, start=4):
        _word_preencher_celula(
            tabela.cell(1, idx),
            texto,
            tamanho=7,
            negrito=True,
            alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
        )
        _word_sombrear_celula(tabela.cell(1, idx), "D9D9D9")

    larguras_cm = [
        0.8, 3.2, 1.7, 1.5,
        4.0, 1.7, 1.7,
        4.0, 1.7, 1.7,
        4.0, 1.7, 1.7,
    ]

    for row in tabela.rows:
        for idx, cell in enumerate(row.cells):
            try:
                cell.width = Cm(larguras_cm[idx])
            except IndexError:
                pass

    for linha in relatorio:
        row = tabela.add_row().cells

        valores = [
            linha["ordem"],
            linha["item"].nome_item,
            linha["unidade"],
            formatar_numero_br(linha["quantidade"]),
            linha["primeiro"]["fornecedor"],
            linha["primeiro"]["marca"],
            formatar_moeda_br(linha["primeiro"]["preco"]) if linha["primeiro"]["preco"] else "",
            linha["segundo"]["fornecedor"],
            linha["segundo"]["marca"],
            formatar_moeda_br(linha["segundo"]["preco"]) if linha["segundo"]["preco"] else "",
            linha["terceiro"]["fornecedor"],
            linha["terceiro"]["marca"],
            formatar_moeda_br(linha["terceiro"]["preco"]) if linha["terceiro"]["preco"] else "",
        ]

        for idx, valor in enumerate(valores):
            alinhamento = (
                WD_ALIGN_PARAGRAPH.CENTER
                if idx in (0, 2, 3, 5, 6, 8, 9, 11, 12)
                else WD_ALIGN_PARAGRAPH.LEFT
            )
            negrito = idx == 1

            _word_preencher_celula(
                row[idx],
                valor,
                tamanho=7,
                negrito=negrito,
                alinhamento=alinhamento,
            )
            row[idx].width = Cm(larguras_cm[idx])

    documento.add_paragraph()
    assinaturas = documento.add_table(rows=1, cols=2)
    assinaturas.alignment = WD_TABLE_ALIGNMENT.CENTER

    for idx, texto in enumerate(
        [
            f"{pregao.nome_pregoeiro or ''}\nPregoeiro",
            "Responsável / Comissão",
        ]
    ):
        paragrafo = assinaturas.cell(0, idx).paragraphs[0]
        paragrafo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragrafo.paragraph_format.space_before = Pt(24)

        run = paragrafo.add_run("________________________________________\n")
        _word_definir_fonte(run, "Arial", 9)
        run2 = paragrafo.add_run(texto)
        _word_definir_fonte(run2, "Arial", 9)

    return _word_resposta(
        documento,
        f"Fornecedores_Vencedores_Pregao_{pregao.numero}_{pregao.ano}.docx",
    )


def _dados_resultado_final_word(pregao):
    itens = (
        PregaoItem.objects.filter(pregao=pregao)
        .select_related("item")
        .order_by("ordem")
    )

    resultados = {
        resultado.pregao_item_id: resultado
        for resultado in ResultadoItem.objects.filter(
            pregao=pregao
        ).select_related("primeiro_fornecedor")
    }

    propostas = {
        (proposta.pregao_item_id, proposta.fornecedor_id): proposta
        for proposta in PropostaInicialItem.objects.filter(
            pregao=pregao
        ).select_related("fornecedor", "pregao_item")
    }

    relatorio = []
    valor_total_pregao = Decimal("0")

    for item_pregao in itens:
        resultado = resultados.get(item_pregao.id)

        marca = ""
        fornecedor = ""
        valor_unitario = Decimal("0")
        valor_total = Decimal("0")

        if item_pregao.status == PregaoItem.STATUS_DESERTO:
            fornecedor = "DESERTO -"

        elif item_pregao.status == PregaoItem.STATUS_FRACASSADO:
            fornecedor = "FRACASSADO -"

        elif resultado and resultado.primeiro_fornecedor:
            proposta = propostas.get(
                (item_pregao.id, resultado.primeiro_fornecedor_id)
            )

            marca = proposta.marca if proposta else ""
            fornecedor = (
                f"{resultado.primeiro_fornecedor.razao_social} - "
                f"{resultado.primeiro_fornecedor.cnpj}"
            )
            valor_unitario = resultado.primeiro_valor or Decimal("0")
            valor_total = item_pregao.quantidade_total * valor_unitario

        valor_total_pregao += valor_total

        relatorio.append(
            {
                "ordem": item_pregao.ordem,
                "genero": item_pregao.item.nome_item,
                "unidade": item_pregao.item.get_unidade_medida_display(),
                "quantidade": formatar_numero_br(item_pregao.quantidade_total),
                "marca": marca,
                "fornecedor": fornecedor,
                "valor_unitario": formatar_moeda_br(valor_unitario),
                "valor_total": formatar_moeda_br(valor_total),
            }
        )

    return relatorio, valor_total_pregao


@login_required
def resultado_final_word(request, pregao_id):
    pregao = get_object_or_404(Pregao, id=pregao_id)

    if not usuario_pode_acessar_pregao_documentos(request, pregao):
        return redirect("documentos:pregoes_finalizados")

    relatorio, valor_total_pregao = _dados_resultado_final_word(pregao)
    municipios = pregao.municipios.all().order_by("nome")

    municipios_texto = ", ".join(
        [
            f"{municipio.nome}/{municipio.uf}"
            if getattr(municipio, "uf", "")
            else municipio.nome
            for municipio in municipios
        ]
    )

    documento = Document()
    secao = documento.sections[0]
    secao.page_width = Cm(21)
    secao.page_height = Cm(29.7)
    secao.top_margin = Cm(1.2)
    secao.bottom_margin = Cm(1.2)
    secao.left_margin = Cm(1.2)
    secao.right_margin = Cm(1.2)

    estilo_normal = documento.styles["Normal"]
    estilo_normal.font.name = "Times New Roman"
    estilo_normal.font.size = Pt(11)

    titulo = documento.add_paragraph()
    titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    titulo.paragraph_format.space_after = Pt(12)

    run = titulo.add_run("RESULTADO DO PREGÃO PRESENCIAL")
    _word_definir_fonte(run, "Times New Roman", 14, True)

    abertura = documento.add_paragraph()
    abertura.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    abertura.paragraph_format.space_after = Pt(10)
    abertura.paragraph_format.line_spacing = 1.05

    run = abertura.add_run(
        f"RESULTADO DO PREGÃO PRESENCIAL ARP N.º {pregao.numero}/{pregao.ano} "
    )
    _word_definir_fonte(run, "Times New Roman", 11, True)

    texto = "A CÂMARA DE NEGÓCIOS DA ALIMENTAÇÃO ESCOLAR "
    if municipios_texto:
        texto += f"DO(S) MUNICÍPIO(S) DE {municipios_texto}, "

    texto += (
        "torna público para conhecimento dos interessados o Resultado do Certame "
        f"Licitatório do Pregão Presencial ARP de n.º {pregao.numero}/{pregao.ano}, "
        "cujo objeto é Aquisição de Gêneros Alimentícios, para atendimento dos alunos "
        "matriculados nas Unidades Escolares da Rede Pública Estadual "
    )

    if municipios_texto:
        texto += f"no(s) Município(s) de {municipios_texto}, "

    texto += (
        "em observância ao FNDE/PNAE, nos termos do Edital, sendo declarado(s) vencedor(es):"
    )

    run = abertura.add_run(texto)
    _word_definir_fonte(run, "Times New Roman", 11)

    tabela = documento.add_table(rows=1, cols=8)
    _word_configurar_tabela(tabela)
    _word_bordas_tabela(tabela)

    cabecalhos = [
        "Item",
        "Gênero Alimentício",
        "Unid.",
        "Quant.",
        "Marca",
        "Fornecedor",
        "Valor Unit.",
        "Valor Total",
    ]

    larguras_cm = [1.0, 3.4, 2.0, 1.4, 2.0, 4.4, 2.1, 2.1]

    for idx, texto in enumerate(cabecalhos):
        _word_preencher_celula(
            tabela.rows[0].cells[idx],
            texto,
            nome_fonte="Times New Roman",
            tamanho=8,
            negrito=True,
            alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
        )
        _word_sombrear_celula(tabela.rows[0].cells[idx], "BFBFBF")
        tabela.rows[0].cells[idx].width = Cm(larguras_cm[idx])

    for linha in relatorio:
        row = tabela.add_row().cells
        valores = [
            linha["ordem"],
            linha["genero"],
            linha["unidade"],
            linha["quantidade"],
            linha["marca"],
            linha["fornecedor"],
            linha["valor_unitario"],
            linha["valor_total"],
        ]

        for idx, valor in enumerate(valores):
            alinhamento = (
                WD_ALIGN_PARAGRAPH.CENTER
                if idx in (0, 2, 3, 4, 6, 7)
                else WD_ALIGN_PARAGRAPH.LEFT
            )

            _word_preencher_celula(
                row[idx],
                valor,
                nome_fonte="Times New Roman",
                tamanho=8,
                negrito=idx == 1,
                alinhamento=alinhamento,
            )
            row[idx].width = Cm(larguras_cm[idx])

    total_row = tabela.add_row().cells
    total_label = total_row[0].merge(total_row[6])

    _word_preencher_celula(
        total_label,
        "VALOR TOTAL DO PREGÃO",
        nome_fonte="Times New Roman",
        tamanho=9,
        negrito=True,
        alinhamento=WD_ALIGN_PARAGRAPH.LEFT,
    )
    _word_sombrear_celula(total_label, "D9D9D9")

    _word_preencher_celula(
        total_row[7],
        formatar_moeda_br(valor_total_pregao),
        nome_fonte="Times New Roman",
        tamanho=9,
        negrito=True,
        alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
    )
    _word_sombrear_celula(total_row[7], "D9D9D9")

    local_data = documento.add_paragraph()
    local_data.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    local_data.paragraph_format.space_before = Pt(20)

    nomes_municipios = ", ".join([municipio.nome for municipio in municipios])
    data_texto = (
        pregao.data_pregao.strftime("%d/%m/%Y")
        if pregao.data_pregao
        else ""
    )
    run = local_data.add_run(
        f"{nomes_municipios + ', ' if nomes_municipios else ''}{data_texto}"
    )
    _word_definir_fonte(run, "Times New Roman", 11)

    assinatura = documento.add_paragraph()
    assinatura.alignment = WD_ALIGN_PARAGRAPH.CENTER
    assinatura.paragraph_format.space_before = Pt(55)

    run = assinatura.add_run("_______________________________________________\n")
    _word_definir_fonte(run, "Times New Roman", 11)

    run = assinatura.add_run(
        f"{pregao.nome_pregoeiro or ''}\nPregoeiro"
    )
    _word_definir_fonte(run, "Times New Roman", 11)

    return _word_resposta(
        documento,
        f"Resultado_Final_Pregao_{pregao.numero}_{pregao.ano}.docx",
    )




# ============================================================
# ATAS DA SESSÃO - PREGÃO PRESENCIAL
# ============================================================

def caminho_modelo_ata_sessao_pregao(nome_arquivo):
    caminho = (
        Path(settings.BASE_DIR)
        / "templates"
        / "documentos"
        / nome_arquivo
    )

    if not caminho.exists():
        raise FileNotFoundError(
            f"Modelo não encontrado: {caminho}"
        )

    return caminho


def _ata_sessao_documento_fornecedor(fornecedor):
    return (
        (fornecedor.cnpj or "").strip()
        or (fornecedor.cpf_fornecedor_individual or "").strip()
        or "-"
    )


def _ata_sessao_tipo_empresa(fornecedor):
    return "ME / EPP" if fornecedor.fornecedor_me_epp else "Demais"


def _ata_sessao_representante_preferencial(fornecedor):
    """
    No Credenciamento, quando existir procurador cadastrado, os dados
    exibidos no campo Representante vêm do procurador. Caso contrário,
    utiliza o Representante Legal.
    """
    if (fornecedor.procurador or "").strip():
        return {
            "nome": (fornecedor.procurador or "").strip(),
            "cpf": (fornecedor.cpf_procurador or "").strip(),
            "rg": (fornecedor.rg_procurador or "").strip(),
            "orgao": (
                fornecedor.orgao_expedidor_procurador or ""
            ).strip(),
        }

    return {
        "nome": (fornecedor.representante_legal or "").strip(),
        "cpf": (fornecedor.cpf_representante or "").strip(),
        "rg": (fornecedor.rg_representante or "").strip(),
        "orgao": (
            fornecedor.orgao_expedidor_representante or ""
        ).strip(),
    }


def _ata_sessao_identificacao_representante(dados):
    rg = dados.get("rg", "")
    orgao = dados.get("orgao", "")
    cpf = dados.get("cpf", "")

    identidade = ""

    if rg and orgao:
        identidade = f"{rg} - {orgao}"
    else:
        identidade = rg or orgao

    partes = []

    if identidade:
        partes.append(f"RG: {identidade}")

    if cpf:
        partes.append(f"CPF: {cpf}")

    return " | ".join(partes) or "-"


def _ata_sessao_preencher_celula(celula, texto, tamanho=9):
    _word_preencher_celula(
        celula,
        "" if texto is None else str(texto),
        nome_fonte="Times New Roman",
        tamanho=tamanho,
        negrito=False,
        alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
    )


def _ata_sessao_clonar_linha(tabela, linha_xml):
    nova_linha_xml = deepcopy(linha_xml)
    tabela._tbl.append(nova_linha_xml)
    return tabela.rows[-1]


def _ata_sessao_remover_linhas_depois_cabecalho(tabela):
    for linha in list(tabela.rows[1:]):
        tabela._tbl.remove(linha._tr)


def _ata_sessao_fornecedores_credenciamento(pregao):
    vinculos = (
        PregaoFornecedor.objects.filter(pregao=pregao)
        .select_related("fornecedor")
        .order_by(
            "ordem_inicial",
            "fornecedor__razao_social",
        )
    )

    return [vinculo.fornecedor for vinculo in vinculos]


def montar_ata_sessao_credenciamento_pregao(pregao):
    caminho_modelo = caminho_modelo_ata_sessao_pregao(
        "modelo_ata_sessao_credenciamento.docx"
    )
    documento = Document(caminho_modelo)

    fornecedores = _ata_sessao_fornecedores_credenciamento(
        pregao
    )

    if documento.tables:
        tabela = documento.tables[0]

        if len(tabela.rows) < 2:
            raise ValueError(
                "O modelo da Ata de Credenciamento não possui "
                "linha-base para preenchimento."
            )

        linha_modelo = deepcopy(tabela.rows[1]._tr)
        _ata_sessao_remover_linhas_depois_cabecalho(tabela)

        for fornecedor in fornecedores:
            representante = (
                _ata_sessao_representante_preferencial(
                    fornecedor
                )
            )
            linha = _ata_sessao_clonar_linha(
                tabela,
                linha_modelo,
            )

            valores = [
                fornecedor.razao_social,
                _ata_sessao_documento_fornecedor(fornecedor),
                _ata_sessao_tipo_empresa(fornecedor),
                representante["nome"] or "-",
                _ata_sessao_identificacao_representante(
                    representante
                ),
            ]

            for indice, valor in enumerate(valores):
                _ata_sessao_preencher_celula(
                    linha.cells[indice],
                    valor,
                    tamanho=9,
                )

    # O modelo traz um bloco detalhado de fornecedor abaixo da tabela.
    # Preservamos exatamente esse bloco e o repetimos para cada fornecedor.
    paragrafos_modelo = [
        paragrafo
        for paragrafo in documento.paragraphs
        if any(
            marcador in paragrafo.text
            for marcador in [
                "[Razão Social]",
                "[00.000.000/0000-00]",
                "[Endereço Completo]",
                "[Nome Completo]",
                "[000.000.000-00]",
                "[Telefone]",
                "[Banco]",
            ]
        )
    ]

    if paragrafos_modelo:
        nos_modelo = [
            deepcopy(paragrafo._p)
            for paragrafo in paragrafos_modelo
        ]

        primeiro_no = paragrafos_modelo[0]._p
        pai = primeiro_no.getparent()
        indice_insercao = pai.index(primeiro_no)

        for paragrafo in paragrafos_modelo:
            pai.remove(paragrafo._p)

        for fornecedor in fornecedores:
            representante = (
                _ata_sessao_representante_preferencial(
                    fornecedor
                )
            )

            rg = representante["rg"]
            orgao = representante["orgao"]

            if rg and orgao:
                identidade = f"{rg} - {orgao}"
            else:
                identidade = rg or orgao or "-"

            substituicoes = {
                "[Razão Social]": fornecedor.razao_social or "-",
                "[00.000.000/0000-00]": (
                    _ata_sessao_documento_fornecedor(
                        fornecedor
                    )
                ),
                "[Endereço Completo]": (
                    fornecedor.endereco or "-"
                ),
                "[Nome Completo]": (
                    representante["nome"] or "-"
                ),
                "[000.000.000-00]": (
                    representante["cpf"] or "-"
                ),
                "[RG / Órgão Expedidor]": identidade,
                "[Telefone]": fornecedor.telefone or "-",
                "[E-mail]": fornecedor.email or "-",
                "[Banco]": fornecedor.nome_banco or "-",
                "[Agência]": fornecedor.agencia or "-",
                "[Conta Corrente]": (
                    fornecedor.conta_corrente or "-"
                ),
                "[PIX]": fornecedor.pix or "-",
            }

            for no_modelo in nos_modelo:
                novo_no = deepcopy(no_modelo)
                pai.insert(indice_insercao, novo_no)
                indice_insercao += 1

                paragrafo = Paragraph(novo_no, pai)
                substituir_texto_em_paragrafo(
                    paragrafo,
                    substituicoes,
                )

            # Separa visualmente os fornecedores, sem alterar
            # a estrutura dos parágrafos do modelo.
            separador = OxmlElement("w:p")
            pai.insert(indice_insercao, separador)
            indice_insercao += 1

    return documento


def _ata_sessao_dados_adjudicacao(pregao):
    itens = (
        PregaoItem.objects.filter(pregao=pregao)
        .select_related("item")
        .order_by("ordem")
    )

    resultados = {
        resultado.pregao_item_id: resultado
        for resultado in ResultadoItem.objects.filter(
            pregao=pregao
        ).select_related("primeiro_fornecedor")
    }

    propostas = {
        (proposta.pregao_item_id, proposta.fornecedor_id): proposta
        for proposta in PropostaInicialItem.objects.filter(
            pregao=pregao
        ).select_related("fornecedor", "pregao_item")
    }

    linhas = []
    total_geral = Decimal("0.00")

    for item_pregao in itens:
        resultado = resultados.get(item_pregao.id)

        fornecedor_texto = "-"
        marca = "-"
        valor_unitario = None
        valor_total = None

        if item_pregao.status == PregaoItem.STATUS_DESERTO:
            fornecedor_texto = "DESERTO"
        elif item_pregao.status == PregaoItem.STATUS_FRACASSADO:
            fornecedor_texto = "FRACASSADO"
        elif resultado and resultado.primeiro_fornecedor:
            fornecedor = resultado.primeiro_fornecedor
            proposta = propostas.get(
                (item_pregao.id, fornecedor.id)
            )
            marca = proposta.marca if proposta else "-"
            valor_unitario = resultado.primeiro_valor

            fornecedor_texto = (
                f"{fornecedor.razao_social} / "
                f"{_ata_sessao_documento_fornecedor(fornecedor)}"
            )

            if valor_unitario is not None:
                valor_total = (
                    item_pregao.quantidade_total
                    * valor_unitario
                ).quantize(Decimal("0.01"))
                total_geral += valor_total

        linhas.append(
            {
                "item": item_pregao.ordem,
                "produto": item_pregao.item.nome_item,
                "fornecedor": fornecedor_texto,
                "marca": marca,
                "unidade": (
                    item_pregao.item
                    .get_unidade_medida_display()
                ),
                "quantidade": formatar_numero_br(
                    item_pregao.quantidade_total
                ),
                "valor_unitario": (
                    formatar_moeda_br(valor_unitario)
                    if valor_unitario is not None
                    else "-"
                ),
                "valor_total": (
                    formatar_moeda_br(valor_total)
                    if valor_total is not None
                    else "-"
                ),
            }
        )

    return linhas, total_geral


def montar_ata_sessao_adjudicacao_pregao(pregao):
    caminho_modelo = caminho_modelo_ata_sessao_pregao(
        "modelo_ata_sessao_adjudicacao.docx"
    )
    documento = Document(caminho_modelo)

    if not documento.tables:
        raise ValueError(
            "O modelo da Ata da Adjudicação não possui tabela."
        )

    tabela = documento.tables[0]

    if len(tabela.rows) < 4:
        raise ValueError(
            "O modelo da Ata da Adjudicação não possui "
            "as linhas-base esperadas."
        )

    linha_modelo = deepcopy(tabela.rows[1]._tr)
    linha_total_modelo = deepcopy(tabela.rows[-1]._tr)
    _ata_sessao_remover_linhas_depois_cabecalho(tabela)

    linhas, total_geral = _ata_sessao_dados_adjudicacao(
        pregao
    )

    for dados in linhas:
        linha = _ata_sessao_clonar_linha(
            tabela,
            linha_modelo,
        )

        valores = [
            dados["item"],
            dados["produto"],
            dados["fornecedor"],
            dados["marca"],
            dados["unidade"],
            dados["quantidade"],
            dados["valor_unitario"],
            dados["valor_total"],
        ]

        for indice, valor in enumerate(valores):
            _ata_sessao_preencher_celula(
                linha.cells[indice],
                valor,
                tamanho=9,
            )

    linha_total = _ata_sessao_clonar_linha(
        tabela,
        linha_total_modelo,
    )

    # A linha total do modelo possui células mescladas.
    _ata_sessao_preencher_celula(
        linha_total.cells[0],
        "TOTAL:",
        tamanho=10,
    )
    _ata_sessao_preencher_celula(
        linha_total.cells[-1],
        formatar_moeda_br(total_geral),
        tamanho=9,
    )

    return documento


def _ata_sessao_dados_classificacao(pregao):
    itens = (
        PregaoItem.objects.filter(pregao=pregao)
        .select_related("item", "fornecedor_vencedor")
        .order_by("ordem")
    )

    resultados = {
        resultado.pregao_item_id: resultado
        for resultado in ResultadoItem.objects.filter(
            pregao=pregao
        ).select_related(
            "primeiro_fornecedor",
            "segundo_fornecedor",
            "terceiro_fornecedor",
        )
    }

    propostas = {
        (proposta.pregao_item_id, proposta.fornecedor_id): proposta
        for proposta in PropostaInicialItem.objects.filter(
            pregao=pregao
        ).select_related("fornecedor", "pregao_item")
    }

    linhas = []

    for item_pregao in itens:
        unidade = (
            item_pregao.item.get_unidade_medida_display()
        )

        if item_pregao.status == PregaoItem.STATUS_DESERTO:
            linhas.append(
                {
                    "item": item_pregao.ordem,
                    "produto": item_pregao.item.nome_item,
                    "classificacao": "-",
                    "fornecedor": "DESERTO",
                    "status": "DESERTO",
                    "marca": "-",
                    "unidade": unidade,
                    "valor_unitario": "-",
                }
            )
            continue

        if item_pregao.status == PregaoItem.STATUS_FRACASSADO:
            linhas.append(
                {
                    "item": item_pregao.ordem,
                    "produto": item_pregao.item.nome_item,
                    "classificacao": "-",
                    "fornecedor": "FRACASSADO",
                    "status": "FRACASSADO",
                    "marca": "-",
                    "unidade": unidade,
                    "valor_unitario": "-",
                }
            )
            continue

        resultado = resultados.get(item_pregao.id)

        classificados = []

        if resultado:
            classificados = [
                (
                    1,
                    resultado.primeiro_fornecedor,
                    resultado.primeiro_valor,
                    "VENCEDOR",
                ),
                (
                    2,
                    resultado.segundo_fornecedor,
                    resultado.segundo_valor,
                    "CLASSIFICADO",
                ),
                (
                    3,
                    resultado.terceiro_fornecedor,
                    resultado.terceiro_valor,
                    "CLASSIFICADO",
                ),
            ]
        elif item_pregao.fornecedor_vencedor:
            classificados = [
                (
                    1,
                    item_pregao.fornecedor_vencedor,
                    item_pregao.menor_lance,
                    "VENCEDOR",
                )
            ]

        for ordem, fornecedor, valor, status in classificados:
            if not fornecedor:
                continue

            proposta = propostas.get(
                (item_pregao.id, fornecedor.id)
            )

            linhas.append(
                {
                    "item": item_pregao.ordem,
                    "produto": item_pregao.item.nome_item,
                    "classificacao": f"{ordem}º",
                    "fornecedor": (
                        f"{fornecedor.razao_social} / "
                        f"{_ata_sessao_documento_fornecedor(fornecedor)}"
                    ),
                    "status": status,
                    "marca": (
                        proposta.marca
                        if proposta and proposta.marca
                        else "-"
                    ),
                    "unidade": unidade,
                    "valor_unitario": (
                        formatar_moeda_br(valor)
                        if valor is not None
                        else "-"
                    ),
                }
            )

    return linhas


def montar_ata_sessao_lances_classificacao_pregao(pregao):
    caminho_modelo = caminho_modelo_ata_sessao_pregao(
        "modelo_ata_sessao_lances_classificacao.docx"
    )
    documento = Document(caminho_modelo)

    if not documento.tables:
        raise ValueError(
            "O modelo da Ata de Lances e Classificação "
            "não possui tabela."
        )

    tabela = documento.tables[0]

    if len(tabela.rows) < 2:
        raise ValueError(
            "O modelo da Ata de Lances e Classificação "
            "não possui linha-base."
        )

    linha_modelo = deepcopy(tabela.rows[1]._tr)
    _ata_sessao_remover_linhas_depois_cabecalho(tabela)

    linhas = _ata_sessao_dados_classificacao(pregao)

    for dados in linhas:
        linha = _ata_sessao_clonar_linha(
            tabela,
            linha_modelo,
        )

        valores = [
            dados["item"],
            dados["produto"],
            dados["classificacao"],
            dados["fornecedor"],
            dados["status"],
            dados["marca"],
            dados["unidade"],
            dados["valor_unitario"],
        ]

        for indice, valor in enumerate(valores):
            _ata_sessao_preencher_celula(
                linha.cells[indice],
                valor,
                tamanho=9,
            )

    return documento


def _ata_sessao_obter_pregao_finalizado(pregao_id):
    return get_object_or_404(
        Pregao,
        id=pregao_id,
        status=Pregao.STATUS_FINALIZADO,
        tipo_certame=Pregao.TIPO_PREGAO_PRESENCIAL,
    )


@login_required
def gerar_ata_sessao_credenciamento_word(
    request,
    pregao_id,
):
    pregao = _ata_sessao_obter_pregao_finalizado(
        pregao_id
    )

    if not usuario_pode_acessar_pregao_documentos(
        request,
        pregao,
    ):
        return redirect("documentos:pregoes_finalizados")

    try:
        documento = montar_ata_sessao_credenciamento_pregao(
            pregao
        )
        return resposta_download_docx(
            documento,
            f"Ata_Sessao_Credenciamento_"
            f"{pregao.numero}_{pregao.ano}",
        )
    except Exception as erro:
        logger.exception(
            "Erro ao gerar Ata da Sessão - Credenciamento "
            "do pregão %s.",
            pregao.id,
        )
        messages.error(
            request,
            "Não foi possível gerar a Ata da Sessão - "
            f"Credenciamento: {erro}",
        )
        return redirect("documentos:pregoes_finalizados")


@login_required
def gerar_ata_sessao_credenciamento_pdf(
    request,
    pregao_id,
):
    pregao = _ata_sessao_obter_pregao_finalizado(
        pregao_id
    )

    if not usuario_pode_acessar_pregao_documentos(
        request,
        pregao,
    ):
        return redirect("documentos:pregoes_finalizados")

    try:
        documento = montar_ata_sessao_credenciamento_pregao(
            pregao
        )
        return resposta_download_pdf(
            documento,
            f"Ata_Sessao_Credenciamento_"
            f"{pregao.numero}_{pregao.ano}",
        )
    except Exception as erro:
        logger.exception(
            "Erro ao gerar PDF da Ata da Sessão - "
            "Credenciamento do pregão %s.",
            pregao.id,
        )
        messages.error(
            request,
            "Não foi possível gerar a Ata da Sessão - "
            f"Credenciamento em PDF: {erro}",
        )
        return redirect("documentos:pregoes_finalizados")


@login_required
def gerar_ata_sessao_adjudicacao_word(
    request,
    pregao_id,
):
    pregao = _ata_sessao_obter_pregao_finalizado(
        pregao_id
    )

    if not usuario_pode_acessar_pregao_documentos(
        request,
        pregao,
    ):
        return redirect("documentos:pregoes_finalizados")

    try:
        documento = montar_ata_sessao_adjudicacao_pregao(
            pregao
        )
        return resposta_download_docx(
            documento,
            f"Ata_Sessao_Adjudicacao_"
            f"{pregao.numero}_{pregao.ano}",
        )
    except Exception as erro:
        logger.exception(
            "Erro ao gerar Ata da Sessão - Adjudicação "
            "do pregão %s.",
            pregao.id,
        )
        messages.error(
            request,
            "Não foi possível gerar a Ata da Sessão - "
            f"Adjudicação: {erro}",
        )
        return redirect("documentos:pregoes_finalizados")


@login_required
def gerar_ata_sessao_adjudicacao_pdf(
    request,
    pregao_id,
):
    pregao = _ata_sessao_obter_pregao_finalizado(
        pregao_id
    )

    if not usuario_pode_acessar_pregao_documentos(
        request,
        pregao,
    ):
        return redirect("documentos:pregoes_finalizados")

    try:
        documento = montar_ata_sessao_adjudicacao_pregao(
            pregao
        )
        return resposta_download_pdf(
            documento,
            f"Ata_Sessao_Adjudicacao_"
            f"{pregao.numero}_{pregao.ano}",
        )
    except Exception as erro:
        logger.exception(
            "Erro ao gerar PDF da Ata da Sessão - "
            "Adjudicação do pregão %s.",
            pregao.id,
        )
        messages.error(
            request,
            "Não foi possível gerar a Ata da Sessão - "
            f"Adjudicação em PDF: {erro}",
        )
        return redirect("documentos:pregoes_finalizados")


@login_required
def gerar_ata_sessao_lances_classificacao_word(
    request,
    pregao_id,
):
    pregao = _ata_sessao_obter_pregao_finalizado(
        pregao_id
    )

    if not usuario_pode_acessar_pregao_documentos(
        request,
        pregao,
    ):
        return redirect("documentos:pregoes_finalizados")

    try:
        documento = (
            montar_ata_sessao_lances_classificacao_pregao(
                pregao
            )
        )
        return resposta_download_docx(
            documento,
            f"Ata_Sessao_Lances_Classificacao_"
            f"{pregao.numero}_{pregao.ano}",
        )
    except Exception as erro:
        logger.exception(
            "Erro ao gerar Ata da Sessão - Lances e "
            "Classificação do pregão %s.",
            pregao.id,
        )
        messages.error(
            request,
            "Não foi possível gerar a Ata da Sessão - "
            f"Lances e Classificação: {erro}",
        )
        return redirect("documentos:pregoes_finalizados")


@login_required
def gerar_ata_sessao_lances_classificacao_pdf(
    request,
    pregao_id,
):
    pregao = _ata_sessao_obter_pregao_finalizado(
        pregao_id
    )

    if not usuario_pode_acessar_pregao_documentos(
        request,
        pregao,
    ):
        return redirect("documentos:pregoes_finalizados")

    try:
        documento = (
            montar_ata_sessao_lances_classificacao_pregao(
                pregao
            )
        )
        return resposta_download_pdf(
            documento,
            f"Ata_Sessao_Lances_Classificacao_"
            f"{pregao.numero}_{pregao.ano}",
        )
    except Exception as erro:
        logger.exception(
            "Erro ao gerar PDF da Ata da Sessão - Lances e "
            "Classificação do pregão %s.",
            pregao.id,
        )
        messages.error(
            request,
            "Não foi possível gerar a Ata da Sessão - "
            f"Lances e Classificação em PDF: {erro}",
        )
        return redirect("documentos:pregoes_finalizados")



# ============================================================
# ATA DE REGISTRO DE PREÇOS
# ============================================================

def caminho_modelo_ata_registro_precos():
    """
    Localiza o modelo Word da Ata de Registro de Preços.
    """
    pasta_modelos = Path(settings.BASE_DIR) / "templates" / "documentos"

    candidatos = [
        pasta_modelos / "modelo_ata_registro_precos.docx",
        pasta_modelos / "MODELO ATA DE REGISTRO DE PREÇOS.docx",
        pasta_modelos / "MODELO ATA DE REGISTRO DE PRECOS.docx",
    ]

    for caminho in candidatos:
        if caminho.exists():
            return caminho

    return candidatos[0]


def _ata_texto_municipios(pregao):
    municipios = list(pregao.municipios.all().order_by("nome"))

    if not municipios:
        return ""

    return ", ".join(municipio.nome for municipio in municipios)


def _ata_identidade_representante(fornecedor):
    rg = (fornecedor.rg_representante or "").strip()
    orgao = (fornecedor.orgao_expedidor_representante or "").strip()

    if rg and orgao:
        return f"{rg} - {orgao}"

    return rg or orgao


def _ata_documento_fornecedor(fornecedor):
    return (
        fornecedor.cnpj
        or fornecedor.cpf_fornecedor_individual
        or ""
    )


def _ata_preencher_tabela_fornecedor(tabela, fornecedor):
    substituicoes = {
        "NOME DA EMPRESA": fornecedor.razao_social or "",
        "CNPJ": _ata_documento_fornecedor(fornecedor),
        "ENDEREÇO COMPLETO": fornecedor.endereco or "",
        "NOME REPRESENTANTE": fornecedor.representante_legal or "",
        "CPF DO REPRESENTANTE": fornecedor.cpf_representante or "",
        "RG DO REPRESENTANTE": _ata_identidade_representante(fornecedor),
        "TELEFONE DA EMPRESA": fornecedor.telefone or "",
    }

    # No modelo, a primeira coluna contém os rótulos e a segunda os valores.
    # Preenche somente as células de valores, preservando "CNPJ:", "ENDEREÇO:" etc.
    for linha in tabela.rows:
        celulas = linha.cells
        celulas_preencher = celulas[1:] if len(celulas) >= 2 else celulas

        for celula in celulas_preencher:
            for paragrafo in celula.paragraphs:
                substituir_texto_em_paragrafo(paragrafo, substituicoes)


def _ata_repetir_tabela_fornecedores(documento, pregao):
    """
    Usa a primeira tabela do modelo como bloco-base do fornecedor e
    repete uma tabela abaixo da outra para todos os fornecedores ativos
    vinculados ao pregão.
    """
    fornecedores = [
        vinculo.fornecedor
        for vinculo in (
            PregaoFornecedor.objects.filter(
                pregao=pregao,
                ativo_no_pregao=True,
            )
            .select_related("fornecedor")
            .order_by("ordem_inicial", "fornecedor__razao_social")
        )
    ]

    if not documento.tables:
        raise ValueError(
            "O modelo da Ata de Registro de Preços não possui a tabela-base dos fornecedores."
        )

    tabela_modelo = documento.tables[0]
    elemento_modelo = deepcopy(tabela_modelo._tbl)

    if not fornecedores:
        # Mantém o bloco do modelo vazio caso não exista fornecedor.
        return

    # Preenche a tabela original com o primeiro fornecedor.
    _ata_preencher_tabela_fornecedor(tabela_modelo, fornecedores[0])

    ultimo_elemento = tabela_modelo._tbl

    # Insere as demais cópias logo abaixo da anterior.
    for fornecedor in fornecedores[1:]:
        separador = OxmlElement("w:p")
        ultimo_elemento.addnext(separador)

        novo_elemento = deepcopy(elemento_modelo)
        separador.addnext(novo_elemento)

        # Encontra a nova tabela pelo XML inserido.
        nova_tabela = None
        for tabela in documento.tables:
            if tabela._tbl is novo_elemento:
                nova_tabela = tabela
                break

        # python-docx pode reconstruir wrappers; cria um wrapper simples
        # localizando pelo elemento quando necessário.
        if nova_tabela is None:
            from docx.table import Table
            nova_tabela = Table(novo_elemento, tabela_modelo._parent)

        _ata_preencher_tabela_fornecedor(nova_tabela, fornecedor)
        ultimo_elemento = novo_elemento


def _ata_inserir_tabela_resultado_final(documento, pregao):
    placeholder = "{{TABELA DO RESULTADO FINAL DO PREGÃO}}"
    paragrafo = encontrar_paragrafo_placeholder(documento, placeholder)

    if not paragrafo:
        raise ValueError(
            "Não foi encontrado no modelo o marcador da Tabela do Resultado Final do Pregão."
        )

    relatorio, valor_total_pregao = _dados_resultado_final_word(pregao)

    # Remove o texto do marcador, preservando a posição.
    substituir_texto_em_paragrafo(paragrafo, {placeholder: ""})

    tabela = documento.add_table(rows=1, cols=8)

    try:
        tabela.style = "Table Grid"
    except KeyError:
        pass

    tabela.alignment = WD_TABLE_ALIGNMENT.CENTER
    aplicar_bordas_tabela(tabela)

    cabecalhos = [
        "Item",
        "Gênero Alimentício",
        "Unid.",
        "Quant.",
        "Marca",
        "Fornecedor",
        "Valor Unit.",
        "Valor Total",
    ]

    larguras = [
        600,
        1900,
        1000,
        850,
        1100,
        2500,
        1100,
        1100,
    ]

    for indice, titulo in enumerate(cabecalhos):
        celula = tabela.rows[0].cells[indice]
        celula.text = titulo
        definir_largura_coluna(celula, larguras[indice])
        formatar_celula_tabela(
            celula,
            negrito=True,
            fundo="BFBFBF",
            alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
            tamanho_fonte=8,
        )

    for linha in relatorio:
        row = tabela.add_row().cells

        valores = [
            linha["ordem"],
            linha["genero"],
            linha["unidade"],
            linha["quantidade"],
            linha["marca"],
            linha["fornecedor"],
            linha["valor_unitario"],
            linha["valor_total"],
        ]

        for indice, valor in enumerate(valores):
            celula = row[indice]
            celula.text = str(valor or "")
            definir_largura_coluna(celula, larguras[indice])

            if indice in [1, 5]:
                alinhamento = WD_ALIGN_PARAGRAPH.LEFT
            else:
                alinhamento = WD_ALIGN_PARAGRAPH.CENTER

            formatar_celula_tabela(
                celula,
                negrito=(indice == 1),
                alinhamento=alinhamento,
                tamanho_fonte=8,
            )

    # Linha de total, igual ao Resultado Final.
    row_total = tabela.add_row().cells
    celula_total = row_total[0].merge(row_total[6])
    celula_total.text = "VALOR TOTAL DO PREGÃO"
    formatar_celula_tabela(
        celula_total,
        negrito=True,
        fundo="D9D9D9",
        alinhamento=WD_ALIGN_PARAGRAPH.LEFT,
        tamanho_fonte=8,
    )

    row_total[7].text = formatar_moeda_br(valor_total_pregao)
    formatar_celula_tabela(
        row_total[7],
        negrito=True,
        fundo="D9D9D9",
        alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
        tamanho_fonte=8,
    )

    # A tabela deve ocupar exatamente a posição do marcador.
    paragrafo._p.addnext(tabela._tbl)


def montar_ata_registro_precos_word(pregao):
    caminho_modelo = caminho_modelo_ata_registro_precos()

    if not caminho_modelo.exists():
        raise FileNotFoundError(
            "Modelo da Ata de Registro de Preços não encontrado em "
            f"{caminho_modelo}."
        )

    documento = Document(caminho_modelo)

    municipios_texto = _ata_texto_municipios(pregao)
    municipio_principal = municipios_texto or pregao.local_pregao or ""

    # Estes três campos serão adicionados no cadastro de certames na próxima etapa.
    # O getattr permite que esta rotina já passe a preenchê-los automaticamente
    # assim que os campos forem criados com estes nomes.
    nome_ordenador = (
        getattr(pregao, "nome_ordenador_despesas", "")
        or "________________________________"
    )
    rg_ordenador = (
        getattr(pregao, "rg_ordenador_despesas", "")
        or "________________"
    )
    cpf_ordenador = (
        getattr(pregao, "cpf_ordenador_despesas", "")
        or "________________"
    )

    data_pregao_texto = (
        pregao.data_pregao.strftime("%d/%m/%Y")
        if pregao.data_pregao
        else ""
    )

    data_extenso = (
        data_por_extenso(pregao.data_pregao)
        if pregao.data_pregao
        else ""
    )

    substituicoes = {
        "{{NÚMERO DO PREGÃO}}": str(pregao.numero or ""),
        "{{ANO DO PREGÃO}}": str(pregao.ano or ""),
        "{{NÚMERO PROCESSO DO PREGÃO}}": pregao.numero_processo or "",
        "{{NOME ORDENADOR DESPESAS}}": nome_ordenador,
        "{{RG ORDENADOR DESPESAS}}": rg_ordenador,
        "{{CPF ORDENADOR DESPESAS}}": cpf_ordenador,
        "{{DATA DO PREGÃO}}": data_pregao_texto,
        "{{MUNICÍPIO PREGÃO}}": municipio_principal,
        "{{DATA POR EXTENSO}}": data_extenso,
    }

    substituir_placeholders_documento(documento, substituicoes)

    # No modelo original o texto inicial possui "Sinop" fixo.
    # Mantemos o texto do modelo quando o certame for de Sinop e,
    # para outros municípios, adequamos somente essas menções.
    if municipio_principal and municipio_principal.strip().lower() != "sinop":
        for paragrafo in documento.paragraphs:
            if "ALIMENTAÇÃO ESCOLAR DO MUNICÍPIO DE SINOP" in paragrafo.text:
                substituir_texto_em_paragrafo(
                    paragrafo,
                    {
                        "ALIMENTAÇÃO ESCOLAR DO MUNICÍPIO DE SINOP":
                            f"ALIMENTAÇÃO ESCOLAR DO(S) MUNICÍPIO(S) DE {municipio_principal.upper()}",
                    },
                )

            if "sede em Sinop" in paragrafo.text:
                substituir_texto_em_paragrafo(
                    paragrafo,
                    {"sede em Sinop": f"sede em {municipio_principal}"},
                )

    _ata_repetir_tabela_fornecedores(documento, pregao)
    _ata_inserir_tabela_resultado_final(documento, pregao)

    return documento


def nome_arquivo_ata_registro_precos(pregao, extensao):
    numero = str(pregao.numero or "").replace("/", "-").replace("\\", "-")
    return f"Ata_Registro_de_Precos_Pregao_{numero}_{pregao.ano}.{extensao}"


@login_required
def gerar_ata_registro_precos_word(request, pregao_id):
    pregao = get_object_or_404(
        Pregao,
        id=pregao_id,
        status=Pregao.STATUS_FINALIZADO,
        tipo_certame=Pregao.TIPO_PREGAO_PRESENCIAL,
    )

    if not usuario_pode_acessar_pregao_documentos(request, pregao):
        return redirect("documentos:pregoes_finalizados")

    try:
        documento = montar_ata_registro_precos_word(pregao)
    except Exception as erro:
        messages.error(
            request,
            f"Não foi possível gerar a Ata de Registro de Preços em Word: {erro}",
        )
        return redirect("documentos:pregoes_finalizados")

    arquivo = BytesIO()
    documento.save(arquivo)
    arquivo.seek(0)

    response = HttpResponse(
        arquivo.getvalue(),
        content_type=(
            "application/vnd.openxmlformats-officedocument."
            "wordprocessingml.document"
        ),
    )
    response["Content-Disposition"] = (
        f'attachment; filename="{nome_arquivo_ata_registro_precos(pregao, "docx")}"'
    )

    return response


@login_required
def gerar_ata_registro_precos_pdf(request, pregao_id):
    pregao = get_object_or_404(
        Pregao,
        id=pregao_id,
        status=Pregao.STATUS_FINALIZADO,
        tipo_certame=Pregao.TIPO_PREGAO_PRESENCIAL,
    )

    if not usuario_pode_acessar_pregao_documentos(request, pregao):
        return redirect("documentos:pregoes_finalizados")

    libreoffice = encontrar_libreoffice()

    if not libreoffice:
        messages.error(
            request,
            "LibreOffice não encontrado. Verifique a instalação/configuração "
            "do LibreOffice no servidor.",
        )
        return redirect("documentos:pregoes_finalizados")

    try:
        documento = montar_ata_registro_precos_word(pregao)
    except Exception as erro:
        messages.error(
            request,
            f"Não foi possível montar a Ata de Registro de Preços para PDF: {erro}",
        )
        return redirect("documentos:pregoes_finalizados")

    nome_docx = nome_arquivo_ata_registro_precos(pregao, "docx")
    nome_pdf = nome_arquivo_ata_registro_precos(pregao, "pdf")

    with tempfile.TemporaryDirectory() as pasta_temp:
        pasta_temp_path = Path(pasta_temp)

        caminho_docx = pasta_temp_path / nome_docx
        caminho_pdf = pasta_temp_path / nome_pdf

        documento.save(caminho_docx)

        comando = [
            libreoffice,
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            str(pasta_temp_path),
            str(caminho_docx),
        ]

        try:
            resultado = subprocess.run(
                comando,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                timeout=90,
            )
        except subprocess.TimeoutExpired:
            messages.error(
                request,
                "O LibreOffice demorou muito para converter a Ata em PDF.",
            )
            return redirect("documentos:pregoes_finalizados")

        if resultado.returncode != 0:
            messages.error(
                request,
                "Erro ao converter a Ata para PDF pelo LibreOffice: "
                f"{resultado.stderr or resultado.stdout}",
            )
            return redirect("documentos:pregoes_finalizados")

        if not caminho_pdf.exists():
            arquivos_pdf = list(pasta_temp_path.glob("*.pdf"))

            if arquivos_pdf:
                caminho_pdf = arquivos_pdf[0]
            else:
                messages.error(
                    request,
                    "O LibreOffice não gerou o PDF esperado da Ata.",
                )
                return redirect("documentos:pregoes_finalizados")

        response = HttpResponse(
            caminho_pdf.read_bytes(),
            content_type="application/pdf",
        )
        response["Content-Disposition"] = (
            f'attachment; filename="{nome_pdf}"'
        )

        return response



# ============================================================
# EXTRATO DE CONTRATO - UM DOCUMENTO POR CERTAME
# ============================================================


def caminho_modelo_extrato_contrato():
    """
    Localiza o novo modelo Word do Extrato dos Contratos do Pregão Presencial.
    """
    pasta_modelos = Path(settings.BASE_DIR) / "templates" / "documentos"

    candidatos = [
        pasta_modelos / "modelo_extrato_contratos_pregao.docx",
        pasta_modelos / "modelo_extrato_contrato.docx",
        pasta_modelos / "EXTRATO DOS CONTRATOS pregão.docx",
        pasta_modelos / "EXTRATO DOS CONTRATOS pregao.docx",
    ]

    for caminho in candidatos:
        if caminho.exists():
            return caminho

    return candidatos[0]




def _remover_realce_documento(documento):
    """
    Remove marca-texto/realce dos placeholders do modelo após o preenchimento.
    O modelo do Despacho usa realce amarelo para identificar campos editáveis,
    mas o documento final deve sair limpo.
    """
    def limpar_paragrafo(paragrafo):
        for run in paragrafo.runs:
            run.font.highlight_color = None

    for paragrafo in documento.paragraphs:
        limpar_paragrafo(paragrafo)

    for tabela in documento.tables:
        for linha in tabela.rows:
            for celula in linha.cells:
                for paragrafo in celula.paragraphs:
                    limpar_paragrafo(paragrafo)

    for secao in documento.sections:
        for paragrafo in secao.header.paragraphs:
            limpar_paragrafo(paragrafo)
        for paragrafo in secao.footer.paragraphs:
            limpar_paragrafo(paragrafo)


def caminho_modelo_despacho_homologacao_pregao():
    """
    Localiza o novo modelo Word do Despacho de Adjudicação e Homologação
    do Pregão Presencial.
    """
    pasta_modelos = Path(settings.BASE_DIR) / "templates" / "documentos"

    candidatos = [
        pasta_modelos / "modelo_despacho_homologacao_pregao.docx",
        pasta_modelos / "DESPACHO DE HOMOLOGAÇÃO PREGÃO.docx",
        pasta_modelos / "DESPACHO DE HOMOLOGACAO PREGAO.docx",
    ]

    for caminho in candidatos:
        if caminho.exists():
            return caminho

    return candidatos[0]


def _data_um_ano_depois(data):
    """
    Retorna a mesma data no ano seguinte.
    Trata 29/02 usando 28/02 quando o ano seguinte não for bissexto.
    """
    if not data:
        return None

    try:
        return data.replace(year=data.year + 1)
    except ValueError:
        return data.replace(year=data.year + 1, day=28)


def _remover_paragrafos_intervalo(documento, inicio, fim_exclusivo):
    """
    Remove parágrafos top-level do documento pelo intervalo de índices atual.
    Remove de trás para frente para não invalidar os índices.
    """
    paragrafos = list(documento.paragraphs)

    for indice in range(fim_exclusivo - 1, inicio - 1, -1):
        _extrato_remover_paragrafo(paragrafos[indice])


def _indice_paragrafo(documento, predicado):
    for indice, paragrafo in enumerate(documento.paragraphs):
        if predicado(paragrafo.text or ""):
            return indice

    return None


def _extrato_rotulo_lista(indice):
    """
    Retorna a, b, c ... z, aa, ab...
    Recebe índice começando em zero.
    """
    numero = int(indice) + 1
    partes = []

    while numero > 0:
        numero, resto = divmod(numero - 1, 26)
        partes.append(chr(ord("a") + resto))

    return "".join(reversed(partes))


def _extrato_remover_paragrafo(paragrafo):
    elemento = paragrafo._element
    pai = elemento.getparent()

    if pai is not None:
        pai.remove(elemento)


def _extrato_remover_numeracao_paragrafo(paragrafo):
    p_pr = paragrafo._p.get_or_add_pPr()
    num_pr = p_pr.numPr

    if num_pr is not None:
        p_pr.remove(num_pr)


def _extrato_documento_fornecedor(fornecedor):
    return (
        fornecedor.cnpj
        or getattr(fornecedor, "cpf_fornecedor_individual", "")
        or ""
    )


def _extrato_valor_sem_cifrao(valor):
    texto = formatar_moeda_br(valor)

    if texto.startswith("R$ "):
        return texto[3:]

    if texto.startswith("R$"):
        return texto[2:].strip()

    return texto


def _extrato_municipios_certame(pregao):
    municipios = list(pregao.municipios.all().order_by("nome", "uf"))

    if not municipios:
        raise ValueError("Este certame não possui municípios vinculados.")

    return municipios


def _extrato_texto_municipios_certame(pregao):
    municipios = _extrato_municipios_certame(pregao)
    nomes = [
        f"{municipio.nome}/{municipio.uf}" if municipio.uf else municipio.nome
        for municipio in municipios
    ]

    if len(nomes) == 1:
        return nomes[0]

    if len(nomes) == 2:
        return f"{nomes[0]} e {nomes[1]}"

    return ", ".join(nomes[:-1]) + f" e {nomes[-1]}"


def _extrato_abrangencia_municipios_certame(pregao):
    municipios = _extrato_municipios_certame(pregao)
    texto_municipios = _extrato_texto_municipios_certame(pregao)

    if len(municipios) == 1:
        return f"do município de {texto_municipios}"

    return f"dos municípios de {texto_municipios}"


def _extrato_contratos_certame(pregao):
    """
    Retorna os contratos vigentes de todas as escolas dos municípios vinculados
    ao certame, produzindo um único Extrato de Contrato por certame.

    Contratos cancelados e totalmente distratados não integram o extrato.
    Contratos parcialmente distratados continuam sendo contratos vigentes
    e, por isso, permanecem no documento com o valor registrado no contrato.
    """
    municipios = _extrato_municipios_certame(pregao)

    return list(
        ContratoGerado.objects.filter(
            pregao=pregao,
            escola__municipio__in=municipios,
            status__in=[
                ContratoGerado.STATUS_GERADO,
                ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
            ],
        )
        .select_related(
            "escola",
            "escola__municipio",
            "fornecedor",
        )
        .order_by(
            "escola__municipio__nome",
            "escola__nome_escola",
            "fornecedor__razao_social",
            "numero_sequencial",
            "id",
        )
    )


def _extrato_agrupar_dados(pregao):
    contratos = _extrato_contratos_certame(pregao)

    if not contratos:
        raise ValueError(
            "Não existem contratos gerados para as escolas deste certame."
        )

    escolas_dict = {}
    fornecedores_dict = {}
    valor_total_geral = Decimal("0")

    for contrato in contratos:
        valor = contrato.valor_total or Decimal("0")
        escola = contrato.escola
        fornecedor = contrato.fornecedor

        valor_total_geral += valor

        if escola.id not in escolas_dict:
            escolas_dict[escola.id] = {
                "escola": escola,
                "fornecedores": {},
            }

        fornecedores_escola = escolas_dict[escola.id]["fornecedores"]

        if fornecedor.id not in fornecedores_escola:
            fornecedores_escola[fornecedor.id] = {
                "fornecedor": fornecedor,
                "valor_total": Decimal("0"),
            }

        fornecedores_escola[fornecedor.id]["valor_total"] += valor

        if fornecedor.id not in fornecedores_dict:
            fornecedores_dict[fornecedor.id] = {
                "fornecedor": fornecedor,
                "valor_total": Decimal("0"),
            }

        fornecedores_dict[fornecedor.id]["valor_total"] += valor

    escolas = []

    for grupo in escolas_dict.values():
        fornecedores = sorted(
            grupo["fornecedores"].values(),
            key=lambda item: (item["fornecedor"].razao_social or "").casefold(),
        )

        escolas.append(
            {
                "escola": grupo["escola"],
                "fornecedores": fornecedores,
            }
        )

    escolas.sort(
        key=lambda item: (
            (item["escola"].municipio.nome or "").casefold()
            if item["escola"].municipio else "",
            (item["escola"].nome_escola or "").casefold(),
        )
    )

    fornecedores = sorted(
        fornecedores_dict.values(),
        key=lambda item: (item["fornecedor"].razao_social or "").casefold(),
    )

    return {
        "contratos": contratos,
        "escolas": escolas,
        "fornecedores": fornecedores,
        "valor_total_geral": valor_total_geral,
    }


def _extrato_encontrar_paragrafo(documento, predicado):
    for paragrafo in documento.paragraphs:
        if predicado(paragrafo.text):
            return paragrafo

    return None




def _extrato_inserir_blocos_escolas(documento, escolas):
    """
    Substitui todos os blocos-exemplo Contratante/Contratada do novo modelo
    por um bloco real para cada escola com contratos vigentes.
    """
    paragrafos_originais = list(documento.paragraphs)

    indice_inicio = next(
        (
            indice
            for indice, paragrafo in enumerate(paragrafos_originais)
            if "{{NOME DA ESCOLA}}" in (paragrafo.text or "")
        ),
        None,
    )
    indice_fim = next(
        (
            indice
            for indice, paragrafo in enumerate(paragrafos_originais)
            if (paragrafo.text or "").strip().startswith(
                "IDENTIFICAÇÃO DOS FORNECEDORES"
            )
        ),
        None,
    )

    if indice_inicio is None or indice_fim is None or indice_inicio >= indice_fim:
        raise ValueError(
            "O novo modelo do Extrato de Contratos não possui o bloco-base "
            "Contratante/Contratada esperado."
        )

    bloco_modelo = paragrafos_originais[indice_inicio:indice_fim]
    paragrafo_contratante = bloco_modelo[0]

    paragrafo_contratada = next(
        (
            paragrafo
            for paragrafo in bloco_modelo
            if (paragrafo.text or "").strip().startswith("Contratada")
        ),
        None,
    )
    paragrafo_fornecedor = next(
        (
            paragrafo
            for paragrafo in bloco_modelo
            if (
                "{{NOME DO FORNECEDOR}}" in (paragrafo.text or "")
                and "{{VALOR TOTAL CONTRATOS}}" in (paragrafo.text or "")
            )
        ),
        None,
    )

    if paragrafo_contratada is None or paragrafo_fornecedor is None:
        raise ValueError(
            "O novo modelo do Extrato de Contratos não possui as linhas-base "
            "de Contratada/Fornecedor esperadas."
        )

    modelo_contratante = deepcopy(paragrafo_contratante._p)
    modelo_contratada = deepcopy(paragrafo_contratada._p)
    modelo_fornecedor = deepcopy(paragrafo_fornecedor._p)

    ancora = paragrafo_contratante._p

    for grupo_escola in escolas:
        escola = grupo_escola["escola"]

        elemento = deepcopy(modelo_contratante)
        ancora.addprevious(elemento)
        novo_contratante = Paragraph(elemento, paragrafo_contratante._parent)
        substituir_texto_em_paragrafo(
            novo_contratante,
            {"{{NOME DA ESCOLA}}": escola.nome_escola or ""},
        )

        elemento = deepcopy(modelo_contratada)
        ancora.addprevious(elemento)

        for item_fornecedor in grupo_escola["fornecedores"]:
            fornecedor = item_fornecedor["fornecedor"]
            valor_total = item_fornecedor["valor_total"]

            elemento = deepcopy(modelo_fornecedor)
            ancora.addprevious(elemento)
            novo_fornecedor = Paragraph(
                elemento,
                paragrafo_fornecedor._parent,
            )
            _extrato_remover_numeracao_paragrafo(novo_fornecedor)
            novo_fornecedor.text = (
                f"{fornecedor.razao_social}. Valor contratado: "
                f"{formatar_moeda_br(valor_total)}."
            )

        ancora.addprevious(OxmlElement("w:p"))

    # Remove exatamente os parágrafos originais usados como exemplos.
    for paragrafo in bloco_modelo:
        _extrato_remover_paragrafo(paragrafo)



def _extrato_inserir_fornecedores_consolidados(documento, fornecedores):
    """
    Preenche a seção IDENTIFICAÇÃO DOS FORNECEDORES E VALORES CONTRATADOS
    do novo modelo, removendo todas as linhas de exemplo.
    """
    paragrafos = list(documento.paragraphs)
    indice_titulo = next(
        (
            indice
            for indice, paragrafo in enumerate(paragrafos)
            if (paragrafo.text or "").strip().startswith(
                "IDENTIFICAÇÃO DOS FORNECEDORES"
            )
        ),
        None,
    )
    indice_total = next(
        (
            indice
            for indice, paragrafo in enumerate(paragrafos)
            if (paragrafo.text or "").strip().startswith(
                "VALOR TOTAL DOS CONTRATOS"
            )
        ),
        None,
    )

    if indice_titulo is None or indice_total is None or indice_titulo >= indice_total:
        raise ValueError(
            "O novo modelo do Extrato de Contratos não possui a seção "
            "de identificação dos fornecedores esperada."
        )

    candidatos = [
        paragrafo
        for paragrafo in paragrafos[indice_titulo + 1:indice_total]
        if "{{NOME DO FORNECEDOR}}" in (paragrafo.text or "")
    ]

    if not candidatos:
        raise ValueError(
            "O novo modelo do Extrato de Contratos não possui a linha-base "
            "da relação consolidada de fornecedores."
        )

    paragrafo_modelo = candidatos[0]
    modelo_xml = deepcopy(paragrafo_modelo._p)
    ancora = paragrafo_modelo._p

    for indice, item_fornecedor in enumerate(fornecedores, start=1):
        fornecedor = item_fornecedor["fornecedor"]
        valor_total = item_fornecedor["valor_total"]

        elemento = deepcopy(modelo_xml)
        ancora.addprevious(elemento)
        paragrafo = Paragraph(elemento, paragrafo_modelo._parent)
        _extrato_remover_numeracao_paragrafo(paragrafo)

        paragrafo.text = (
            f"{indice}. {fornecedor.razao_social} – CNPJ nº "
            f"{_extrato_documento_fornecedor(fornecedor)} – "
            f"Valor contratado: {formatar_moeda_br(valor_total)} "
            f"({valor_por_extenso(valor_total)})."
        )

    for paragrafo in candidatos:
        _extrato_remover_paragrafo(paragrafo)



def montar_extrato_contrato_word(pregao):
    caminho_modelo = caminho_modelo_extrato_contrato()

    if not caminho_modelo.exists():
        raise FileNotFoundError(
            "Modelo do Extrato dos Contratos do Pregão não encontrado. "
            f"Salve o arquivo em {caminho_modelo}."
        )

    _extrato_municipios_certame(pregao)
    dados = _extrato_agrupar_dados(pregao)

    nome_ordenador = (pregao.nome_ordenador_despesas or "").strip()

    if not nome_ordenador:
        raise ValueError(
            "Cadastre o Nome do Ordenador de Despesas neste certame "
            "antes de gerar o Extrato dos Contratos."
        )

    documento = Document(caminho_modelo)

    _extrato_inserir_blocos_escolas(
        documento,
        dados["escolas"],
    )
    _extrato_inserir_fornecedores_consolidados(
        documento,
        dados["fornecedores"],
    )

    data_atual = timezone.localdate()

    substituicoes = {
        "{{NUMERO DO PREGÃO}}": str(pregao.numero or ""),
        "{{ANO DO PREGÃO}}": str(pregao.ano or ""),
        "{{MUNICÍPIOS DO PREGÃO}}": _extrato_texto_municipios_certame(pregao),
        "{{VALOR TOTAL CONTRATOS}}": _extrato_valor_sem_cifrao(
            dados["valor_total_geral"]
        ),
        "{{VALOR TOTAL CONTRATOS POR EXTENSO}}":
            valor_por_extenso(dados["valor_total_geral"]),
        "{{data atual por extenso}}": data_por_extenso(data_atual),
        "{{NOME ORDENADOR DESPESAS}}": nome_ordenador,
    }

    substituir_placeholders_documento(documento, substituicoes)

    placeholders_pendentes = encontrar_placeholders_pendentes_documento(
        documento
    )

    if placeholders_pendentes:
        raise ValueError(
            "O Extrato dos Contratos ainda possui campos não preenchidos: "
            + ", ".join(placeholders_pendentes)
            + "."
        )

    _remover_realce_documento(documento)

    return documento


def _extrato_nome_base(pregao):
    return f"Extrato_Contrato_Pregao_{pregao.numero}_{pregao.ano}"


@login_required
def gerar_extrato_contrato_word(request, pregao_id, municipio_id=None):
    pregao = get_object_or_404(
        Pregao,
        id=pregao_id,
        status=Pregao.STATUS_FINALIZADO,
        tipo_certame=Pregao.TIPO_PREGAO_PRESENCIAL,
    )

    if not usuario_pode_acessar_pregao_documentos(request, pregao):
        return redirect("documentos:pregoes_finalizados")

    try:
        documento = montar_extrato_contrato_word(pregao)
        return resposta_download_docx(
            documento,
            _extrato_nome_base(pregao),
        )
    except Exception as erro:
        logger.exception(
            "Erro ao gerar Extrato de Contrato Word - pregão %s",
            pregao_id,
        )
        messages.error(
            request,
            f"Não foi possível gerar o Extrato de Contrato em Word: {erro}",
        )
        return redirect("documentos:pregoes_finalizados")


@login_required
def gerar_extrato_contrato_pdf(request, pregao_id, municipio_id=None):
    pregao = get_object_or_404(
        Pregao,
        id=pregao_id,
        status=Pregao.STATUS_FINALIZADO,
        tipo_certame=Pregao.TIPO_PREGAO_PRESENCIAL,
    )

    if not usuario_pode_acessar_pregao_documentos(request, pregao):
        return redirect("documentos:pregoes_finalizados")

    try:
        documento = montar_extrato_contrato_word(pregao)
        return resposta_download_pdf(
            documento,
            _extrato_nome_base(pregao),
        )
    except Exception as erro:
        logger.exception(
            "Erro ao gerar Extrato de Contrato PDF - pregão %s",
            pregao_id,
        )
        messages.error(
            request,
            f"Não foi possível gerar o Extrato de Contrato em PDF: {erro}",
        )
        return redirect("documentos:pregoes_finalizados")



# ============================================================
# DESPACHO DE ADJUDICAÇÃO E HOMOLOGAÇÃO - PREGÃO PRESENCIAL
# ============================================================

def montar_despacho_homologacao_pregao_word(pregao):
    caminho_modelo = caminho_modelo_despacho_homologacao_pregao()

    if not caminho_modelo.exists():
        raise FileNotFoundError(
            "Modelo do Despacho de Homologação do Pregão não encontrado. "
            f"Salve o arquivo em {caminho_modelo}."
        )

    numero_processo = (getattr(pregao, "numero_processo", "") or "").strip()
    nome_ordenador = (pregao.nome_ordenador_despesas or "").strip()
    cpf_ordenador = (pregao.cpf_ordenador_despesas or "").strip()

    if not numero_processo:
        raise ValueError(
            "Cadastre o Número do Processo neste certame antes de gerar "
            "o Despacho de Homologação."
        )

    if not nome_ordenador or not cpf_ordenador:
        raise ValueError(
            "Cadastre Nome e CPF do Ordenador de Despesas neste certame "
            "antes de gerar o Despacho de Homologação."
        )

    documento = Document(caminho_modelo)
    data_atual = timezone.localdate()

    substituicoes = {
        "[número do certame]": str(pregao.numero or ""),
        "[ano do certame]": str(pregao.ano or ""),
        "[Número do processo]": numero_processo,
        "[Municípios do Certame]": _extrato_texto_municipios_certame(pregao),
        "[data atual por extenso]": data_por_extenso(data_atual),
        "[Ordenador de Despesas]": nome_ordenador,
        "[CPF do Ordenador]": cpf_ordenador,
    }

    substituir_placeholders_documento(documento, substituicoes)

    # Validação dos marcadores em colchetes próprios deste modelo.
    pendentes = set()
    padrao = re.compile(
        r"\[(?:número do certame|ano do certame|Número do processo|"
        r"Municípios do Certame|data atual por extenso|"
        r"Ordenador de Despesas|CPF do Ordenador)\]"
    )

    for paragrafo in documento.paragraphs:
        pendentes.update(padrao.findall(paragrafo.text or ""))

    if pendentes:
        raise ValueError(
            "O Despacho de Homologação ainda possui campos não preenchidos: "
            + ", ".join(sorted(pendentes))
            + "."
        )

    _remover_realce_documento(documento)

    return documento


def _despacho_homologacao_pregao_nome_base(pregao):
    return (
        f"Despacho_Adjudicacao_Homologacao_Pregao_"
        f"{pregao.numero}_{pregao.ano}"
    )


@login_required
def gerar_despacho_homologacao_pregao_word(request, pregao_id):
    pregao = get_object_or_404(
        Pregao,
        id=pregao_id,
        status=Pregao.STATUS_FINALIZADO,
        tipo_certame=Pregao.TIPO_PREGAO_PRESENCIAL,
    )

    if not usuario_pode_acessar_pregao_documentos(request, pregao):
        return redirect("documentos:pregoes_finalizados")

    try:
        documento = montar_despacho_homologacao_pregao_word(pregao)
        return resposta_download_docx(
            documento,
            _despacho_homologacao_pregao_nome_base(pregao),
        )
    except Exception as erro:
        logger.exception(
            "Erro ao gerar Despacho de Homologação Word - pregão %s",
            pregao_id,
        )
        messages.error(
            request,
            f"Não foi possível gerar o Despacho de Homologação em Word: {erro}",
        )
        return redirect("documentos:pregoes_finalizados")


@login_required
def gerar_despacho_homologacao_pregao_pdf(request, pregao_id):
    pregao = get_object_or_404(
        Pregao,
        id=pregao_id,
        status=Pregao.STATUS_FINALIZADO,
        tipo_certame=Pregao.TIPO_PREGAO_PRESENCIAL,
    )

    if not usuario_pode_acessar_pregao_documentos(request, pregao):
        return redirect("documentos:pregoes_finalizados")

    try:
        documento = montar_despacho_homologacao_pregao_word(pregao)
        return resposta_download_pdf(
            documento,
            _despacho_homologacao_pregao_nome_base(pregao),
        )
    except Exception as erro:
        logger.exception(
            "Erro ao gerar Despacho de Homologação PDF - pregão %s",
            pregao_id,
        )
        messages.error(
            request,
            f"Não foi possível gerar o Despacho de Homologação em PDF: {erro}",
        )
        return redirect("documentos:pregoes_finalizados")


# ============================================================
# EXTRATO DE HOMOLOGAÇÃO - UM DOCUMENTO POR CERTAME
# ============================================================


def caminho_modelo_extrato_homologacao():
    """
    Localiza o novo modelo Word do Extrato de Homologação do Pregão Presencial.
    """
    pasta_modelos = Path(settings.BASE_DIR) / "templates" / "documentos"

    candidatos = [
        pasta_modelos / "modelo_extrato_homologacao_pregao.docx",
        pasta_modelos / "EXTRATO DE HOMOLOGAÇÃO DO PREGÃO PRESENCIAL.docx",
        pasta_modelos / "EXTRATO DE HOMOLOGACAO DO PREGAO PRESENCIAL.docx",
    ]

    for caminho in candidatos:
        if caminho.exists():
            return caminho

    return candidatos[0]


def _homologacao_substituir_preservando_runs(paragrafo, chave, valor):
    """
    Substitui uma ocorrência mesmo quando o Word dividiu o marcador em
    vários runs, preservando a formatação dos demais trechos do parágrafo.
    """
    valor = str(valor or "")
    texto_completo = "".join(run.text for run in paragrafo.runs)
    inicio = texto_completo.find(chave)

    if inicio < 0:
        return False

    fim = inicio + len(chave)

    posicao = 0
    run_inicio = None
    run_fim = None
    offset_inicio = 0
    offset_fim = 0

    for indice, run in enumerate(paragrafo.runs):
        proxima = posicao + len(run.text)

        if run_inicio is None and inicio < proxima:
            run_inicio = indice
            offset_inicio = inicio - posicao

        if run_inicio is not None and fim <= proxima:
            run_fim = indice
            offset_fim = fim - posicao
            break

        posicao = proxima

    if run_inicio is None or run_fim is None:
        return False

    runs = paragrafo.runs
    prefixo = runs[run_inicio].text[:offset_inicio]
    sufixo = runs[run_fim].text[offset_fim:]

    if run_inicio == run_fim:
        runs[run_inicio].text = prefixo + valor + sufixo
    else:
        runs[run_inicio].text = prefixo + valor

        for indice in range(run_inicio + 1, run_fim):
            runs[indice].text = ""

        runs[run_fim].text = sufixo

    return True


def _homologacao_texto_municipios(pregao):
    """
    Retorna os municípios do certame em formato de texto:
    Sinop/MT, Sorriso/MT e Lucas do Rio Verde/MT.
    """
    municipios = list(
        pregao.municipios.all().order_by("nome")
    )

    if not municipios:
        raise ValueError(
            "Este certame não possui municípios vinculados."
        )

    nomes = [
        f"{municipio.nome}/{municipio.uf}"
        for municipio in municipios
    ]

    if len(nomes) == 1:
        return nomes[0]

    if len(nomes) == 2:
        return f"{nomes[0]} e {nomes[1]}"

    return ", ".join(nomes[:-1]) + f" e {nomes[-1]}"


def _homologacao_dados_certame(pregao):
    """
    Consolida o valor homologado dos vencedores usando a MESMA base
    utilizada pelo Resultado Final do Pregão.

    Regra:
    - quantidade = PregaoItem.quantidade_total;
    - valor unitário = ResultadoItem.primeiro_valor;
    - valor do item = quantidade_total x primeiro_valor;
    - os valores são consolidados por fornecedor vencedor.

    Dessa forma, o Extrato de Homologação permanece coerente com o
    Resultado Final e não depende de uma nova soma dos quantitativos
    distribuídos por escola.
    """
    resultados = (
        ResultadoItem.objects.filter(
            pregao=pregao,
            status_resultado=ResultadoItem.STATUS_ADJUDICADO,
            primeiro_fornecedor__isnull=False,
            primeiro_valor__isnull=False,
        )
        .select_related(
            "pregao_item",
            "pregao_item__item",
            "primeiro_fornecedor",
        )
        .order_by("pregao_item__ordem")
    )

    fornecedores = {}
    valor_total_certame = Decimal("0")

    for resultado in resultados:
        item_pregao = resultado.pregao_item

        if not item_pregao:
            continue

        quantidade_certame = (
            item_pregao.quantidade_total
            or Decimal("0")
        )

        if quantidade_certame <= 0:
            continue

        valor_unitario = (
            resultado.primeiro_valor
            or Decimal("0")
        )

        valor_adjudicado = (
            quantidade_certame * valor_unitario
        )

        fornecedor = resultado.primeiro_fornecedor

        if fornecedor.id not in fornecedores:
            fornecedores[fornecedor.id] = {
                "fornecedor": fornecedor,
                "valor_total": Decimal("0"),
            }

        fornecedores[fornecedor.id]["valor_total"] += valor_adjudicado
        valor_total_certame += valor_adjudicado

    lista_fornecedores = sorted(
        fornecedores.values(),
        key=lambda item: (
            item["fornecedor"].razao_social or ""
        ).casefold(),
    )

    if not lista_fornecedores:
        raise ValueError(
            "Não foram encontrados fornecedores adjudicados com quantitativo "
            "para este certame."
        )

    return {
        "fornecedores": lista_fornecedores,
        "valor_total": valor_total_certame,
    }


def _homologacao_lista_resumida_fornecedores(fornecedores):
    partes = []

    for indice, item in enumerate(fornecedores):
        fornecedor = item["fornecedor"]
        valor_total = item["valor_total"]

        partes.append(
            f"{_extrato_rotulo_lista(indice)}) "
            f"{fornecedor.razao_social}, {formatar_moeda_br(valor_total)}"
        )

    # O modelo já possui o ponto final logo após o bloco dos vencedores.
    # Por isso, não acrescentamos ";" após o último fornecedor.
    return "; ".join(partes)



def _homologacao_inserir_fornecedores_resumidos(documento, fornecedores):
    """
    Preenche o bloco FORNECEDORES HOMOLOGADOS E VALORES do novo modelo.
    """
    paragrafos = list(documento.paragraphs)

    indice_titulo = next(
        (
            indice
            for indice, paragrafo in enumerate(paragrafos)
            if (paragrafo.text or "").strip().startswith(
                "FORNECEDORES HOMOLOGADOS E VALORES"
            )
        ),
        None,
    )
    indice_fim = next(
        (
            indice
            for indice, paragrafo in enumerate(paragrafos)
            if (paragrafo.text or "").strip().startswith(
                "EXTRATO DA ATA DE REGISTRO DE PREÇOS"
            )
        ),
        None,
    )

    if indice_titulo is None or indice_fim is None or indice_titulo >= indice_fim:
        raise ValueError(
            "O novo modelo do Extrato de Homologação não possui o bloco "
            "FORNECEDORES HOMOLOGADOS E VALORES esperado."
        )

    candidatos = [
        paragrafo
        for paragrafo in paragrafos[indice_titulo + 1:indice_fim]
        if (
            "{{NOME DO FORNECEDOR}}" in (paragrafo.text or "")
            and "{{VALOR TOTAL DO FORNECEDOR}}" in (paragrafo.text or "")
        )
    ]

    if not candidatos:
        raise ValueError(
            "O novo modelo do Extrato de Homologação não possui a linha-base "
            "dos fornecedores homologados."
        )

    paragrafo_modelo = candidatos[0]
    modelo_xml = deepcopy(paragrafo_modelo._p)
    ancora = paragrafo_modelo._p

    for indice, item in enumerate(fornecedores):
        fornecedor = item["fornecedor"]
        valor_total = item["valor_total"]

        elemento = deepcopy(modelo_xml)
        ancora.addprevious(elemento)
        paragrafo = Paragraph(elemento, paragrafo_modelo._parent)
        _extrato_remover_numeracao_paragrafo(paragrafo)
        paragrafo.text = (
            f"{_extrato_rotulo_lista(indice)}) "
            f"{fornecedor.razao_social} – "
            f"{formatar_moeda_br(valor_total)};"
        )

    for paragrafo in candidatos:
        _extrato_remover_paragrafo(paragrafo)



def _homologacao_inserir_fornecedores_detalhados(documento, fornecedores):
    """
    Preenche o bloco IDENTIFICAÇÃO COMPLETA DOS FORNECEDORES do novo modelo.
    """
    paragrafos = list(documento.paragraphs)

    indice_titulo = next(
        (
            indice
            for indice, paragrafo in enumerate(paragrafos)
            if (paragrafo.text or "").strip().startswith(
                "IDENTIFICAÇÃO COMPLETA DOS FORNECEDORES"
            )
        ),
        None,
    )

    if indice_titulo is None:
        raise ValueError(
            "O novo modelo do Extrato de Homologação não possui a seção "
            "IDENTIFICAÇÃO COMPLETA DOS FORNECEDORES."
        )

    candidatos = [
        paragrafo
        for paragrafo in paragrafos[indice_titulo + 1:]
        if (
            "{{NOME DO FORNECEDOR}}" in (paragrafo.text or "")
            and "{{CNPJ DO FORNECEDOR}}" in (paragrafo.text or "")
        )
    ]

    if not candidatos:
        raise ValueError(
            "O novo modelo do Extrato de Homologação não possui a linha-base "
            "da identificação completa dos fornecedores."
        )

    paragrafo_modelo = candidatos[0]
    modelo_xml = deepcopy(paragrafo_modelo._p)
    ancora = paragrafo_modelo._p

    for indice, item in enumerate(fornecedores):
        fornecedor = item["fornecedor"]
        valor_total = item["valor_total"]

        elemento = deepcopy(modelo_xml)
        ancora.addprevious(elemento)
        paragrafo = Paragraph(elemento, paragrafo_modelo._parent)
        _extrato_remover_numeracao_paragrafo(paragrafo)
        paragrafo.text = (
            f"{_extrato_rotulo_lista(indice)}) "
            f"{fornecedor.razao_social}, CNPJ nº "
            f"{_extrato_documento_fornecedor(fornecedor)}, "
            f"valor registrado de {formatar_moeda_br(valor_total)} "
            f"({valor_por_extenso(valor_total)});"
        )

    for paragrafo in candidatos:
        _extrato_remover_paragrafo(paragrafo)



def montar_extrato_homologacao_word(pregao):
    caminho_modelo = caminho_modelo_extrato_homologacao()

    if not caminho_modelo.exists():
        raise FileNotFoundError(
            "Modelo do Extrato de Homologação do Pregão não encontrado. "
            f"Salve o arquivo em {caminho_modelo}."
        )

    nome_ordenador = (pregao.nome_ordenador_despesas or "").strip()
    cpf_ordenador = (pregao.cpf_ordenador_despesas or "").strip()

    if not nome_ordenador or not cpf_ordenador:
        raise ValueError(
            "Cadastre Nome e CPF do Ordenador de Despesas neste certame "
            "antes de gerar o Extrato de Homologação."
        )

    if not pregao.data_pregao:
        raise ValueError(
            "Cadastre a Data do Pregão antes de gerar o Extrato de Homologação."
        )

    dados = _homologacao_dados_certame(pregao)
    fornecedores = dados["fornecedores"]
    valor_total = dados["valor_total"]
    texto_municipios = _homologacao_texto_municipios(pregao)

    documento = Document(caminho_modelo)

    _homologacao_inserir_fornecedores_resumidos(
        documento,
        fornecedores,
    )
    _homologacao_inserir_fornecedores_detalhados(
        documento,
        fornecedores,
    )

    data_certame = pregao.data_pregao
    data_fim_vigencia = _data_um_ano_depois(data_certame)
    data_atual = timezone.localdate()

    # Corrige a ausência de espaço do próprio modelo em dois pontos,
    # preservando o texto oficial fornecido.
    substituicoes = {
        "{{NUMERO DO PREGÃO}}": str(pregao.numero or ""),
        "{{ANO DO PREGÃO}}": str(pregao.ano or ""),
        "{{MUNICÍPIOS DO PREGÃO}}": texto_municipios,
        "{{DATA DO CERTAME}}": data_certame.strftime("%d/%m/%Y"),
        "{{DOZE MESES APÓS A DATA DO CERTAME}}":
            data_fim_vigencia.strftime("%d/%m/%Y") + " ",
        "{{VALOR TOTAL DO PREGÃO}}": _extrato_valor_sem_cifrao(
            valor_total
        ),
        "{{VALOR TOTAL DO PREGÃO POR EXTENSO}}":
            valor_por_extenso(valor_total),
        "{{data atual por extenso}}": data_por_extenso(data_atual),
        "{{NOME ORDENADOR DESPESAS}}": nome_ordenador,
        "{{CPF ORDENADOR DESPESAS}}": cpf_ordenador,
    }

    substituir_placeholders_documento(
        documento,
        substituicoes,
    )

    # O modelo contém "assinada em{{DATA...}}" sem espaço.
    for paragrafo in documento.paragraphs:
        if "foi assinada em" in (paragrafo.text or ""):
            texto = paragrafo.text.replace(
                "assinada em" + data_certame.strftime("%d/%m/%Y"),
                "assinada em " + data_certame.strftime("%d/%m/%Y"),
            )
            if texto != paragrafo.text:
                substituir_texto_em_paragrafo(
                    paragrafo,
                    {paragrafo.text: texto},
                )

    placeholders_pendentes = encontrar_placeholders_pendentes_documento(
        documento
    )

    if placeholders_pendentes:
        raise ValueError(
            "O Extrato de Homologação ainda possui campos não preenchidos: "
            + ", ".join(placeholders_pendentes)
            + "."
        )

    _remover_realce_documento(documento)

    return documento


def _homologacao_nome_base(pregao):
    return (
        f"Extrato_Homologacao_Pregao_{pregao.numero}_{pregao.ano}"
    )


@login_required
def gerar_extrato_homologacao_word(request, pregao_id):
    pregao = get_object_or_404(
        Pregao,
        id=pregao_id,
        status=Pregao.STATUS_FINALIZADO,
        tipo_certame=Pregao.TIPO_PREGAO_PRESENCIAL,
    )

    if not usuario_pode_acessar_pregao_documentos(request, pregao):
        return redirect("documentos:pregoes_finalizados")

    try:
        documento = montar_extrato_homologacao_word(pregao)
        return resposta_download_docx(
            documento,
            _homologacao_nome_base(pregao),
        )
    except Exception as erro:
        logger.exception(
            "Erro ao gerar Extrato de Homologação Word - pregão %s",
            pregao_id,
        )
        messages.error(
            request,
            f"Não foi possível gerar o Extrato de Homologação em Word: {erro}",
        )
        return redirect("documentos:pregoes_finalizados")


@login_required
def gerar_extrato_homologacao_pdf(request, pregao_id):
    pregao = get_object_or_404(
        Pregao,
        id=pregao_id,
        status=Pregao.STATUS_FINALIZADO,
        tipo_certame=Pregao.TIPO_PREGAO_PRESENCIAL,
    )

    if not usuario_pode_acessar_pregao_documentos(request, pregao):
        return redirect("documentos:pregoes_finalizados")

    try:
        documento = montar_extrato_homologacao_word(pregao)
        return resposta_download_pdf(
            documento,
            _homologacao_nome_base(pregao),
        )
    except Exception as erro:
        logger.exception(
            "Erro ao gerar Extrato de Homologação PDF - pregão %s",
            pregao_id,
        )
        messages.error(
            request,
            f"Não foi possível gerar o Extrato de Homologação em PDF: {erro}",
        )
        return redirect("documentos:pregoes_finalizados")


def obter_quantidade_distratada_contrato_item(contrato_item):
    total = (
        DistratoContratoItem.objects.filter(
            contrato_item=contrato_item,
        )
        .aggregate(total=Sum("quantidade_distratada"))
        .get("total")
    )

    if total is None:
        return Decimal("0")

    return total


def obter_saldo_ativo_contrato_item(contrato_item):
    quantidade_distratada = obter_quantidade_distratada_contrato_item(contrato_item)
    saldo = contrato_item.quantidade_contratada - quantidade_distratada

    if saldo < 0:
        return Decimal("0")

    return saldo


def contrato_possui_saldo_ativo(contrato):
    itens = ContratoItemGerado.objects.filter(contrato=contrato)

    for item in itens:
        if obter_saldo_ativo_contrato_item(item) > 0:
            return True

    return False


def contrato_totalmente_distratado(contrato):
    itens = ContratoItemGerado.objects.filter(contrato=contrato)

    if not itens.exists():
        return False

    for item in itens:
        if obter_saldo_ativo_contrato_item(item) > 0:
            return False

    return True


def obter_quantidade_ja_contratada(quantitativo_escola):
    """
    Quantidade contratada líquida:
    soma os contratos ativos e parcialmente distratados,
    descontando as quantidades já distratadas em cada item.
    """
    itens_contratados = (
        ContratoItemGerado.objects.filter(
            quantitativo_escola=quantitativo_escola,
            contrato__status__in=[
                ContratoGerado.STATUS_GERADO,
                ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
            ],
        )
        .select_related("contrato", "item")
    )

    total = Decimal("0")

    for contrato_item in itens_contratados:
        total += obter_saldo_ativo_contrato_item(contrato_item)

    return total


def obter_quantidade_distratada_primeiro_colocado(quantitativo_escola, fornecedor_primeiro):
    if not fornecedor_primeiro:
        return Decimal("0")

    total = (
        DistratoContratoItem.objects.filter(
            contrato_item__quantitativo_escola=quantitativo_escola,
            contrato_item__contrato__fornecedor=fornecedor_primeiro,
        )
        .aggregate(total=Sum("quantidade_distratada"))
        .get("total")
    )

    if total is None:
        return Decimal("0")

    return total



def obter_quantidade_ja_contratada_substituta(quantitativo_escola, fornecedor_primeiro):
    """
    Soma quantidades ativas já contratadas com fornecedores substitutos
    (2º/3º colocados), para não permitir substituir quantidade maior
    do que a quantidade efetivamente distratada do 1º colocado.
    """
    itens_contratados = (
        ContratoItemGerado.objects.filter(
            quantitativo_escola=quantitativo_escola,
            contrato__status__in=[
                ContratoGerado.STATUS_GERADO,
                ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
            ],
        )
        .exclude(contrato__fornecedor=fornecedor_primeiro)
        .select_related("contrato", "item")
    )

    total = Decimal("0")

    for contrato_item in itens_contratados:
        total += obter_saldo_ativo_contrato_item(contrato_item)

    return total


def existe_distrato_primeiro_colocado(quantitativo_escola, fornecedor_primeiro):
    """
    Verifica se já houve distrato total ou parcial do fornecedor 1º colocado
    para o item/escola. Quando existir distrato, a base libera 2º e 3º colocados
    para contratação substituta da quantidade devolvida.
    """
    if not fornecedor_primeiro:
        return False

    return DistratoContratoItem.objects.filter(
        contrato_item__quantitativo_escola=quantitativo_escola,
        contrato_item__contrato__fornecedor=fornecedor_primeiro,
    ).exists()


def obter_dados_fornecedor_resultado(resultado, fornecedor):
    """
    Retorna a posição e o valor adjudicado do fornecedor no resultado do item.
    Aceita 1º, 2º ou 3º colocado.
    """
    if not resultado or not fornecedor:
        return None

    if resultado.primeiro_fornecedor_id == fornecedor.id:
        return {
            "posicao_codigo": "1",
            "posicao_rotulo": "1º colocado",
            "valor_unitario": resultado.primeiro_valor or Decimal("0"),
        }

    if resultado.segundo_fornecedor_id == fornecedor.id:
        return {
            "posicao_codigo": "2",
            "posicao_rotulo": "2º colocado",
            "valor_unitario": resultado.segundo_valor or Decimal("0"),
        }

    if resultado.terceiro_fornecedor_id == fornecedor.id:
        return {
            "posicao_codigo": "3",
            "posicao_rotulo": "3º colocado",
            "valor_unitario": resultado.terceiro_valor or Decimal("0"),
        }

    return None


def obter_opcoes_fornecedores_para_contrato(resultado, quantitativo_escola):
    """
    Regra de contratação:
    - Sem distrato: libera somente o 1º colocado.
    - Com distrato do 1º colocado: libera 2º e 3º colocados, se existirem.
    """
    if not resultado or not resultado.primeiro_fornecedor:
        return []

    houve_distrato = existe_distrato_primeiro_colocado(
        quantitativo_escola,
        resultado.primeiro_fornecedor,
    )

    opcoes = []

    if houve_distrato:
        if resultado.segundo_fornecedor:
            opcoes.append(
                {
                    "fornecedor": resultado.segundo_fornecedor,
                    "posicao_codigo": "2",
                    "posicao_rotulo": "2º colocado por distrato",
                    "valor_unitario": resultado.segundo_valor or Decimal("0"),
                    "contratacao_substituta": True,
                }
            )

        if resultado.terceiro_fornecedor:
            opcoes.append(
                {
                    "fornecedor": resultado.terceiro_fornecedor,
                    "posicao_codigo": "3",
                    "posicao_rotulo": "3º colocado por distrato",
                    "valor_unitario": resultado.terceiro_valor or Decimal("0"),
                    "contratacao_substituta": True,
                }
            )
    else:
        opcoes.append(
            {
                "fornecedor": resultado.primeiro_fornecedor,
                "posicao_codigo": "1",
                "posicao_rotulo": "1º colocado",
                "valor_unitario": resultado.primeiro_valor or Decimal("0"),
                "contratacao_substituta": False,
            }
        )

    return opcoes

def obter_pregoes_para_geracao_contratos():
    """
    Lista os Pregões Presenciais finalizados disponíveis para geração de contratos.
    """
    return (
        Pregao.objects.filter(
            tipo_certame=Pregao.TIPO_PREGAO_PRESENCIAL,
            status=Pregao.STATUS_FINALIZADO,
        )
        .prefetch_related("municipios")
        .order_by("-ano", "-numero")
    )


@login_required
def contratos_pregao_selecao(request):
    """
    Tela de entrada da geração de contratos do Pregão Presencial.

    Mantém o mesmo padrão da Chamada Pública: o usuário escolhe o pregão e
    é direcionado para a Base para Geração de Contratos daquele certame.
    """
    if usuario_eh_consulta_escola(request):
        messages.error(
            request,
            "Seu perfil permite apenas consultar contratos e documentos. "
            "A geração de contratos do Pregão não está disponível para usuários Consulta/Escola.",
        )
        return redirect("documentos:pregoes_finalizados")

    pregoes_disponiveis = obter_pregoes_para_geracao_contratos()
    pregao_id = request.GET.get("pregao")

    if pregao_id:
        pregao = get_object_or_404(
            pregoes_disponiveis,
            id=pregao_id,
        )
        return redirect(
            "documentos:contratos_pregao",
            pregao_id=pregao.id,
        )

    return render(
        request,
        "documentos/contratos_pregao.html",
        {
            "pregoes_disponiveis": pregoes_disponiveis,
            "pregao": None,
            "municipios": [],
            "escolas_contratos": [],
            "total_contratos": 0,
            "total_itens_disponiveis": 0,
            "valor_total_geral": Decimal("0"),
            "contratos_gerados": [],
        },
    )


@login_required
def contratos_pregao(request, pregao_id):
    pregao = get_object_or_404(
        Pregao,
        id=pregao_id,
        tipo_certame=Pregao.TIPO_PREGAO_PRESENCIAL,
    )

    if usuario_eh_consulta_escola(request):
        if not usuario_pode_acessar_pregao_documentos(request, pregao):
            return redirect("documentos:pregoes_finalizados")

        return redirect(f"{reverse('documentos:contratos_gerados')}?pregao={pregao.id}")

    itens_pregao = {
        pregao_item.item_id: pregao_item
        for pregao_item in PregaoItem.objects.filter(
            pregao=pregao
        ).select_related("item")
    }

    resultados = {
        resultado.pregao_item_id: resultado
        for resultado in ResultadoItem.objects.filter(
            pregao=pregao,
            primeiro_fornecedor__isnull=False,
        ).select_related(
            "pregao_item",
            "pregao_item__item",
            "primeiro_fornecedor",
            "segundo_fornecedor",
            "terceiro_fornecedor",
        )
    }

    propostas = {
        (proposta.pregao_item_id, proposta.fornecedor_id): proposta
        for proposta in PropostaInicialItem.objects.filter(
            pregao=pregao
        ).select_related("fornecedor", "pregao_item")
    }

    quantitativos_escolas = (
        QuantitativoEscola.objects.filter(
            pregao=pregao,
            quantidade__gt=0,
        )
        .select_related(
            "escola",
            "escola__municipio",
            "item",
        )
        .order_by(
            "escola__nome_escola",
            "item__nome_item",
        )
    )

    escolas_dict = {}

    valor_total_geral_disponivel = Decimal("0")
    total_contratos = 0
    total_itens_disponiveis = 0

    for quantitativo in quantitativos_escolas:
        escola = quantitativo.escola
        item = quantitativo.item
        quantidade_escola = quantitativo.quantidade or Decimal("0")

        item_pregao = itens_pregao.get(item.id)

        if not item_pregao:
            continue

        resultado = resultados.get(item_pregao.id)

        if not resultado or not resultado.primeiro_fornecedor:
            continue

        quantidade_ja_contratada = obter_quantidade_ja_contratada(quantitativo)
        saldo_disponivel = quantidade_escola - quantidade_ja_contratada

        if saldo_disponivel <= 0:
            continue

        quantidade_distratada_primeiro = obter_quantidade_distratada_primeiro_colocado(
            quantitativo,
            resultado.primeiro_fornecedor,
        )
        quantidade_substituta_ja_contratada = obter_quantidade_ja_contratada_substituta(
            quantitativo,
            resultado.primeiro_fornecedor,
        )
        saldo_substituicao_disponivel = quantidade_distratada_primeiro - quantidade_substituta_ja_contratada

        if saldo_substituicao_disponivel < 0:
            saldo_substituicao_disponivel = Decimal("0")

        opcoes_fornecedores = obter_opcoes_fornecedores_para_contrato(
            resultado,
            quantitativo,
        )

        if not opcoes_fornecedores:
            continue

        for opcao in opcoes_fornecedores:
            fornecedor = opcao["fornecedor"]
            valor_unitario = opcao["valor_unitario"]

            if opcao["contratacao_substituta"]:
                saldo_opcao = min(saldo_disponivel, saldo_substituicao_disponivel)
            else:
                saldo_opcao = saldo_disponivel

            if saldo_opcao <= 0:
                continue

            valor_total_disponivel_item = saldo_opcao * valor_unitario

            proposta = propostas.get((item_pregao.id, fornecedor.id))
            marca = proposta.marca if proposta else ""

            if escola.id not in escolas_dict:
                escolas_dict[escola.id] = {
                    "escola": escola,
                    "fornecedores": {},
                    "valor_total_escola": Decimal("0"),
                }

            escola_grupo = escolas_dict[escola.id]

            chave_fornecedor = fornecedor.id

            if chave_fornecedor not in escola_grupo["fornecedores"]:
                escola_grupo["fornecedores"][chave_fornecedor] = {
                    "fornecedor": fornecedor,
                    "itens": [],
                    "valor_total_contrato": Decimal("0"),
                    "tem_substituicao": False,
                }
                total_contratos += 1

            fornecedor_grupo = escola_grupo["fornecedores"][chave_fornecedor]

            if opcao["contratacao_substituta"]:
                fornecedor_grupo["tem_substituicao"] = True

            fornecedor_grupo["itens"].append(
                {
                    "quantitativo_escola_id": quantitativo.id,
                    "ordem": item_pregao.ordem,
                    "item": item,
                    "marca": marca,
                    "quantidade_escola": quantidade_escola,
                    "quantidade_ja_contratada": quantidade_ja_contratada,
                    "saldo_disponivel": saldo_opcao,
                    "quantidade_escola_br": formatar_quantidade_contrato_br(quantidade_escola),
                    "quantidade_ja_contratada_br": formatar_quantidade_contrato_br(quantidade_ja_contratada),
                    "saldo_disponivel_br": formatar_quantidade_contrato_br(saldo_opcao),
                    "unidade": item.get_unidade_medida_display(),
                    "valor_unitario": valor_unitario,
                    "valor_total_disponivel_item": valor_total_disponivel_item,
                    "valor_unitario_br": formatar_moeda_br(valor_unitario),
                    "valor_total_disponivel_item_br": formatar_moeda_br(valor_total_disponivel_item),
                    "posicao_fornecedor": opcao["posicao_rotulo"],
                    "contratacao_substituta": opcao["contratacao_substituta"],
                }
            )

            fornecedor_grupo["valor_total_contrato"] += valor_total_disponivel_item
            escola_grupo["valor_total_escola"] += valor_total_disponivel_item
            valor_total_geral_disponivel += valor_total_disponivel_item
            total_itens_disponiveis += 1

    escolas_contratos = []

    for escola_grupo in escolas_dict.values():
        fornecedores_lista = sorted(
            escola_grupo["fornecedores"].values(),
            key=lambda grupo: grupo["fornecedor"].razao_social,
        )

        for grupo in fornecedores_lista:
            grupo["valor_total_contrato_br"] = formatar_moeda_br(grupo["valor_total_contrato"])
            grupo["total_itens_br"] = formatar_quantidade_contrato_br(len(grupo["itens"]))

        escolas_contratos.append(
            {
                "escola": escola_grupo["escola"],
                "fornecedores": fornecedores_lista,
                "valor_total_escola": escola_grupo["valor_total_escola"],
                "valor_total_escola_br": formatar_moeda_br(escola_grupo["valor_total_escola"]),
            }
        )

    escolas_contratos = sorted(
        escolas_contratos,
        key=lambda grupo: grupo["escola"].nome_escola,
    )

    municipios = pregao.municipios.all().order_by("nome")

    contratos_gerados = (
        ContratoGerado.objects.filter(pregao=pregao)
        .select_related("escola", "fornecedor")
        .order_by("-criado_em")
    )

    for contrato in contratos_gerados:
        # Somente para exibição, não altera o valor salvo no banco.
        contrato.valor_total_br = formatar_moeda_br(contrato.valor_total)

    return render(
        request,
        "documentos/contratos_pregao.html",
        {
            "pregao": pregao,
            "pregoes_disponiveis": obter_pregoes_para_geracao_contratos(),
            "municipios": municipios,
            "escolas_contratos": escolas_contratos,
            "total_contratos": total_contratos,
            "total_itens_disponiveis": total_itens_disponiveis,
            "valor_total_geral": valor_total_geral_disponivel,
            "valor_total_geral_br": formatar_moeda_br(valor_total_geral_disponivel),
            "total_escolas_br": formatar_quantidade_contrato_br(len(escolas_contratos)),
            "total_contratos_br": formatar_quantidade_contrato_br(total_contratos),
            "total_itens_disponiveis_br": formatar_quantidade_contrato_br(total_itens_disponiveis),
            "contratos_gerados": contratos_gerados,
        },
    )

@login_required
def previa_contrato(request, pregao_id, escola_id, fornecedor_id):
    pregao = get_object_or_404(Pregao, id=pregao_id)
    escola = get_object_or_404(Escola, id=escola_id)
    fornecedor = get_object_or_404(Fornecedor, id=fornecedor_id)

    if request.method != "POST":
        return redirect("documentos:contratos_pregao", pregao_id=pregao.id)

    selecionados = request.POST.getlist("selecionar_item")

    if not selecionados:
        messages.error(request, "Selecione pelo menos um item para gerar a prévia do contrato.")
        return redirect("documentos:contratos_pregao", pregao_id=pregao.id)

    itens_pregao = {
        pregao_item.item_id: pregao_item
        for pregao_item in PregaoItem.objects.filter(
            pregao=pregao
        ).select_related("item")
    }

    resultados = {
        resultado.pregao_item_id: resultado
        for resultado in ResultadoItem.objects.filter(
            pregao=pregao,
        ).select_related(
            "pregao_item",
            "pregao_item__item",
            "primeiro_fornecedor",
            "segundo_fornecedor",
            "terceiro_fornecedor",
        )
    }

    propostas = {
        (proposta.pregao_item_id, proposta.fornecedor_id): proposta
        for proposta in PropostaInicialItem.objects.filter(
            pregao=pregao,
            fornecedor=fornecedor,
        )
    }

    quantitativos = (
        QuantitativoEscola.objects.filter(
            id__in=selecionados,
            pregao=pregao,
            escola=escola,
            quantidade__gt=0,
        )
        .select_related("item", "escola", "escola__municipio")
        .order_by("item__nome_item")
    )

    itens_contrato = []
    valor_total_contrato = Decimal("0")
    erros = []

    for quantitativo in quantitativos:
        item = quantitativo.item
        item_pregao = itens_pregao.get(item.id)

        if not item_pregao:
            continue

        resultado = resultados.get(item_pregao.id)
        dados_fornecedor = obter_dados_fornecedor_resultado(resultado, fornecedor)

        if not resultado or not dados_fornecedor:
            continue

        houve_distrato = existe_distrato_primeiro_colocado(
            quantitativo,
            resultado.primeiro_fornecedor,
        )

        if dados_fornecedor["posicao_codigo"] == "1" and houve_distrato:
            continue

        if dados_fornecedor["posicao_codigo"] in ["2", "3"] and not houve_distrato:
            continue

        quantidade_ja_contratada = obter_quantidade_ja_contratada(quantitativo)
        saldo_disponivel = quantitativo.quantidade - quantidade_ja_contratada

        if dados_fornecedor["posicao_codigo"] in ["2", "3"]:
            quantidade_distratada_primeiro = obter_quantidade_distratada_primeiro_colocado(
                quantitativo,
                resultado.primeiro_fornecedor,
            )
            quantidade_substituta_ja_contratada = obter_quantidade_ja_contratada_substituta(
                quantitativo,
                resultado.primeiro_fornecedor,
            )
            saldo_substituicao_disponivel = quantidade_distratada_primeiro - quantidade_substituta_ja_contratada

            if saldo_substituicao_disponivel < 0:
                saldo_substituicao_disponivel = Decimal("0")

            saldo_disponivel = min(saldo_disponivel, saldo_substituicao_disponivel)

        if saldo_disponivel <= 0:
            erros.append(f"O item {item.nome_item} não possui saldo disponível para contratação.")
            continue

        quantidade_texto = request.POST.get(
            f"quantidade_contratar_{quantitativo.id}",
            "",
        ).strip()

        if not quantidade_texto:
            erros.append(f"Informe a quantidade a contratar do item {item.nome_item}.")
            continue

        try:
            quantidade_contratar = converter_quantidade_contrato(
                quantidade_texto,
                formato_br=request.POST.get("formato_quantidade") == "br",
            )
        except InvalidOperation:
            erros.append(f"A quantidade informada para o item {item.nome_item} é inválida.")
            continue

        if quantidade_contratar <= 0:
            erros.append(f"A quantidade do item {item.nome_item} deve ser maior que zero.")
            continue

        if quantidade_contratar > saldo_disponivel:
            erros.append(
                f"A quantidade do item {item.nome_item} ultrapassa o saldo disponível. "
                f"Saldo disponível: {formatar_quantidade_contrato_br(saldo_disponivel)}."
            )
            continue

        valor_unitario = dados_fornecedor["valor_unitario"]
        valor_total_item = quantidade_contratar * valor_unitario

        proposta = propostas.get((item_pregao.id, fornecedor.id))
        marca = proposta.marca if proposta else ""

        itens_contrato.append(
            {
                "quantitativo_escola_id": quantitativo.id,
                "ordem": item_pregao.ordem,
                "item": item,
                "marca": marca,
                "unidade": item.get_unidade_medida_display(),
                "quantidade_total_escola": quantitativo.quantidade,
                "quantidade_ja_contratada": quantidade_ja_contratada,
                "saldo_disponivel": saldo_disponivel,
                "quantidade_contratar": quantidade_contratar,
                "saldo_apos_contrato": saldo_disponivel - quantidade_contratar,
                "saldo_disponivel_br": formatar_quantidade_contrato_br(saldo_disponivel),
                "quantidade_contratar_br": formatar_quantidade_contrato_br(quantidade_contratar),
                "saldo_apos_contrato_br": formatar_quantidade_contrato_br(saldo_disponivel - quantidade_contratar),
                "valor_unitario": valor_unitario,
                "valor_total_item": valor_total_item,
                "valor_unitario_br": formatar_moeda_br(valor_unitario),
                "valor_total_item_br": formatar_moeda_br(valor_total_item),
                "posicao_fornecedor": dados_fornecedor["posicao_rotulo"],
                "contratacao_substituta": dados_fornecedor["posicao_codigo"] in ["2", "3"],
            }
        )

        valor_total_contrato += valor_total_item

    if erros:
        for erro in erros:
            messages.error(request, erro)

        return redirect("documentos:contratos_pregao", pregao_id=pregao.id)

    if not itens_contrato:
        messages.error(
            request,
            "Nenhum item válido foi encontrado para esta escola e fornecedor.",
        )
        return redirect("documentos:contratos_pregao", pregao_id=pregao.id)

    return render(
        request,
        "documentos/previa_contrato.html",
        {
            "pregao": pregao,
            "escola": escola,
            "fornecedor": fornecedor,
            "itens_contrato": itens_contrato,
            "valor_total_contrato": valor_total_contrato,
            "valor_total_contrato_br": formatar_moeda_br(valor_total_contrato),
        },
    )


def gerar_numero_contrato_por_escola_ano(escola, ano):
    """
    Gera a numeração do contrato por escola e por ano.

    Regra:
    - cada escola possui sequência própria;
    - a sequência reinicia a cada ano;
    - contratos cancelados, distratados e parcialmente distratados continuam contando,
      para evitar reaproveitamento de número já emitido.
    """

    ano = int(ano)

    maior_sequencial = (
        ContratoGerado.objects.select_for_update()
        .filter(
            escola=escola,
            ano_contrato=ano,
            numero_sequencial__isnull=False,
        )
        .aggregate(maior=Max("numero_sequencial"))
        .get("maior")
    ) or 0

    # Compatibilidade com contratos criados antes da inclusão dos campos
    # numero_sequencial/ano_contrato. Isso evita gerar número repetido para
    # uma mesma escola no mesmo ano caso já existam contratos antigos.
    numeros_antigos = (
        ContratoGerado.objects.select_for_update()
        .filter(
            escola=escola,
            numero_contrato__endswith=f"/{ano}",
        )
        .values_list("numero_contrato", flat=True)
    )

    for numero_antigo in numeros_antigos:
        match = re.match(r"^\s*(\d+)\s*/\s*(\d{4})\s*$", numero_antigo or "")

        if not match:
            continue

        ano_antigo = int(match.group(2))

        if ano_antigo != ano:
            continue

        sequencial_antigo = int(match.group(1))

        if sequencial_antigo > maior_sequencial:
            maior_sequencial = sequencial_antigo

    proximo_sequencial = maior_sequencial + 1
    numero_contrato = f"{proximo_sequencial:03d}/{ano}"

    return proximo_sequencial, ano, numero_contrato

@login_required
def registrar_contrato(request, pregao_id, escola_id, fornecedor_id):
    pregao = get_object_or_404(Pregao, id=pregao_id)
    escola = get_object_or_404(Escola, id=escola_id)
    fornecedor = get_object_or_404(Fornecedor, id=fornecedor_id)

    if request.method != "POST":
        return redirect("documentos:contratos_pregao", pregao_id=pregao.id)

    quantitativo_ids = request.POST.getlist("quantitativo_escola_id")

    if not quantitativo_ids:
        messages.error(request, "Nenhum item foi enviado para gerar contrato.")
        return redirect("documentos:contratos_pregao", pregao_id=pregao.id)

    itens_pregao = {
        pregao_item.item_id: pregao_item
        for pregao_item in PregaoItem.objects.filter(
            pregao=pregao
        ).select_related("item")
    }

    resultados = {
        resultado.pregao_item_id: resultado
        for resultado in ResultadoItem.objects.filter(
            pregao=pregao,
        ).select_related(
            "pregao_item",
            "pregao_item__item",
            "primeiro_fornecedor",
            "segundo_fornecedor",
            "terceiro_fornecedor",
        )
    }

    propostas = {
        (proposta.pregao_item_id, proposta.fornecedor_id): proposta
        for proposta in PropostaInicialItem.objects.filter(
            pregao=pregao,
            fornecedor=fornecedor,
        )
    }

    quantitativos = (
        QuantitativoEscola.objects.filter(
            id__in=quantitativo_ids,
            pregao=pregao,
            escola=escola,
            quantidade__gt=0,
        )
        .select_related("item")
        .order_by("item__nome_item")
    )

    itens_para_salvar = []
    valor_total_contrato = Decimal("0")
    erros = []

    for quantitativo in quantitativos:
        item = quantitativo.item
        item_pregao = itens_pregao.get(item.id)

        if not item_pregao:
            continue

        resultado = resultados.get(item_pregao.id)
        dados_fornecedor = obter_dados_fornecedor_resultado(resultado, fornecedor)

        if not resultado or not dados_fornecedor:
            continue

        houve_distrato = existe_distrato_primeiro_colocado(
            quantitativo,
            resultado.primeiro_fornecedor,
        )

        if dados_fornecedor["posicao_codigo"] == "1" and houve_distrato:
            continue

        if dados_fornecedor["posicao_codigo"] in ["2", "3"] and not houve_distrato:
            continue

        quantidade_ja_contratada = obter_quantidade_ja_contratada(quantitativo)
        saldo_disponivel = quantitativo.quantidade - quantidade_ja_contratada

        if dados_fornecedor["posicao_codigo"] in ["2", "3"]:
            quantidade_distratada_primeiro = obter_quantidade_distratada_primeiro_colocado(
                quantitativo,
                resultado.primeiro_fornecedor,
            )
            quantidade_substituta_ja_contratada = obter_quantidade_ja_contratada_substituta(
                quantitativo,
                resultado.primeiro_fornecedor,
            )
            saldo_substituicao_disponivel = quantidade_distratada_primeiro - quantidade_substituta_ja_contratada

            if saldo_substituicao_disponivel < 0:
                saldo_substituicao_disponivel = Decimal("0")

            saldo_disponivel = min(saldo_disponivel, saldo_substituicao_disponivel)

        quantidade_texto = request.POST.get(
            f"quantidade_contratar_{quantitativo.id}",
            "",
        ).strip()

        if not quantidade_texto:
            erros.append(f"Informe a quantidade do item {item.nome_item}.")
            continue

        try:
            quantidade_contratar = converter_quantidade_contrato(
                quantidade_texto,
                formato_br=request.POST.get("formato_quantidade") == "br",
            )
        except InvalidOperation:
            erros.append(f"Quantidade inválida para o item {item.nome_item}.")
            continue

        if quantidade_contratar <= 0:
            erros.append(f"A quantidade do item {item.nome_item} deve ser maior que zero.")
            continue

        if quantidade_contratar > saldo_disponivel:
            erros.append(
                f"O item {item.nome_item} não possui saldo suficiente. "
                f"Saldo disponível: {formatar_quantidade_contrato_br(saldo_disponivel)}."
            )
            continue

        valor_unitario = dados_fornecedor["valor_unitario"]
        valor_total_item = quantidade_contratar * valor_unitario

        proposta = propostas.get((item_pregao.id, fornecedor.id))
        marca = proposta.marca if proposta else ""

        itens_para_salvar.append(
            {
                "quantitativo": quantitativo,
                "item": item,
                "marca": marca,
                "unidade": item.get_unidade_medida_display(),
                "quantidade_contratar": quantidade_contratar,
                "valor_unitario": valor_unitario,
                "valor_total_item": valor_total_item,
                "posicao_fornecedor": dados_fornecedor["posicao_rotulo"],
                "contratacao_substituta": dados_fornecedor["posicao_codigo"] in ["2", "3"],
            }
        )

        valor_total_contrato += valor_total_item

    if erros:
        for erro in erros:
            messages.error(request, erro)

        return redirect("documentos:contratos_pregao", pregao_id=pregao.id)

    if not itens_para_salvar:
        messages.error(request, "Nenhum item válido para registrar contrato.")
        return redirect("documentos:contratos_pregao", pregao_id=pregao.id)

    with transaction.atomic():
        numero_sequencial, ano_contrato, numero_contrato = gerar_numero_contrato_por_escola_ano(
            escola,
            pregao.ano,
        )

        contrato = ContratoGerado.objects.create(
            pregao=pregao,
            escola=escola,
            fornecedor=fornecedor,
            numero_contrato=numero_contrato,
            numero_sequencial=numero_sequencial,
            ano_contrato=ano_contrato,
            valor_total=valor_total_contrato,
            status=ContratoGerado.STATUS_GERADO,
        )

        for item in itens_para_salvar:
            ContratoItemGerado.objects.create(
                contrato=contrato,
                quantitativo_escola=item["quantitativo"],
                item=item["item"],
                marca=item["marca"],
                unidade=item["unidade"],
                quantidade_contratada=item["quantidade_contratar"],
                valor_unitario=item["valor_unitario"],
                valor_total=item["valor_total_item"],
            )

    messages.success(
        request,
        f"Contrato {contrato.numero_contrato} registrado com sucesso.",
    )

    return redirect("documentos:contratos_pregao", pregao_id=pregao.id)

def formatar_moeda_br(valor):
    if valor is None:
        valor = Decimal("0")

    valor = Decimal(valor)

    texto = f"{valor:,.2f}"
    texto = texto.replace(",", "X").replace(".", ",").replace("X", ".")

    return f"R$ {texto}"


def formatar_decimal_br(valor):
    if valor is None:
        return ""

    valor = Decimal(valor)

    texto = f"{valor:,.3f}"
    texto = texto.replace(",", "X").replace(".", ",").replace("X", ".")

    if texto.endswith(",000"):
        texto = texto[:-4]

    return texto



def formatar_quantidade_contrato_br(valor):
    """Formata inteiros sem casas decimais e preserva frações reais, se houver."""
    if valor is None:
        return ""

    inteiro, _, fracao = f"{Decimal(valor):,f}".partition(".")
    inteiro = inteiro.replace(",", ".")
    fracao = fracao.rstrip("0")
    return f"{inteiro},{fracao}" if fracao else inteiro


def converter_quantidade_contrato(valor, formato_br=False):
    """Lê as quantidades exibidas nas telas de contratos sem confundir milhares."""
    texto = str(valor or "").strip()
    if formato_br:
        # Padrão brasileiro: 1442 ou 1.442; vírgula apenas para frações.
        if not re.fullmatch(r"[+-]?(?:[0-9]+|[0-9]{1,3}(?:\.[0-9]{3})+)(?:,[0-9]+)?", texto):
            raise InvalidOperation
        texto = texto.replace(".", "").replace(",", ".")
    else:
        # Formulários antigos ainda abertos enviavam números sem agrupamento,
        # possivelmente com ponto decimal. Não reinterpretar esses dados.
        texto = texto.replace(",", ".")

    quantidade = Decimal(texto)
    if not quantidade.is_finite():
        raise InvalidOperation
    return quantidade


def converter_decimal_brasileiro(valor):
    """
    Converte números digitados no padrão brasileiro para Decimal.

    Exemplos aceitos:
    - 1220      -> 1220
    - 1.220     -> 1220
    - 1.220,50  -> 1220.50
    - 1220,50   -> 1220.50
    - 1220.50   -> 1220.50
    """
    texto = str(valor or "").strip()

    if not texto:
        raise InvalidOperation

    texto = (
        texto.replace("R$", "")
        .replace(" ", "")
        .replace("\xa0", "")
        .strip()
    )

    if "," in texto:
        texto = texto.replace(".", "").replace(",", ".")
    elif "." in texto:
        partes = texto.split(".")

        # Quando vem do filtro quantidade_br, valores inteiros grandes
        # chegam como 1.220, 12.000, 1.221 etc. Nesses casos o ponto
        # é separador de milhar, não casa decimal.
        if len(partes) > 1 and all(len(parte) == 3 for parte in partes[1:]) and all(parte.isdigit() for parte in partes):
            texto = "".join(partes)

    return Decimal(texto)


def data_por_extenso(data):
    meses = [
        "janeiro",
        "fevereiro",
        "março",
        "abril",
        "maio",
        "junho",
        "julho",
        "agosto",
        "setembro",
        "outubro",
        "novembro",
        "dezembro",
    ]

    return f"{data.day} de {meses[data.month - 1]} de {data.year}"


def valor_por_extenso(valor):
    valor = Decimal(valor or 0).quantize(Decimal("0.01"))

    reais = int(valor)
    centavos = int((valor - Decimal(reais)) * 100)

    partes = []

    if reais == 1:
        partes.append("um real")
    elif reais > 1:
        partes.append(f"{num2words(reais, lang='pt_BR')} reais")
    else:
        partes.append("zero real")

    if centavos == 1:
        partes.append("um centavo")
    elif centavos > 1:
        partes.append(f"{num2words(centavos, lang='pt_BR')} centavos")

    return " e ".join(partes)


def substituir_texto_em_paragrafo(paragrafo, substituicoes):
    # Primeiro tenta substituir preservando os runs.
    for run in paragrafo.runs:
        for chave, valor in substituicoes.items():
            if chave in run.text:
                run.text = run.text.replace(chave, valor)

    # Se o Word tiver quebrado o placeholder entre runs, reconstrói o parágrafo.
    texto_completo = paragrafo.text

    if any(chave in texto_completo for chave in substituicoes):
        novo_texto = texto_completo

        for chave, valor in substituicoes.items():
            novo_texto = novo_texto.replace(chave, valor)

        if paragrafo.runs:
            paragrafo.runs[0].text = novo_texto

            for run in paragrafo.runs[1:]:
                run.text = ""


def substituir_placeholders_documento(documento, substituicoes):
    for paragrafo in documento.paragraphs:
        substituir_texto_em_paragrafo(paragrafo, substituicoes)

    for tabela in documento.tables:
        for linha in tabela.rows:
            for celula in linha.cells:
                for paragrafo in celula.paragraphs:
                    substituir_texto_em_paragrafo(paragrafo, substituicoes)

    for secao in documento.sections:
        for paragrafo in secao.header.paragraphs:
            substituir_texto_em_paragrafo(paragrafo, substituicoes)

        for paragrafo in secao.footer.paragraphs:
            substituir_texto_em_paragrafo(paragrafo, substituicoes)


def encontrar_paragrafo_placeholder(documento, placeholder):
    for paragrafo in documento.paragraphs:
        if placeholder in paragrafo.text:
            return paragrafo

    for tabela in documento.tables:
        for linha in tabela.rows:
            for celula in linha.cells:
                for paragrafo in celula.paragraphs:
                    if placeholder in paragrafo.text:
                        return paragrafo

    return None

def aplicar_bordas_tabela(tabela):
    tbl = tabela._tbl
    tbl_pr = tbl.tblPr

    tbl_borders = tbl_pr.find(qn("w:tblBorders"))
    if tbl_borders is None:
        tbl_borders = OxmlElement("w:tblBorders")
        tbl_pr.append(tbl_borders)

    for border_name in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        border = tbl_borders.find(qn(f"w:{border_name}"))

        if border is None:
            border = OxmlElement(f"w:{border_name}")
            tbl_borders.append(border)

        border.set(qn("w:val"), "single")
        border.set(qn("w:sz"), "8")
        border.set(qn("w:space"), "0")
        border.set(qn("w:color"), "000000")

def definir_largura_coluna(celula, largura):
    tc = celula._tc
    tc_pr = tc.get_or_add_tcPr()

    tc_w = tc_pr.find(qn("w:tcW"))
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)

    tc_w.set(qn("w:w"), str(largura))
    tc_w.set(qn("w:type"), "dxa")


def aplicar_fundo_celula(celula, cor_hex):
    tc_pr = celula._tc.get_or_add_tcPr()

    shading = tc_pr.find(qn("w:shd"))
    if shading is None:
        shading = OxmlElement("w:shd")
        tc_pr.append(shading)

    shading.set(qn("w:fill"), cor_hex)





def formatar_celula_tabela(
    celula,
    negrito=False,
    fundo=None,
    alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
    tamanho_fonte=9,
):
    celula.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    if fundo:
        aplicar_fundo_celula(celula, fundo)

    for paragrafo in celula.paragraphs:
        paragrafo.alignment = alinhamento

        for run in paragrafo.runs:
            run.font.name = "Arial"
            run.font.size = Pt(tamanho_fonte)
            run.bold = negrito

def _preencher_tabela_chamada(documento, contrato, itens):
    """Usa as células e mesclagens da tabela original do item 1.2."""
    from copy import deepcopy
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.table import Table, _Row

    marcador = encontrar_paragrafo_placeholder(documento, "{{TABELA_ITENS}}")
    if marcador is None:
        raise ValueError("Marcador de itens ausente no modelo da Chamada Pública.")
    elemento = marcador._p.getnext()
    if elemento is None or elemento.tag != qn("w:tbl"):
        raise ValueError("Atualize o modelo da Chamada Pública com a tabela do item 1.2.")
    tabela = Table(elemento, documento)
    linhas = list(tabela.rows)
    if (len(linhas) < 4 or len(tabela.columns) != 8
            or linhas[0].cells[3].text.strip() != "Marca"
            or "Alimentos" not in linhas[0].cells[0].text
            or "Valor total do Contrato" not in linhas[-1].cells[0].text):
        raise ValueError("Estrutura inesperada na tabela do item 1.2.")

    periodos = {}
    resultados = ResultadoChamadaPublicaItem.objects.filter(
        pregao=contrato.pregao, fornecedor=contrato.fornecedor,
        status=ResultadoChamadaPublicaItem.STATUS_REGISTRADO,
    ).select_related("projeto_item", "projeto")
    for resultado in resultados:
        prazo = (getattr(resultado.projeto_item, "cronograma_entrega", "") or "").strip()
        if not prazo:
            prazo = (getattr(resultado.projeto, "cronograma_entrega", "") or "").strip()
        periodos.setdefault(resultado.item_id, set()).add(prazo)

    def escrever(celula, texto):
        paragrafo = celula.paragraphs[0]
        runs = paragrafo.runs
        if runs:
            runs[0].text = str(texto)
            for run in runs[1:]:
                run.clear()
        else:
            paragrafo.add_run(str(texto))

    marcador._p.getparent().remove(marcador._p)
    for cabecalho in linhas[:2]:
        props = cabecalho._tr.get_or_add_trPr()
        if props.find(qn("w:tblHeader")) is None:
            props.append(OxmlElement("w:tblHeader"))
    modelo = linhas[2]._tr
    total = linhas[-1]
    for linha in linhas[2:-1]:
        elemento.remove(linha._tr)
    for numero, item in enumerate(itens, 1):
        prazos = periodos.get(item.item_id, set())
        periodo = ""
        if not item.adjudicacao_reserva_id and len(prazos) == 1:
            periodo = next(iter(prazos))
        valores = (
            numero, item.item.nome_item, item.unidade or "", item.marca or "",
            formatar_quantidade_contrato_br(item.quantidade_contratada),
            periodo, formatar_moeda_br(item.valor_unitario),
            formatar_moeda_br(item.valor_total),
        )
        tr = deepcopy(modelo)
        for p in tr.iter(qn("w:p")):
            p.attrib.pop(qn("w14:paraId"), None)
        total._tr.addprevious(tr)
        linha = _Row(tr, tabela)
        linha._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        for celula, valor in zip(linha.cells, valores):
            escrever(celula, valor)
    escrever(total.cells[-1], formatar_moeda_br(contrato.valor_total))


def inserir_tabela_itens_no_documento(documento, placeholder, itens):
    paragrafo = encontrar_paragrafo_placeholder(documento, placeholder)

    if not paragrafo:
        return

    substituir_texto_em_paragrafo(paragrafo, {placeholder: ""})

    dados_tabela = [
        [
            "Item",
            "Marca",
            "Quantidade",
            "Unid.",
            "Fornecedor/CNPJ",
            "Valor Unitário",
            "Valor Total",
        ]
    ]

    for item in itens:
        dados_tabela.append(
            [
                item.item.nome_item,
                item.marca,
                formatar_decimal_br(item.quantidade_contratada),
                item.unidade,
                f"{item.contrato.fornecedor.razao_social} - {obter_cpf_cnpj_fornecedor_chamada(item.contrato.fornecedor)}",
                formatar_moeda_br(item.valor_unitario),
                formatar_moeda_br(item.valor_total),
            ]
        )

    tabela = documento.add_table(rows=0, cols=7)

    try:
        tabela.style = "Table Grid"
    except KeyError:
        pass

    tabela.alignment = WD_TABLE_ALIGNMENT.CENTER
    aplicar_bordas_tabela(tabela)

    # Larguras aproximadas em twips.
    # 1 polegada = 1440 twips.
    larguras = [
        1900,  # Item
        1100,  # Marca
        1100,  # Quantidade
        900,   # Unidade
        2300,  # Fornecedor/CNPJ
        1100,  # Valor Unitário
        1100,  # Valor Total
    ]

    for indice_linha, linha_dados in enumerate(dados_tabela):
        linha = tabela.add_row()

        for indice_coluna, valor in enumerate(linha_dados):
            celula = linha.cells[indice_coluna]
            celula.text = str(valor)

            definir_largura_coluna(celula, larguras[indice_coluna])

            if indice_linha == 0:
                formatar_celula_tabela(
                    celula,
                    negrito=True,
                    fundo="D9D9D9",
                    alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
                    tamanho_fonte=9,
                )
            else:
                if indice_coluna in [0, 4]:
                    alinhamento = WD_ALIGN_PARAGRAPH.LEFT
                else:
                    alinhamento = WD_ALIGN_PARAGRAPH.CENTER

                formatar_celula_tabela(
                    celula,
                    negrito=False,
                    fundo=None,
                    alinhamento=alinhamento,
                    tamanho_fonte=9,
                )

    # Insere a tabela logo depois do parágrafo onde estava o placeholder.
    paragrafo._p.addnext(tabela._tbl)

@login_required
def visualizar_contrato(request, contrato_id):
    contrato = get_object_or_404(
        ContratoGerado.objects.select_related(
            "pregao",
            "escola",
            "escola__municipio",
            "fornecedor",
        ),
        id=contrato_id,
    )

    if not usuario_pode_acessar_contrato(request, contrato):
        return redirect("documentos:contratos_gerados")


    itens = (
        ContratoItemGerado.objects.filter(contrato=contrato)
        .select_related("item", "adjudicacao_reserva")
        .order_by("item__nome_item")
    )

    realinhamentos = (
        RealinhamentoPreco.objects.filter(
            contrato=contrato,
            status=RealinhamentoPreco.STATUS_REGISTRADO,
        )
        .prefetch_related("itens", "itens__contrato_item", "itens__contrato_item__item")
        .order_by("-data_realinhamento", "-criado_em")
    )


    trocas_marca = (
        TrocaMarca.objects.filter(
            contrato=contrato,
            status=TrocaMarca.STATUS_REGISTRADO,
        )
        .prefetch_related("itens", "itens__contrato_item", "itens__contrato_item__item")
        .order_by("-data_troca_marca", "-criado_em")
    )

    return render(
        request,
        "documentos/visualizar_contrato.html",
        {
            "contrato": contrato,
            "pregao": contrato.pregao,
            "escola": contrato.escola,
            "fornecedor": contrato.fornecedor,
            "itens": itens,
            "realinhamentos": realinhamentos,
            "trocas_marca": trocas_marca,
        },
    )

def corrigir_margens_documento(documento):
    """
    Corrige margens inválidas vindas do modelo Word.

    Alguns arquivos .docx podem trazer margens com valor decimal no XML,
    como 1115.6692913385832. O python-docx espera inteiro em twips e quebra
    ao tentar calcular a largura disponível para inserir tabela.
    """
    for secao in documento.sections:
        secao.top_margin = Cm(2.5)
        secao.bottom_margin = Cm(2.5)
        secao.left_margin = Cm(2.5)
        secao.right_margin = Cm(2.5)

def encontrar_placeholders_pendentes_documento(documento):
    """
    Procura no documento Word qualquer texto no formato {{ALGUMA_COISA}}
    que ainda não tenha sido substituído.
    """
    padrao = re.compile(r"\{\{[^{}]+\}\}")
    pendentes = set()

    def verificar_texto(texto):
        encontrados = padrao.findall(texto or "")
        for item in encontrados:
            pendentes.add(item)

    for paragrafo in documento.paragraphs:
        verificar_texto(paragrafo.text)

    for tabela in documento.tables:
        for linha in tabela.rows:
            for celula in linha.cells:
                for paragrafo in celula.paragraphs:
                    verificar_texto(paragrafo.text)

    for secao in documento.sections:
        for paragrafo in secao.header.paragraphs:
            verificar_texto(paragrafo.text)

        for paragrafo in secao.footer.paragraphs:
            verificar_texto(paragrafo.text)

    return sorted(pendentes)

def encontrar_libreoffice():
    """
    Localiza o executável do LibreOffice em Windows ou Linux.
    """

    caminhos_possiveis = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "libreoffice",
        "soffice",
    ]

    for caminho in caminhos_possiveis:
        if os.path.exists(caminho):
            return caminho

        encontrado = shutil.which(caminho)

        if encontrado:
            return encontrado

    return None


def remover_paragrafo(paragrafo):
    elemento = paragrafo._element
    elemento.getparent().remove(elemento)
    paragrafo._p = paragrafo._element = None


def remover_tabelas_documento(documento):
    for tabela in list(documento.tables):
        elemento = tabela._element
        elemento.getparent().remove(elemento)


def inserir_tabela_rescisao_no_documento(documento, contrato, itens):
    dados_tabela = [
        [
            "Escola",
            "CNPJ da Escola",
            "Nº do Contrato",
            "Item Rescindido",
            "Quantidade",
            "Valor do Item",
        ]
    ]

    for item in itens:
        if isinstance(item, DistratoContratoItem):
            contrato_item = item.contrato_item
            nome_item = contrato_item.item.nome_item
            quantidade = formatar_decimal_br(item.quantidade_distratada)
            valor_total = item.valor_total
        else:
            contrato_item = item
            nome_item = contrato_item.item.nome_item
            quantidade = formatar_decimal_br(contrato_item.quantidade_contratada)
            valor_total = contrato_item.valor_total

        dados_tabela.append(
            [
                contrato.escola.nome_escola or "",
                contrato.escola.cnpj or "",
                contrato.numero_contrato or "",
                nome_item or "",
                quantidade,
                formatar_moeda_br(valor_total),
            ]
        )

    tabela = documento.add_table(rows=0, cols=6)

    try:
        tabela.style = "Table Grid"
    except KeyError:
        pass

    tabela.alignment = WD_TABLE_ALIGNMENT.CENTER
    aplicar_bordas_tabela(tabela)

    larguras = [
        2100,  # Escola
        1400,  # CNPJ da Escola
        1200,  # Nº do Contrato
        2400,  # Item Rescindido
        1100,  # Quantidade
        1300,  # Valor do Item
    ]

    for indice_linha, linha_dados in enumerate(dados_tabela):
        linha = tabela.add_row()

        for indice_coluna, valor in enumerate(linha_dados):
            celula = linha.cells[indice_coluna]
            celula.text = str(valor)
            definir_largura_coluna(celula, larguras[indice_coluna])

            if indice_linha == 0:
                formatar_celula_tabela(
                    celula,
                    negrito=True,
                    fundo="D9D9D9",
                    alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
                    tamanho_fonte=9,
                )
            else:
                alinhamento = WD_ALIGN_PARAGRAPH.LEFT if indice_coluna in [0, 3] else WD_ALIGN_PARAGRAPH.CENTER
                formatar_celula_tabela(
                    celula,
                    negrito=False,
                    fundo=None,
                    alinhamento=alinhamento,
                    tamanho_fonte=9,
                )

    paragrafo_anexo = encontrar_paragrafo_placeholder(documento, "ANEXO I")

    if paragrafo_anexo:
        paragrafo_anexo._p.addnext(tabela._tbl)
    else:
        documento.add_paragraph("ANEXO I - RELAÇÃO DE CONTRATOS E ITENS")
        documento.paragraphs[-1]._p.addnext(tabela._tbl)


def obter_ultimo_distrato_contrato(contrato):
    return (
        DistratoContrato.objects.filter(contrato=contrato)
        .prefetch_related("itens", "itens__contrato_item", "itens__contrato_item__item")
        .order_by("-criado_em")
        .first()
    )


def montar_documento_rescisao_total_word(contrato):
    contrato = (
        ContratoGerado.objects.select_related(
            "pregao",
            "escola",
            "escola__municipio",
            "fornecedor",
        )
        .prefetch_related("pregao__municipios")
        .get(id=contrato.id)
    )

    if contrato.status not in [
        ContratoGerado.STATUS_DISTRATADO,
        ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
    ]:
        raise ValueError("O termo de rescisão só pode ser gerado para contrato distratado ou parcialmente distratado.")

    ultimo_distrato = obter_ultimo_distrato_contrato(contrato)

    if ultimo_distrato:
        itens = (
            DistratoContratoItem.objects.filter(distrato=ultimo_distrato)
            .select_related("contrato_item", "contrato_item__item")
            .order_by("contrato_item__item__nome_item")
        )
        data_distrato = ultimo_distrato.data_distrato
        motivo_distrato = ultimo_distrato.motivo_distrato
        tipo_distrato = ultimo_distrato.tipo
    else:
        # Compatibilidade com distratos totais registrados antes da criação
        # dos modelos DistratoContrato/DistratoContratoItem.
        itens = (
            ContratoItemGerado.objects.filter(contrato=contrato)
            .select_related("item", "contrato", "contrato__fornecedor")
            .order_by("item__nome_item")
        )
        data_distrato = contrato.data_distrato or timezone.localdate()
        motivo_distrato = contrato.motivo_distrato or "motivo registrado no sistema"
        tipo_distrato = DistratoContrato.TIPO_TOTAL

    pregao = contrato.pregao
    escola = contrato.escola
    fornecedor = contrato.fornecedor
    municipio = escola.municipio
    municipio_uf = f"{municipio.nome}/{municipio.uf}" if municipio and municipio.uf else (municipio.nome if municipio else "")

    if tipo_distrato == DistratoContrato.TIPO_PARCIAL:
        modelo_nome = "modelo_termo_rescisao_parcial.docx"
    else:
        modelo_nome = "modelo_termo_rescisao_total.docx"

    modelo_path = (
        Path(settings.BASE_DIR)
        / "modelos"
        / "distratos"
        / modelo_nome
    )

    if not modelo_path.exists():
        raise FileNotFoundError(
            f"Modelo de termo de rescisão não encontrado em modelos/distratos/{modelo_nome}"
        )

    documento = Document(modelo_path)
    corrigir_margens_documento(documento)

    numero_pregao = f"{pregao.numero}/{pregao.ano}"
    data_extenso = data_por_extenso(data_distrato)
    lista_escolas = f"{escola.nome_escola} (CNPJ {escola.cnpj})"
    endereco_escola = f"{escola.endereco}"
    if getattr(escola, "numero", ""):
        endereco_escola += f", nº {escola.numero}"
    if getattr(escola, "bairro", ""):
        endereco_escola += f", {escola.bairro}"
    if escola.municipio:
        endereco_escola += f", {municipio_uf}"

    substituicoes = {
        "[000/2026]": numero_pregao,
        "[000/202X]": numero_pregao,
        "[NOME DA EMPRESA]": fornecedor.razao_social or "",
        "[00.000.000/0000-00]": fornecedor.cnpj or "",
        "[Data]": data_extenso,
        "[motivo: ex: impossibilidade de manutenção dos preços/logística]": motivo_distrato or "motivo registrado no sistema",
        "[Município - UF]": municipio_uf,
        "[Dia] de [Mês] de 2026": data_extenso,
        "[Dia]": str(data_distrato.day),
        "[Mês]": data_distrato.strftime("%B"),
        "[Listar todas as escolas envolvidas]": lista_escolas,
        "Escola A (CNPJ...);": lista_escolas + ";",
        "Escola B (CNPJ...);": "",
        "Escola C (CNPJ...);": "",
        "[Estadual/Municipal]": "Estadual",

        "___/202__": contrato.numero_contrato or "",
        "___/2025": contrato.numero_contrato or "",
        "___/202__": contrato.numero_contrato or "",
        "Pregão Presencial nº ___/202__": f"Pregão Presencial nº {numero_pregao}",
        "Processo Administrativo nº ___/202__": f"Processo Administrativo nº {numero_pregao}",
        "(Nome da Escola/Unidade Executora)": escola.nome_escola or "",
        "CNPJ nº __________": f"CNPJ nº {escola.cnpj or ''}",
        "com sede à __________________________": f"com sede à {endereco_escola}",
        "Sr.(a) ________________________": f"Sr.(a) {escola.presidente_cdce or ''}",
        "ALIMEX LTDA": fornecedor.razao_social or "",
        "inscrita no CNPJ nº __________": f"inscrita no CNPJ nº {fornecedor.cnpj or ''}",
        "neste ato representada por ____________________________": f"neste ato representada por {fornecedor.representante_legal or ''}",
        "Contrato nº ___/2025": f"Contrato nº {contrato.numero_contrato or ''}",
        "CONTRATO Nº ___/202__": f"CONTRATO Nº {contrato.numero_contrato or ''}",
        "ITEM ___": "item(ns) relacionado(s) no Anexo I",
        "item ___": "item(ns) relacionado(s) no Anexo I",
        "R$ _________": formatar_moeda_br(ultimo_distrato.valor_total if ultimo_distrato else contrato.valor_total),
        "Local e data.": f"{municipio_uf}, {data_extenso}.",
        "Nome do(a) Diretor(a)": escola.presidente_cdce or "Nome do(a) Diretor(a)",
        "Representante Legal": fornecedor.representante_legal or "Representante Legal",
    }

    substituir_placeholders_documento(documento, substituicoes)

    # Remove exemplos de escolas e tabelas originais do modelo para evitar dados fictícios no termo gerado.
    for paragrafo in list(documento.paragraphs):
        texto = paragrafo.text or ""
        if "Escola B" in texto or "Escola C" in texto:
            remover_paragrafo(paragrafo)

    remover_tabelas_documento(documento)
    inserir_tabela_rescisao_no_documento(documento, contrato, itens)

    placeholders_pendentes = encontrar_placeholders_pendentes_documento(documento)

    if placeholders_pendentes:
        lista_pendentes = ", ".join(placeholders_pendentes)
        raise ValueError(
            f"O termo de rescisão ainda possui campos não preenchidos: {lista_pendentes}."
        )

    return documento


@login_required
def gerar_termo_rescisao_word(request, contrato_id):
    contrato = get_object_or_404(
        ContratoGerado.objects.select_related(
            "pregao",
            "escola",
            "escola__municipio",
            "fornecedor",
        ),
        id=contrato_id,
    )

    if not usuario_pode_acessar_contrato(request, contrato):
        return redirect("documentos:contratos_gerados")


    try:
        documento = montar_documento_rescisao_total_word(contrato)
    except FileNotFoundError as erro:
        messages.error(request, str(erro))
        return redirect("documentos:contratos_gerados")
    except ValueError as erro:
        messages.error(request, str(erro))
        return redirect("documentos:contratos_gerados")

    arquivo_saida = BytesIO()
    documento.save(arquivo_saida)
    arquivo_saida.seek(0)

    nome_arquivo = (
        f"Termo_Rescisao_{contrato.numero_contrato}_{contrato.escola.nome_escola}_{contrato.fornecedor.razao_social}"
        .replace("/", "-")
        .replace("\\", "-")
        .replace(":", "-")
    )

    response = HttpResponse(
        arquivo_saida.getvalue(),
        content_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )
    response["Content-Disposition"] = f'attachment; filename="{nome_arquivo}.docx"'

    return response


@login_required
def gerar_termo_rescisao_pdf(request, contrato_id):
    contrato = get_object_or_404(
        ContratoGerado.objects.select_related(
            "pregao",
            "escola",
            "escola__municipio",
            "fornecedor",
        ),
        id=contrato_id,
    )

    if not usuario_pode_acessar_contrato(request, contrato):
        return redirect("documentos:contratos_gerados")


    libreoffice = encontrar_libreoffice()

    if not libreoffice:
        messages.error(
            request,
            "LibreOffice não encontrado. Instale o LibreOffice ou verifique se o comando libreoffice/soffice está disponível no PATH.",
        )
        return redirect("documentos:contratos_gerados")

    try:
        documento = montar_documento_rescisao_total_word(contrato)
    except FileNotFoundError as erro:
        messages.error(request, str(erro))
        return redirect("documentos:contratos_gerados")
    except ValueError as erro:
        messages.error(request, str(erro))
        return redirect("documentos:contratos_gerados")

    nome_base = (
        f"Termo_Rescisao_{contrato.numero_contrato}_{contrato.escola.nome_escola}_{contrato.fornecedor.razao_social}"
        .replace("/", "-")
        .replace("\\", "-")
        .replace(":", "-")
    )

    with tempfile.TemporaryDirectory() as pasta_temp:
        pasta_temp_path = Path(pasta_temp)

        caminho_docx = pasta_temp_path / f"{nome_base}.docx"
        caminho_pdf = pasta_temp_path / f"{nome_base}.pdf"

        documento.save(caminho_docx)

        comando = [
            libreoffice,
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            str(pasta_temp_path),
            str(caminho_docx),
        ]

        try:
            resultado = subprocess.run(
                comando,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                timeout=60,
            )
        except subprocess.TimeoutExpired:
            messages.error(
                request,
                "O LibreOffice demorou muito para converter o termo de rescisão em PDF.",
            )
            return redirect("documentos:contratos_gerados")

        if resultado.returncode != 0:
            messages.error(
                request,
                f"Erro ao converter termo de rescisão para PDF pelo LibreOffice: {resultado.stderr or resultado.stdout}",
            )
            return redirect("documentos:contratos_gerados")

        if not caminho_pdf.exists():
            arquivos_pdf = list(pasta_temp_path.glob("*.pdf"))

            if arquivos_pdf:
                caminho_pdf = arquivos_pdf[0]
            else:
                messages.error(
                    request,
                    "O LibreOffice não gerou o arquivo PDF esperado.",
                )
                return redirect("documentos:contratos_gerados")

        pdf_bytes = caminho_pdf.read_bytes()

    response = HttpResponse(
        pdf_bytes,
        content_type="application/pdf",
    )
    response["Content-Disposition"] = f'attachment; filename="{nome_base}.pdf"'

    return response


# ============================================================
# CHAMADA PÚBLICA - CONTRATOS POR ESCOLA E FORNECEDOR
# ============================================================

def obter_cpf_cnpj_fornecedor_chamada(fornecedor):
    if not fornecedor:
        return ""

    tipo = getattr(fornecedor, "tipo_fornecedor_chamada", "")

    if tipo == getattr(Fornecedor, "TIPO_INDIVIDUAL", "individual"):
        return (
            getattr(fornecedor, "cpf_fornecedor_individual", "")
            or getattr(fornecedor, "cpf_representante", "")
            or getattr(fornecedor, "cnpj", "")
            or ""
        )

    return (
        getattr(fornecedor, "cnpj", "")
        or getattr(fornecedor, "cpf_fornecedor_individual", "")
        or getattr(fornecedor, "cpf_representante", "")
        or ""
    )


def obter_representante_fornecedor_chamada(fornecedor):
    return (
        getattr(fornecedor, "representante_legal", "")
        or getattr(fornecedor, "razao_social", "")
        or ""
    )


def obter_rg_fornecedor_chamada(fornecedor):
    return getattr(fornecedor, "rg_representante", "") or ""


def obter_cpf_representante_fornecedor_chamada(fornecedor):
    return (
        getattr(fornecedor, "cpf_representante", "")
        or getattr(fornecedor, "cpf_fornecedor_individual", "")
        or ""
    )


def obter_saldo_resultado_chamada_para_contrato(resultado):
    """
    Saldo da adjudicação PRINCIPAL ainda não convertido em contrato.

    Para Chamada Pública, um distrato não devolve a quantidade ao fornecedor
    original: a quantidade liberada fica disponível para nova adjudicação ao
    Cadastro Reserva. Por isso contamos contratos gerados e distratados como
    consumo histórico da adjudicação principal; apenas contratos cancelados
    devolvem saldo ao resultado original.
    """
    total_contratado = (
        ContratoItemGerado.objects.filter(
            contrato__pregao=resultado.pregao,
            contrato__fornecedor=resultado.fornecedor,
            contrato__status__in=[
                ContratoGerado.STATUS_GERADO,
                ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
                ContratoGerado.STATUS_DISTRATADO,
            ],
            item=resultado.item,
            adjudicacao_reserva__isnull=True,
        )
        .aggregate(total=Sum("quantidade_contratada"))
        .get("total")
    ) or Decimal("0")

    saldo = resultado.quantidade_adjudicada - total_contratado

    if saldo < 0:
        return Decimal("0")

    return saldo


def obter_saldo_quantitativo_escola_chamada(quantitativo):
    """
    Saldo efetivamente ativo do quantitativo da escola.

    Contratos parcialmente distratados consomem somente a quantidade ainda
    ativa. Contratos totalmente distratados e cancelados não consomem saldo.
    """
    itens_contrato = (
        ContratoItemGerado.objects.filter(
            quantitativo_escola=quantitativo,
            contrato__status__in=[
                ContratoGerado.STATUS_GERADO,
                ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
            ],
        )
        .prefetch_related("distratos")
    )

    total_ativo = Decimal("0")

    for item_contrato in itens_contrato:
        quantidade_distratada = (
            item_contrato.distratos.aggregate(
                total=Sum("quantidade_distratada")
            ).get("total")
            or Decimal("0")
        )

        quantidade_ativa = (
            item_contrato.quantidade_contratada - quantidade_distratada
        )

        if quantidade_ativa > 0:
            total_ativo += quantidade_ativa

    saldo = quantitativo.quantidade - total_ativo

    if saldo < 0:
        return Decimal("0")

    return saldo


def obter_saldo_adjudicacao_reserva_para_contrato(adjudicacao):
    """
    Quantidade adjudicada ao Cadastro Reserva que ainda não virou contrato.

    Um eventual distrato posterior do contrato do próprio fornecedor reserva
    não reabre automaticamente essa adjudicação.
    """
    total_contratado = (
        ContratoItemGerado.objects.filter(
            adjudicacao_reserva=adjudicacao,
            contrato__status__in=[
                ContratoGerado.STATUS_GERADO,
                ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
                ContratoGerado.STATUS_DISTRATADO,
            ],
        )
        .aggregate(total=Sum("quantidade_contratada"))
        .get("total")
    ) or Decimal("0")

    saldo = adjudicacao.quantidade_adjudicada - total_contratado

    if saldo < 0:
        return Decimal("0")

    return saldo


def montar_contratos_chamada_publica_possiveis(pregao):
    quantitativos = list(
        QuantitativoEscola.objects.filter(
            pregao=pregao,
            quantidade__gt=0,
        )
        .select_related("escola", "escola__municipio", "item")
        .order_by("escola__nome_escola", "item__nome_item")
    )

    quantitativo_por_escola_item = {
        (quantitativo.escola_id, quantitativo.item_id): quantitativo
        for quantitativo in quantitativos
    }

    saldo_escola_por_quantitativo = {
        quantitativo.id: obter_saldo_quantitativo_escola_chamada(quantitativo)
        for quantitativo in quantitativos
    }

    escolas_dict = {}
    total_contratos = 0
    total_itens = 0
    valor_total_geral = Decimal("0")

    def adicionar_item(
        quantitativo,
        fornecedor,
        item,
        marca,
        unidade,
        quantidade_contratar,
        saldo_origem,
        valor_unitario,
        origem_tipo,
        origem_id,
        adjudicacao_reserva=None,
    ):
        nonlocal total_contratos, total_itens, valor_total_geral

        if quantidade_contratar <= 0:
            return

        escola = quantitativo.escola
        valor_total_item = quantidade_contratar * valor_unitario

        if escola.id not in escolas_dict:
            escolas_dict[escola.id] = {
                "escola": escola,
                "fornecedores": {},
                "valor_total_escola": Decimal("0"),
            }

        escola_grupo = escolas_dict[escola.id]

        if fornecedor.id not in escola_grupo["fornecedores"]:
            escola_grupo["fornecedores"][fornecedor.id] = {
                "fornecedor": fornecedor,
                "itens": [],
                "valor_total_contrato": Decimal("0"),
            }
            total_contratos += 1

        fornecedor_grupo = escola_grupo["fornecedores"][fornecedor.id]

        fornecedor_grupo["itens"].append(
            {
                "origem_tipo": origem_tipo,
                "origem_id": origem_id,
                "resultado_id": origem_id if origem_tipo == "principal" else "",
                "adjudicacao_reserva_id": (
                    adjudicacao_reserva.id
                    if adjudicacao_reserva
                    else ""
                ),
                "quantitativo_escola_id": quantitativo.id,
                "item": item,
                "marca": marca or "",
                "unidade": unidade,
                "quantidade_contratar": quantidade_contratar,
                "quantidade_escola": quantitativo.quantidade,
                "saldo_escola": saldo_escola_por_quantitativo.get(
                    quantitativo.id,
                    Decimal("0"),
                ),
                "saldo_resultado": saldo_origem,
                "valor_unitario": valor_unitario,
                "valor_total_item": valor_total_item,
                "eh_cadastro_reserva": origem_tipo == "reserva",
                "classificacao_reserva": (
                    adjudicacao_reserva.cadastro_reserva.ordem_classificacao
                    if adjudicacao_reserva
                    else None
                ),
            }
        )

        fornecedor_grupo["valor_total_contrato"] += valor_total_item
        escola_grupo["valor_total_escola"] += valor_total_item
        valor_total_geral += valor_total_item
        total_itens += 1

    # 1. Adjudicações do Cadastro Reserva têm escola definida pelo contrato
    # distratado e devem ocupar primeiro o saldo devolvido daquela escola.
    adjudicacoes_reserva = (
        AdjudicacaoReservaChamadaPublica.objects.filter(
            pregao=pregao,
            status=AdjudicacaoReservaChamadaPublica.STATUS_REGISTRADO,
        )
        .select_related(
            "fornecedor_reserva",
            "item",
            "pregao_item",
            "escola",
            "cadastro_reserva",
        )
        .order_by("escola__nome_escola", "pregao_item__ordem", "criado_em")
    )

    for adjudicacao in adjudicacoes_reserva:
        quantitativo = quantitativo_por_escola_item.get(
            (adjudicacao.escola_id, adjudicacao.item_id)
        )

        if not quantitativo:
            continue

        saldo_escola = saldo_escola_por_quantitativo.get(
            quantitativo.id,
            Decimal("0"),
        )
        saldo_adjudicacao = obter_saldo_adjudicacao_reserva_para_contrato(
            adjudicacao
        )

        quantidade_contratar = min(saldo_escola, saldo_adjudicacao)

        if quantidade_contratar <= 0:
            continue

        adicionar_item(
            quantitativo=quantitativo,
            fornecedor=adjudicacao.fornecedor_reserva,
            item=adjudicacao.item,
            marca=adjudicacao.marca,
            unidade=adjudicacao.item.get_unidade_medida_display(),
            quantidade_contratar=quantidade_contratar,
            saldo_origem=saldo_adjudicacao,
            valor_unitario=adjudicacao.valor_unitario,
            origem_tipo="reserva",
            origem_id=adjudicacao.id,
            adjudicacao_reserva=adjudicacao,
        )

        saldo_escola_por_quantitativo[quantitativo.id] = (
            saldo_escola - quantidade_contratar
        )

    # 2. Depois distribuímos adjudicações principais ainda não contratadas.
    resultados = list(
        ResultadoChamadaPublicaItem.objects.filter(
            pregao=pregao,
            status=ResultadoChamadaPublicaItem.STATUS_REGISTRADO,
        )
        .select_related("fornecedor", "item", "pregao_item", "projeto_item")
        .order_by("item__nome_item", "fornecedor__razao_social", "pregao_item__ordem")
    )

    resultados_por_item = {}

    for resultado in resultados:
        saldo_resultado = obter_saldo_resultado_chamada_para_contrato(resultado)

        if saldo_resultado <= 0:
            continue

        resultados_por_item.setdefault(resultado.item_id, []).append(
            {
                "resultado": resultado,
                "saldo_disponivel": saldo_resultado,
            }
        )

    for quantitativo in quantitativos:
        saldo_escola = saldo_escola_por_quantitativo.get(
            quantitativo.id,
            Decimal("0"),
        )

        if saldo_escola <= 0:
            continue

        opcoes_resultado = resultados_por_item.get(quantitativo.item_id, [])

        for opcao in opcoes_resultado:
            if saldo_escola <= 0:
                break

            resultado = opcao["resultado"]
            saldo_resultado = opcao["saldo_disponivel"]

            if saldo_resultado <= 0:
                continue

            quantidade_contratar = min(saldo_escola, saldo_resultado)

            if quantidade_contratar <= 0:
                continue

            adicionar_item(
                quantitativo=quantitativo,
                fornecedor=resultado.fornecedor,
                item=resultado.item,
                marca=resultado.projeto_item.marca or "",
                unidade=resultado.item.get_unidade_medida_display(),
                quantidade_contratar=quantidade_contratar,
                saldo_origem=saldo_resultado,
                valor_unitario=resultado.valor_unitario,
                origem_tipo="principal",
                origem_id=resultado.id,
            )

            saldo_escola -= quantidade_contratar
            opcao["saldo_disponivel"] -= quantidade_contratar

        saldo_escola_por_quantitativo[quantitativo.id] = saldo_escola

    escolas_contratos = []

    for escola_grupo in escolas_dict.values():
        fornecedores_lista = sorted(
            escola_grupo["fornecedores"].values(),
            key=lambda grupo: grupo["fornecedor"].razao_social,
        )

        escolas_contratos.append(
            {
                "escola": escola_grupo["escola"],
                "fornecedores": fornecedores_lista,
                "valor_total_escola": escola_grupo["valor_total_escola"],
            }
        )

    escolas_contratos = sorted(
        escolas_contratos,
        key=lambda grupo: grupo["escola"].nome_escola,
    )

    return {
        "escolas_contratos": escolas_contratos,
        "total_contratos": total_contratos,
        "total_itens": total_itens,
        "valor_total_geral": valor_total_geral,
    }


@login_required
def contratos_chamada_publica(request):
    if usuario_eh_consulta_escola(request):
        messages.error(request, "Seu perfil permite apenas consultar contratos e documentos. A geração de contratos da Chamada Pública não está disponível para usuários Consulta/Escola.")
        return redirect("documentos:resultado_chamada_publica")

    chamadas = (
        Pregao.objects.filter(tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA)
        .prefetch_related("municipios")
        .order_by("-ano", "-numero")
    )

    pregao_id = request.GET.get("pregao")

    if pregao_id:
        return redirect("documentos:contratos_chamada_publica_pregao", pregao_id=pregao_id)

    return render(
        request,
        "documentos/contratos_chamada_publica.html",
        {
            "chamadas": chamadas,
            "pregao": None,
            "escolas_contratos": [],
            "total_contratos": 0,
            "total_itens": 0,
            "valor_total_geral": Decimal("0"),
        },
    )


def _chamada_formatar_base_contratos(dados):
    """Formata apenas os dados de exibição, preservando Decimal nos cálculos."""
    for escola_grupo in dados["escolas_contratos"]:
        escola_grupo["valor_total_escola_br"] = formatar_moeda_br(
            escola_grupo["valor_total_escola"]
        )
        for grupo in escola_grupo["fornecedores"]:
            grupo["valor_total_contrato_br"] = formatar_moeda_br(
                grupo["valor_total_contrato"]
            )
            grupo["total_itens_br"] = formatar_quantidade_contrato_br(
                len(grupo["itens"])
            )
            origens = {item["origem_tipo"] for item in grupo["itens"]}
            grupo["origem_resumo"] = (
                "Principal e Cadastro Reserva"
                if origens == {"principal", "reserva"}
                else "Cadastro Reserva" if "reserva" in origens
                else "Adjudicação principal"
            )
            grupo["documento_fornecedor"] = obter_cpf_cnpj_fornecedor_chamada(
                grupo["fornecedor"]
            )
            grupo["representante_fornecedor"] = obter_representante_fornecedor_chamada(
                grupo["fornecedor"]
            )
            grupo["cpf_representante_fornecedor"] = obter_cpf_representante_fornecedor_chamada(
                grupo["fornecedor"]
            )
            for item in grupo["itens"]:
                for campo in ("saldo_escola", "saldo_resultado", "quantidade_contratar"):
                    item[f"{campo}_br"] = formatar_quantidade_contrato_br(item[campo])
                for campo in ("valor_unitario", "valor_total_item"):
                    item[f"{campo}_br"] = formatar_moeda_br(item[campo])

    dados["total_escolas_br"] = formatar_quantidade_contrato_br(len(dados["escolas_contratos"]))
    dados["total_contratos_br"] = formatar_quantidade_contrato_br(dados["total_contratos"])
    dados["total_itens_br"] = formatar_quantidade_contrato_br(dados["total_itens"])
    dados["valor_total_geral_br"] = formatar_moeda_br(dados["valor_total_geral"])
    return dados


def _chamada_validar_itens_contrato(pregao, escola, fornecedor, selecionados, obter_campo, formato_br):
    """
    Uma única validação para prévia e registro definitivo. Mantém as
    adjudicações principais e de reserva vinculadas aos registros de origem.
    Não grava no banco nem altera o estado do cadastro reserva.
    """
    itens = []
    erros = []
    chaves_selecionadas = set()
    quantidade_por_quantitativo = defaultdict(Decimal)
    quantidade_por_origem = defaultdict(Decimal)
    saldos_escola = {}
    saldos_origem = {}

    if not selecionados:
        return [], ["Selecione pelo menos um item para gerar o contrato."]

    for selecionado in selecionados:
        partes = str(selecionado or "").split("|")
        if len(partes) == 2:
            # Compatibilidade com páginas abertas antes da atualização.
            origem_tipo = "principal"
            origem_id, quantitativo_id = partes
        elif len(partes) == 3:
            origem_tipo, origem_id, quantitativo_id = partes
        else:
            erros.append("Um dos itens selecionados possui identificação inválida.")
            continue

        if (
            origem_tipo not in ("principal", "reserva")
            or not re.fullmatch(r"[1-9][0-9]*", origem_id)
            or not re.fullmatch(r"[1-9][0-9]*", quantitativo_id)
        ):
            erros.append("Um dos itens selecionados possui identificação inválida.")
            continue

        chave = f"{origem_tipo}|{origem_id}|{quantitativo_id}"
        if chave in chaves_selecionadas:
            erros.append("Um dos itens foi selecionado mais de uma vez.")
            continue
        chaves_selecionadas.add(chave)

        adjudicacao_reserva = None
        classificacao_reserva = None
        try:
            if origem_tipo == "principal":
                resultado = get_object_or_404(
                    ResultadoChamadaPublicaItem.objects.select_related(
                        "pregao", "fornecedor", "item", "projeto_item"
                    ),
                    id=origem_id,
                    pregao=pregao,
                    fornecedor=fornecedor,
                    status=ResultadoChamadaPublicaItem.STATUS_REGISTRADO,
                )
                item_origem = resultado.item
                marca = resultado.projeto_item.marca or ""
                valor_unitario = resultado.valor_unitario
                saldo_origem = obter_saldo_resultado_chamada_para_contrato(resultado)
            else:
                adjudicacao_reserva = get_object_or_404(
                    AdjudicacaoReservaChamadaPublica.objects.select_related(
                        "pregao", "fornecedor_reserva", "item", "escola", "cadastro_reserva"
                    ),
                    id=origem_id,
                    pregao=pregao,
                    fornecedor_reserva=fornecedor,
                    escola=escola,
                    status=AdjudicacaoReservaChamadaPublica.STATUS_REGISTRADO,
                )
                item_origem = adjudicacao_reserva.item
                marca = adjudicacao_reserva.marca or ""
                valor_unitario = adjudicacao_reserva.valor_unitario
                saldo_origem = obter_saldo_adjudicacao_reserva_para_contrato(adjudicacao_reserva)
                classificacao_reserva = adjudicacao_reserva.cadastro_reserva.ordem_classificacao

            quantitativo = get_object_or_404(
                QuantitativoEscola.objects.select_related("item", "escola"),
                id=quantitativo_id,
                pregao=pregao,
                escola=escola,
                item=item_origem,
            )
        except Http404:
            erros.append(
                "Um dos itens selecionados não está mais disponível para esta "
                "Chamada Pública, escola e fornecedor. Atualize a seleção."
            )
            continue

        campo_quantidade = f"quantidade_{origem_tipo}_{origem_id}_{quantitativo_id}"
        quantidade_texto = (obter_campo(campo_quantidade) or "").strip()
        if not quantidade_texto and origem_tipo == "principal":
            quantidade_texto = (
                obter_campo(f"quantidade_{origem_id}_{quantitativo_id}") or ""
            ).strip()

        if not quantidade_texto:
            erros.append(f"Informe a quantidade do item {item_origem.nome_item}.")
            continue
        try:
            if formato_br:
                quantidade = converter_quantidade_contrato(quantidade_texto, formato_br=True)
            else:
                # A tela anterior da Chamada já enviava milhares com ponto.
                quantidade = converter_decimal_brasileiro(quantidade_texto)
                if not quantidade.is_finite():
                    raise InvalidOperation
        except (InvalidOperation, ValueError):
            erros.append(f"A quantidade do item {item_origem.nome_item} é inválida.")
            continue

        if quantidade <= 0:
            erros.append(f"A quantidade do item {item_origem.nome_item} deve ser maior que zero.")
            continue

        chave_origem = (origem_tipo, origem_id)
        saldo_escola = saldos_escola.setdefault(
            quantitativo.id, obter_saldo_quantitativo_escola_chamada(quantitativo)
        )
        saldo_origem = saldos_origem.setdefault(chave_origem, saldo_origem)
        saldo_disponivel = max(
            Decimal("0"),
            min(
                saldo_escola - quantidade_por_quantitativo[quantitativo.id],
                saldo_origem - quantidade_por_origem[chave_origem],
            ),
        )

        if quantidade > saldo_disponivel:
            erros.append(
                f"A quantidade do item {item_origem.nome_item} ultrapassa o saldo "
                f"disponível. Saldo disponível: {formatar_quantidade_contrato_br(saldo_disponivel)}."
            )
            continue

        # O DecimalField de quantidade aceita até três casas. Não deixar o
        # banco arredondar uma quantidade diferente da que foi conferida.
        if quantidade != quantidade.quantize(Decimal("0.001")):
            erros.append(
                f"A quantidade do item {item_origem.nome_item} deve ter no máximo três casas decimais."
            )
            continue

        quantidade_por_quantitativo[quantitativo.id] += quantidade
        quantidade_por_origem[chave_origem] += quantidade
        itens.append({
            "chave": chave,
            "campo_quantidade": campo_quantidade,
            "origem_tipo": origem_tipo,
            "origem_id": origem_id,
            "chave_origem": chave_origem,
            "quantitativo": quantitativo,
            "item": item_origem,
            "marca": marca,
            "unidade": item_origem.get_unidade_medida_display(),
            "quantidade": quantidade,
            "saldo_escola": saldo_escola,
            "saldo_origem": saldo_origem,
            "saldo_disponivel": saldo_disponivel,
            "valor_unitario": valor_unitario,
            "valor_total": quantidade * valor_unitario,
            "adjudicacao_reserva": adjudicacao_reserva,
            "classificacao_reserva": classificacao_reserva,
        })

    for item in itens:
        item["saldo_apos_contrato"] = max(
            Decimal("0"),
            min(
                item["saldo_escola"] - quantidade_por_quantitativo[item["quantitativo"].id],
                item["saldo_origem"] - quantidade_por_origem[item["chave_origem"]],
            ),
        )
        for campo in ("quantidade", "saldo_escola", "saldo_origem", "saldo_disponivel", "saldo_apos_contrato"):
            item[f"{campo}_br"] = formatar_quantidade_contrato_br(item[campo])
        for campo in ("valor_unitario", "valor_total"):
            item[f"{campo}_br"] = formatar_moeda_br(item[campo])

    return itens, erros


def _chamada_snapshot_previa_contrato(pregao, escola, fornecedor, usuario, itens):
    """Dados conferidos pelo usuário, assinados para a confirmação definitiva."""
    return {
        "pregao_id": str(pregao.id),
        "escola_id": str(escola.id),
        "fornecedor_id": str(fornecedor.id),
        "usuario_id": str(usuario.pk),
        "itens": [
            {
                "chave": item["chave"],
                "campo_quantidade": item["campo_quantidade"],
                "quantidade": item["quantidade_br"],
                "valor_unitario": item["valor_unitario_br"],
                "marca": item["marca"],
                "unidade": item["unidade"],
                "saldo_escola": item["saldo_escola_br"],
                "saldo_origem": item["saldo_origem_br"],
                "saldo_apos_contrato": item["saldo_apos_contrato_br"],
            }
            for item in itens
        ],
    }


def _chamada_renderizar_previa_contrato(request, pregao, escola, fornecedor, itens):
    dados = _chamada_snapshot_previa_contrato(pregao, escola, fornecedor, request.user, itens)
    token = signing.dumps(dados, salt="documentos.previa_contrato_chamada_publica", compress=True)
    valor_total = sum((item["valor_total"] for item in itens), Decimal("0"))

    return render(
        request,
        "documentos/previa_contrato_chamada_publica.html",
        {
            "pregao": pregao,
            "escola": escola,
            "fornecedor": fornecedor,
            "documento_fornecedor": obter_cpf_cnpj_fornecedor_chamada(fornecedor),
            "representante_fornecedor": obter_representante_fornecedor_chamada(fornecedor),
            "cpf_representante_fornecedor": obter_cpf_representante_fornecedor_chamada(fornecedor),
            "itens_contrato": itens,
            "valor_total_contrato_br": formatar_moeda_br(valor_total),
            "previa_token": token,
        },
    )


def _chamada_registrar_contrato_conferido(pregao, escola, fornecedor, itens):
    """Registra todos os itens de uma vez, dentro de uma transação."""
    valor_total_contrato = sum((item["valor_total"] for item in itens), Decimal("0"))
    numero_sequencial, ano_contrato, numero_contrato = gerar_numero_contrato_por_escola_ano(
        escola, pregao.ano
    )
    contrato = ContratoGerado.objects.create(
        pregao=pregao,
        escola=escola,
        fornecedor=fornecedor,
        numero_contrato=numero_contrato,
        numero_sequencial=numero_sequencial,
        ano_contrato=ano_contrato,
        valor_total=valor_total_contrato,
        status=ContratoGerado.STATUS_GERADO,
    )
    cadastros_reserva_afetados = set()
    for item in itens:
        ContratoItemGerado.objects.create(
            contrato=contrato,
            quantitativo_escola=item["quantitativo"],
            item=item["item"],
            marca=item["marca"],
            unidade=item["unidade"],
            quantidade_contratada=item["quantidade"],
            valor_unitario=item["valor_unitario"],
            valor_total=item["valor_total"],
            adjudicacao_reserva=item["adjudicacao_reserva"],
        )
        if item["adjudicacao_reserva"] is not None:
            cadastros_reserva_afetados.add(item["adjudicacao_reserva"].cadastro_reserva_id)

    for cadastro_id in sorted(cadastros_reserva_afetados):
        cadastro_reserva = CadastroReservaChamadaPublica.objects.select_for_update().get(pk=cadastro_id)
        sincronizar_status_cadastro_reserva_pos_contrato(cadastro_reserva)
    return contrato


@login_required
def contratos_chamada_publica_pregao(request, pregao_id):
    if usuario_eh_consulta_escola(request):
        messages.error(request, "Seu perfil permite apenas consultar contratos e documentos. A geração de contratos da Chamada Pública não está disponível para usuários Consulta/Escola.")
        return redirect("documentos:resultado_chamada_publica")

    pregao = get_object_or_404(Pregao, id=pregao_id, tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA)

    def voltar_base():
        return redirect("documentos:contratos_chamada_publica_pregao", pregao_id=pregao.id)

    def mostrar_erros(erros):
        for erro in erros:
            messages.error(request, erro)
        return voltar_base()

    if request.method == "POST":
        if request.POST.get("etapa") == "confirmar":
            # A confirmação não aceita preços, quantidades ou origens soltas
            # vindas do navegador: recupera a seleção da prévia assinada.
            try:
                previa = signing.loads(
                    request.POST.get("previa_token", ""),
                    salt="documentos.previa_contrato_chamada_publica",
                    max_age=3600,
                )
                if (
                    previa["pregao_id"] != str(pregao.id)
                    or previa["usuario_id"] != str(request.user.pk)
                ):
                    raise signing.BadSignature
                selecionados = [item["chave"] for item in previa["itens"]]
                quantidades = {
                    item["campo_quantidade"]: item["quantidade"]
                    for item in previa["itens"]
                }
            except (signing.BadSignature, KeyError, TypeError, ValueError):
                return mostrar_erros(["A prévia do contrato é inválida ou expirou. Gere uma nova prévia."])

            try:
                with transaction.atomic():
                    # Serializa este fluxo por certame e escola antes de
                    # consultar os saldos e obter a numeração do contrato.
                    pregao = get_object_or_404(
                        Pregao.objects.select_for_update(),
                        pk=pregao.id,
                        tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA,
                    )
                    escola = get_object_or_404(
                        Escola.objects.select_for_update(), pk=previa["escola_id"]
                    )
                    fornecedor = get_object_or_404(Fornecedor, pk=previa["fornecedor_id"])
                    itens, erros = _chamada_validar_itens_contrato(
                        pregao, escola, fornecedor, selecionados, quantidades.get, True
                    )
                    if erros or not itens:
                        return mostrar_erros(erros or ["Nenhum item válido foi selecionado."])

                    dados_atuais = _chamada_snapshot_previa_contrato(
                        pregao, escola, fornecedor, request.user, itens
                    )
                    if dados_atuais != previa:
                        messages.warning(
                            request,
                            "Os dados ou saldos foram alterados após a prévia. Confira os valores atualizados antes de confirmar novamente.",
                        )
                        return _chamada_renderizar_previa_contrato(request, pregao, escola, fornecedor, itens)

                    _chamada_registrar_contrato_conferido(pregao, escola, fornecedor, itens)
            except Http404:
                return mostrar_erros(["A escola, o fornecedor ou a Chamada Pública não está mais disponível."])
            except IntegrityError:
                logger.exception("Erro ao registrar contrato da Chamada Pública %s", pregao_id)
                return mostrar_erros(["O contrato não pôde ser registrado. Atualize a seleção e tente novamente."])

            messages.success(request, "Contrato da Chamada Pública gerado com sucesso.")
            return redirect("documentos:contratos_gerados")

        # O POST inicial (inclusive de uma página antiga ainda aberta)
        # apenas gera a prévia. A numeração e o registro ocorrem na confirmação.
        selecionados = request.POST.getlist("selecionar_item")
        if not selecionados:
            return mostrar_erros(["Selecione pelo menos um item para gerar a prévia do contrato."])
        escola_id = request.POST.get("escola_id", "")
        fornecedor_id = request.POST.get("fornecedor_id", "")
        if not re.fullmatch(r"[1-9][0-9]*", escola_id) or not re.fullmatch(r"[1-9][0-9]*", fornecedor_id):
            return mostrar_erros(["A escola ou o fornecedor selecionado é inválido."])
        try:
            escola = get_object_or_404(Escola, id=escola_id)
            fornecedor = get_object_or_404(Fornecedor, id=fornecedor_id)
        except Http404:
            return mostrar_erros(["A escola ou o fornecedor selecionado não está mais disponível."])

        itens, erros = _chamada_validar_itens_contrato(
            pregao, escola, fornecedor, selecionados, request.POST.get,
            request.POST.get("formato_quantidade") == "br",
        )
        if erros or not itens:
            return mostrar_erros(erros or ["Nenhum item válido foi selecionado."])

        return _chamada_renderizar_previa_contrato(request, pregao, escola, fornecedor, itens)

    chamadas = (
        Pregao.objects.filter(tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA)
        .order_by("-ano", "-numero")
    )
    dados = _chamada_formatar_base_contratos(montar_contratos_chamada_publica_possiveis(pregao))
    return render(
        request,
        "documentos/contratos_chamada_publica.html",
        {"chamadas": chamadas, "pregao": pregao, **dados},
    )



def montar_documento_contrato_word(contrato):
    contrato = ContratoGerado.objects.select_related(
        "pregao",
        "escola",
        "escola__municipio",
        "fornecedor",
    ).get(id=contrato.id)

    itens = (
        ContratoItemGerado.objects.filter(contrato=contrato)
        .select_related("item", "contrato", "contrato__fornecedor")
        .order_by("item__nome_item")
    )

    pregao = contrato.pregao
    escola = contrato.escola
    fornecedor = contrato.fornecedor

    if getattr(pregao, "tipo_certame", "") == getattr(Pregao, "TIPO_CHAMADA_PUBLICA", "chamada_publica"):
        nome_modelo = "modelo_contrato_chamada_publica.docx"
    else:
        nome_modelo = "modelo_contrato_pregao.docx"

    modelo_path = (
        Path(settings.BASE_DIR)
        / "modelos"
        / "contratos"
        / nome_modelo
    )

    if not modelo_path.exists():
        raise FileNotFoundError(
            f"Modelo de contrato não encontrado em modelos/contratos/{nome_modelo}"
        )

    documento = Document(modelo_path)
    corrigir_margens_documento(documento)

    data_contrato = contrato.criado_em.date()
    data_formatada = data_por_extenso(data_contrato)
    data_contrato_abreviada = data_contrato.strftime("%d/%m/%Y")

    data_pesquisa_precos = getattr(
        pregao,
        "data_pesquisa_precos",
        None,
    )

    data_pesquisa_precos_formatada = (
        data_pesquisa_precos.strftime("%d/%m/%Y")
        if data_pesquisa_precos
        else ""
    )

    numero_pregao = f"{pregao.numero}/{pregao.ano}"
    numero_contrato = contrato.numero_contrato or f"{contrato.id:04d}/{pregao.ano}"

    municipio_nome = escola.municipio.nome if escola.municipio else ""
    municipio_uf = escola.municipio.uf if escola.municipio and escola.municipio.uf else "MT"

    municipios_certame = list(pregao.municipios.all().order_by("nome"))
    nomes_municipios = [municipio.nome for municipio in municipios_certame if municipio.nome]

    if not nomes_municipios:
        municipios_chamada = municipio_nome
    elif len(nomes_municipios) == 1:
        municipios_chamada = nomes_municipios[0]
    elif len(nomes_municipios) == 2:
        municipios_chamada = " e ".join(nomes_municipios)
    else:
        municipios_chamada = ", ".join(nomes_municipios[:-1]) + " e " + nomes_municipios[-1]

    substituicoes = {
        "0XX/202X": numero_contrato,
        "XX/202X": numero_contrato,

        "{{NUMERO_CONTRATO}}": numero_contrato,
        "{{DATA_CONTRATO_ABREVIADA}}": data_contrato_abreviada,
        "{{DATA_PESQUISA_PRECOS}}": data_pesquisa_precos_formatada,
        "{{NUMERO_PROCESSO}}": getattr(pregao, "numero_processo", "") or "",
        "{{ANO_CERTAME}}": str(pregao.ano or ""),
        "{{MUNICIPIOS_CHAMADA}}": municipios_chamada,
        "{{MUNICIPIO_CHAMADA}}": municipio_nome,
        "{{ESCOLA_MUNICIPIO_NOME}}": municipio_nome,

        "{{NÚMERO_PREGÃO}}": numero_pregao,
        "{{RAZAO_SOCIAL}}": fornecedor.razao_social or "",
        "{{CNPJ}}": obter_cpf_cnpj_fornecedor_chamada(fornecedor),
        "{{ENDERECO}}": fornecedor.endereco or "",
        "{{TELEFONE}}": fornecedor.telefone or "",
        "{{REPRESENTANTE}}": obter_representante_fornecedor_chamada(fornecedor),
        "{{RG}}": obter_rg_fornecedor_chamada(fornecedor),
        "{{ORGAO_EXPEDIDOR}}": fornecedor.orgao_expedidor_representante or "",
        "{{CPF}}": obter_cpf_representante_fornecedor_chamada(fornecedor),
        "{{E-MAIL}}": fornecedor.email or "",
        "{{BANCO_FORNECEDOR}}": fornecedor.nome_banco or "",
        "{{AGENCIA_FORNECEDOR}}": fornecedor.agencia or "",
        "{{CONTA_FORNECEDOR}}": fornecedor.conta_corrente or "",
        "{{PIX_FORNECEDOR}}": fornecedor.pix or "",

        "{{ESCOLA_NOME}}": escola.nome_escola or "",
        "{{ESCOLA_CNPJ}}": escola.cnpj or "",
        "{{ESCOLA_ENDERECO}}": escola.endereco or "",
        "{{ESCOLA_NUMERO}}": escola.numero or "",
        "{{BAIRRO_ESCOLA}}": escola.bairro or "",
        "{{ESCOLA_MUNICIPIO}}": f"{escola.municipio.nome}/{municipio_uf}",
        "{{PRESIDENTE}}": escola.presidente_cdce or "",
        "{{CDCE}}": escola.presidente_cdce or "",
        "{{RG_PRESIDENTE}}": escola.rg_presidente or "",
        "{{CPF_PRESIDENTE}}": escola.cpf_presidente or "",

        "{{DATA_FORMATADA}}": data_formatada,
        "{{VALOR_CONTRATO}}": formatar_moeda_br(contrato.valor_total),
        "{{VALOR_CONTRATO_EXTENSO}}": valor_por_extenso(contrato.valor_total),
    }

    substituir_placeholders_documento(documento, substituicoes)
    if nome_modelo == "modelo_contrato_chamada_publica.docx":
        _preencher_tabela_chamada(documento, contrato, itens)
    else:
        inserir_tabela_itens_no_documento(documento, "{{TABELA_ITENS}}", itens)

    placeholders_pendentes = encontrar_placeholders_pendentes_documento(documento)

    if placeholders_pendentes:
        lista_pendentes = ", ".join(placeholders_pendentes)
        raise ValueError(
            f"O contrato ainda possui campos não preenchidos: {lista_pendentes}."
        )

    return documento

@login_required
def gerar_contrato_word(request, contrato_id):
    contrato = get_object_or_404(
        ContratoGerado.objects.select_related(
            "pregao",
            "escola",
            "fornecedor",
        ),
        id=contrato_id,
    )

    if not usuario_pode_acessar_contrato(request, contrato):
        return redirect("documentos:contratos_gerados")

    if contrato.status in [
        ContratoGerado.STATUS_CANCELADO,
        ContratoGerado.STATUS_DISTRATADO,
    ]:
        messages.error(
            request,
            "Não é possível baixar Word de contrato cancelado ou distratado.",
        )
        return redirect("documentos:contratos_gerados")
    

    try:
        documento = montar_documento_contrato_word(contrato)
    except FileNotFoundError as erro:
        messages.error(request, str(erro))
        return redirect("documentos:contratos_pregao", pregao_id=contrato.pregao.id)
    except ValueError as erro:
        messages.error(request, str(erro))
        return redirect("documentos:contratos_pregao", pregao_id=contrato.pregao.id)

    arquivo_saida = BytesIO()
    documento.save(arquivo_saida)
    arquivo_saida.seek(0)

    nome_arquivo = (
        f"Contrato_{contrato.numero_contrato}_{contrato.escola.nome_escola}_{contrato.fornecedor.razao_social}"
        .replace("/", "-")
        .replace("\\", "-")
        .replace(":", "-")
    )

    response = HttpResponse(
        arquivo_saida.getvalue(),
        content_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )
    response["Content-Disposition"] = f'attachment; filename="{nome_arquivo}.docx"'

    return response

@login_required
def gerar_contrato_pdf(request, contrato_id):
    contrato = get_object_or_404(
        ContratoGerado.objects.select_related(
            "pregao",
            "escola",
            "fornecedor",
        ),
        id=contrato_id,
    )

    if not usuario_pode_acessar_contrato(request, contrato):
        return redirect("documentos:contratos_gerados")

    if contrato.status in [
        ContratoGerado.STATUS_CANCELADO,
        ContratoGerado.STATUS_DISTRATADO,
    ]:
        messages.error(
            request,
            "Não é possível baixar PDF de contrato cancelado ou distratado.",
        )
        return redirect("documentos:contratos_gerados")

    libreoffice = encontrar_libreoffice()

    if not libreoffice:
        messages.error(
            request,
            "LibreOffice não encontrado. Instale o LibreOffice ou verifique se o comando libreoffice/soffice está disponível no PATH.",
        )
        return redirect("documentos:contratos_pregao", pregao_id=contrato.pregao.id)

    try:
        documento = montar_documento_contrato_word(contrato)
    except FileNotFoundError as erro:
        messages.error(request, str(erro))
        return redirect("documentos:contratos_pregao", pregao_id=contrato.pregao.id)
    except ValueError as erro:
        messages.error(request, str(erro))
        return redirect("documentos:contratos_pregao", pregao_id=contrato.pregao.id)

    nome_base = (
        f"Contrato_{contrato.numero_contrato}_{contrato.escola.nome_escola}_{contrato.fornecedor.razao_social}"
        .replace("/", "-")
        .replace("\\", "-")
        .replace(":", "-")
    )

    with tempfile.TemporaryDirectory() as pasta_temp:
        pasta_temp_path = Path(pasta_temp)

        caminho_docx = pasta_temp_path / f"{nome_base}.docx"
        caminho_pdf = pasta_temp_path / f"{nome_base}.pdf"

        documento.save(caminho_docx)

        comando = [
            libreoffice,
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            str(pasta_temp_path),
            str(caminho_docx),
        ]

        try:
            resultado = subprocess.run(
                comando,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                timeout=60,
            )
        except subprocess.TimeoutExpired:
            messages.error(
                request,
                "O LibreOffice demorou muito para converter o contrato em PDF.",
            )
            return redirect("documentos:contratos_pregao", pregao_id=contrato.pregao.id)

        if resultado.returncode != 0:
            messages.error(
                request,
                f"Erro ao converter contrato para PDF pelo LibreOffice: {resultado.stderr or resultado.stdout}",
            )
            return redirect("documentos:contratos_pregao", pregao_id=contrato.pregao.id)

        if not caminho_pdf.exists():
            arquivos_pdf = list(pasta_temp_path.glob("*.pdf"))

            if arquivos_pdf:
                caminho_pdf = arquivos_pdf[0]
            else:
                messages.error(
                    request,
                    "O LibreOffice não gerou o arquivo PDF esperado.",
                )
                return redirect("documentos:contratos_pregao", pregao_id=contrato.pregao.id)

        pdf_bytes = caminho_pdf.read_bytes()

    response = HttpResponse(
        pdf_bytes,
        content_type="application/pdf",
    )
    response["Content-Disposition"] = f'attachment; filename="{nome_base}.pdf"'

    return response

@login_required
def contratos_gerados(request):
    contratos = (
        ContratoGerado.objects.select_related(
            "pregao",
            "escola",
            "escola__municipio",
            "fornecedor",
        )
        .all()
        .order_by("-criado_em")
    )

    contratos = aplicar_restricao_escola_contratos(request, contratos)

    pregao_id = request.GET.get("pregao")
    escola_id = request.GET.get("escola")
    fornecedor_id = request.GET.get("fornecedor")
    status = request.GET.get("status")
    data_inicio = request.GET.get("data_inicio")
    data_fim = request.GET.get("data_fim")

    if pregao_id:
        contratos = contratos.filter(pregao_id=pregao_id)

    # Para Consulta/Escola, não aceita trocar escola pelo parâmetro da URL.
    if escola_id and not usuario_eh_consulta_escola(request):
        contratos = contratos.filter(escola_id=escola_id)

    if fornecedor_id:
        contratos = contratos.filter(fornecedor_id=fornecedor_id)

    if status:
        contratos = contratos.filter(status=status)

    if data_inicio:
        contratos = contratos.filter(criado_em__date__gte=data_inicio)

    if data_fim:
        contratos = contratos.filter(criado_em__date__lte=data_fim)

    pregoes = (
        Pregao.objects.all()
        .prefetch_related("municipios")
        .order_by("-ano", "-numero")
    )
    pregoes = aplicar_restricao_escola_pregoes(request, pregoes)

    if usuario_eh_consulta_escola(request):
        escola_usuario = escola_vinculada_usuario(request)

        if escola_usuario:
            escolas = Escola.objects.filter(id=escola_usuario.id).select_related("municipio")
            fornecedores = (
                Fornecedor.objects.filter(
                    contratos_gerados__in=aplicar_restricao_escola_contratos(
                        request, ContratoGerado.objects.filter(pregao_id=pregao_id) if pregao_id else ContratoGerado.objects.all()),
                )
                .distinct()
                .order_by("razao_social")
            )
        else:
            escolas = Escola.objects.none()
            fornecedores = Fornecedor.objects.none()
    elif pregao_id:
        pregao_filtro = Pregao.objects.filter(id=pregao_id).first()

        if pregao_filtro:
            municipios_ids = pregao_filtro.municipios.values_list("id", flat=True)

            escolas = (
                Escola.objects.filter(
                    ativo=True,
                    municipio_id__in=municipios_ids,
                )
                .select_related("municipio")
                .order_by("nome_escola")
            )

            fornecedores = (
                pregao_filtro.fornecedores.filter(ativo=True)
                .order_by("razao_social")
            )
        else:
            escolas = Escola.objects.none()
            fornecedores = Fornecedor.objects.none()
    else:
        escolas = Escola.objects.filter(ativo=True).select_related("municipio").order_by("nome_escola")
        fornecedores = Fornecedor.objects.filter(ativo=True).order_by("razao_social")

    total_contratos = contratos.count()

    valor_total = Decimal("0")

    for contrato in contratos:
        valor_total += contrato.valor_total or Decimal("0")

    return render(
        request,
        "documentos/contratos_gerados.html",
        {
            "contratos": contratos,
            "pregoes": pregoes,
            "escolas": escolas,
            "fornecedores": fornecedores,
            "status_choices": ContratoGerado.STATUS_CHOICES,
            "total_contratos": total_contratos,
            "valor_total": valor_total,
            "filtros": {
                "pregao": pregao_id,
                "escola": str(escola_vinculada_usuario(request).id) if usuario_eh_consulta_escola(request) and escola_vinculada_usuario(request) else escola_id,
                "fornecedor": fornecedor_id,
                "status": status,
                "data_inicio": data_inicio,
                "data_fim": data_fim,
            },
        },
    )

@login_required
def cancelar_contrato(request, contrato_id):
    contrato = get_object_or_404(
        ContratoGerado.objects.select_related(
            "pregao",
            "escola",
            "fornecedor",
        ),
        id=contrato_id,
    )

    if not usuario_pode_acessar_contrato(request, contrato):
        return redirect("documentos:contratos_gerados")


    if request.method != "POST":
        messages.error(request, "Ação inválida para cancelamento de contrato.")
        return redirect("documentos:contratos_gerados")

    if contrato.status != ContratoGerado.STATUS_GERADO:
        messages.error(
            request,
            "Somente contratos com status Gerado podem ser cancelados.",
        )
        return redirect("documentos:contratos_gerados")

    contrato.status = ContratoGerado.STATUS_CANCELADO
    contrato.save(update_fields=["status", "atualizado_em"])

    messages.success(
        request,
        f"Contrato {contrato.numero_contrato} cancelado com sucesso. "
        "O saldo dos itens voltou a ficar disponível para nova contratação.",
    )

    return redirect("documentos:contratos_gerados")


@login_required
def registrar_distrato_contrato(request, contrato_id):
    contrato = get_object_or_404(
        ContratoGerado.objects.select_related(
            "pregao",
            "escola",
            "escola__municipio",
            "fornecedor",
        ),
        id=contrato_id,
    )

    if not usuario_pode_acessar_contrato(request, contrato):
        return redirect("documentos:contratos_gerados")


    if contrato.status not in [
        ContratoGerado.STATUS_GERADO,
        ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
    ]:
        messages.error(
            request,
            "Somente contratos com status Gerado ou Parcialmente Distratado podem receber distrato.",
        )
        return redirect("documentos:contratos_gerados")

    itens = (
        ContratoItemGerado.objects.filter(contrato=contrato)
        .select_related("item", "adjudicacao_reserva")
        .order_by("item__nome_item")
    )

    def montar_itens_contexto():
        itens_contexto = []

        for item in itens:
            quantidade_ja_distratada = obter_quantidade_distratada_contrato_item(item)
            saldo_ativo = item.quantidade_contratada - quantidade_ja_distratada

            if saldo_ativo < 0:
                saldo_ativo = Decimal("0")

            cadastro_reserva = None

            if (
                contrato.pregao.tipo_certame == Pregao.TIPO_CHAMADA_PUBLICA
                and item.adjudicacao_reserva_id is None
            ):
                pregao_item = PregaoItem.objects.filter(
                    pregao=contrato.pregao,
                    item=item.item,
                ).first()

                if pregao_item:
                    cadastro_reserva = (
                        obter_proximo_cadastro_reserva_fila(
                            pregao_item
                        )
                    )

            itens_contexto.append(
                {
                    "item_contrato": item,
                    "quantidade_ja_distratada": quantidade_ja_distratada,
                    "saldo_ativo": saldo_ativo,
                    "valor_ativo": saldo_ativo * item.valor_unitario,
                    "cadastro_reserva": cadastro_reserva,
                    "saldo_reserva": (
                        cadastro_reserva.saldo_reserva
                        if cadastro_reserva
                        else Decimal("0.000")
                    ),
                    "contrato_origem_reserva": bool(
                        item.adjudicacao_reserva_id
                    ),
                }
            )

        return itens_contexto

    itens_contexto = montar_itens_contexto()

    if not any(item["saldo_ativo"] > 0 for item in itens_contexto):
        messages.error(
            request,
            "Este contrato não possui saldo ativo para distratar.",
        )
        return redirect("documentos:contratos_gerados")

    if request.method == "POST":
        data_distrato_texto = request.POST.get("data_distrato", "").strip()
        motivo_distrato = request.POST.get("motivo_distrato", "").strip()
        selecionados = request.POST.getlist("selecionar_item")

        if not data_distrato_texto:
            messages.error(request, "Informe a data do distrato.")
            return render(
                request,
                "documentos/registrar_distrato.html",
                {
                    "contrato": contrato,
                    "itens_contexto": itens_contexto,
                    "data_padrao": timezone.localdate(),
                    "eh_chamada_publica": (
                        contrato.pregao.tipo_certame
                        == Pregao.TIPO_CHAMADA_PUBLICA
                    ),
                },
            )

        if not motivo_distrato:
            messages.error(request, "Informe o motivo do distrato.")
            return render(
                request,
                "documentos/registrar_distrato.html",
                {
                    "contrato": contrato,
                    "itens_contexto": itens_contexto,
                    "data_padrao": data_distrato_texto,
                    "eh_chamada_publica": (
                        contrato.pregao.tipo_certame
                        == Pregao.TIPO_CHAMADA_PUBLICA
                    ),
                },
            )

        if not selecionados:
            messages.error(request, "Selecione pelo menos um item para distratar.")
            return render(
                request,
                "documentos/registrar_distrato.html",
                {
                    "contrato": contrato,
                    "itens_contexto": itens_contexto,
                    "data_padrao": data_distrato_texto,
                    "eh_chamada_publica": (
                        contrato.pregao.tipo_certame
                        == Pregao.TIPO_CHAMADA_PUBLICA
                    ),
                },
            )

        itens_por_id = {
            str(item["item_contrato"].id): item
            for item in itens_contexto
        }

        itens_para_distratar = []
        erros = []

        for item_id in selecionados:
            item_ctx = itens_por_id.get(str(item_id))

            if not item_ctx:
                continue

            item_contrato = item_ctx["item_contrato"]
            saldo_ativo = item_ctx["saldo_ativo"]

            if saldo_ativo <= 0:
                erros.append(
                    f"O item {item_contrato.item.nome_item} não possui saldo ativo para distrato."
                )
                continue

            quantidade_texto = request.POST.get(
                f"quantidade_distratar_{item_contrato.id}",
                "",
            ).strip()

            if not quantidade_texto:
                erros.append(
                    f"Informe a quantidade a distratar do item {item_contrato.item.nome_item}."
                )
                continue

            quantidade_texto = quantidade_texto.replace(",", ".")

            try:
                quantidade_distratar = Decimal(quantidade_texto)
            except InvalidOperation:
                erros.append(
                    f"A quantidade informada para o item {item_contrato.item.nome_item} é inválida."
                )
                continue

            if quantidade_distratar <= 0:
                erros.append(
                    f"A quantidade a distratar do item {item_contrato.item.nome_item} deve ser maior que zero."
                )
                continue

            if quantidade_distratar > saldo_ativo:
                erros.append(
                    f"A quantidade a distratar do item {item_contrato.item.nome_item} ultrapassa o saldo ativo. "
                    f"Saldo ativo: {saldo_ativo}."
                )
                continue

            itens_para_distratar.append(
                {
                    "item_contrato": item_contrato,
                    "quantidade_distratar": quantidade_distratar,
                    "valor_unitario": item_contrato.valor_unitario,
                    "valor_total": quantidade_distratar * item_contrato.valor_unitario,
                    "saldo_ativo_antes": saldo_ativo,
                }
            )

        if erros:
            for erro in erros:
                messages.error(request, erro)

            return render(
                request,
                "documentos/registrar_distrato.html",
                {
                    "contrato": contrato,
                    "itens_contexto": itens_contexto,
                    "data_padrao": data_distrato_texto,
                    "eh_chamada_publica": (
                        contrato.pregao.tipo_certame
                        == Pregao.TIPO_CHAMADA_PUBLICA
                    ),
                },
            )

        if not itens_para_distratar:
            messages.error(request, "Nenhum item válido foi selecionado para distrato.")
            return render(
                request,
                "documentos/registrar_distrato.html",
                {
                    "contrato": contrato,
                    "itens_contexto": itens_contexto,
                    "data_padrao": data_distrato_texto,
                    "eh_chamada_publica": (
                        contrato.pregao.tipo_certame
                        == Pregao.TIPO_CHAMADA_PUBLICA
                    ),
                },
            )

        valor_total_distrato = sum(
            item["valor_total"] for item in itens_para_distratar
        )

        itens_ativos_antes = [
            item for item in itens_contexto
            if item["saldo_ativo"] > 0
        ]

        distrato_total_no_registro = (
            len(itens_para_distratar) == len(itens_ativos_antes)
            and all(
                item["quantidade_distratar"] == item["saldo_ativo_antes"]
                for item in itens_para_distratar
            )
        )

        distrato = DistratoContrato.objects.create(
            contrato=contrato,
            data_distrato=data_distrato_texto,
            motivo_distrato=motivo_distrato,
            tipo=(
                DistratoContrato.TIPO_TOTAL
                if distrato_total_no_registro
                else DistratoContrato.TIPO_PARCIAL
            ),
            valor_total=valor_total_distrato,
        )

        for item in itens_para_distratar:
            DistratoContratoItem.objects.create(
                distrato=distrato,
                contrato_item=item["item_contrato"],
                quantidade_distratada=item["quantidade_distratar"],
                valor_unitario=item["valor_unitario"],
                valor_total=item["valor_total"],
            )

        contrato.data_distrato = data_distrato_texto
        contrato.motivo_distrato = motivo_distrato

        if contrato_totalmente_distratado(contrato):
            contrato.status = ContratoGerado.STATUS_DISTRATADO
        else:
            contrato.status = ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO

        contrato.save(
            update_fields=[
                "status",
                "data_distrato",
                "motivo_distrato",
                "atualizado_em",
            ]
        )

        if contrato.pregao.tipo_certame == Pregao.TIPO_CHAMADA_PUBLICA:
            messages.success(
                request,
                f"Distrato registrado com sucesso para o contrato "
                f"{contrato.numero_contrato}. A quantidade distratada voltou "
                "ao saldo da escola e está disponível para nova adjudicação "
                "ao Cadastro Reserva, quando houver reserva ativa.",
            )
        else:
            messages.success(
                request,
                f"Distrato registrado com sucesso para o contrato "
                f"{contrato.numero_contrato}. A quantidade distratada voltou "
                "a ficar disponível para contratação futura.",
            )

        if contrato.pregao.tipo_certame == Pregao.TIPO_CHAMADA_PUBLICA:
            return redirect(
                f"{reverse('documentos:resultado_chamada_publica')}"
                f"?pregao={contrato.pregao_id}"
            )

        return redirect("documentos:contratos_gerados")

    return render(
        request,
        "documentos/registrar_distrato.html",
        {
            "contrato": contrato,
            "itens_contexto": itens_contexto,
            "data_padrao": timezone.localdate(),
            "eh_chamada_publica": (
                contrato.pregao.tipo_certame
                == Pregao.TIPO_CHAMADA_PUBLICA
            ),
        },
    )



def obter_valor_unitario_atual_contrato_item(contrato_item):
    """
    Retorna o valor unitário vigente do item do contrato.
    Se já houver realinhamento registrado, usa o último valor realinhado.
    Caso contrário, usa o valor unitário original do contrato.
    """
    ultimo_item_realinhado = (
        RealinhamentoPrecoItem.objects.filter(
            contrato_item=contrato_item,
            realinhamento__status=RealinhamentoPreco.STATUS_REGISTRADO,
        )
        .select_related("realinhamento")
        .order_by("-realinhamento__data_realinhamento", "-realinhamento__criado_em", "-id")
        .first()
    )

    if ultimo_item_realinhado:
        return ultimo_item_realinhado.valor_unitario_novo

    return contrato_item.valor_unitario



def obter_marca_atual_contrato_item(contrato_item):
    """
    Retorna a marca atual do item considerando a última troca de marca registrada.
    Se não houver troca, retorna a marca original do item do contrato.
    """
    ultima_troca = (
        TrocaMarcaItem.objects.filter(
            contrato_item=contrato_item,
            troca_marca__status=TrocaMarca.STATUS_REGISTRADO,
        )
        .select_related("troca_marca")
        .order_by("-troca_marca__data_troca_marca", "-troca_marca__criado_em", "-criado_em")
        .first()
    )

    if ultima_troca:
        return ultima_troca.marca_nova

    return contrato_item.marca or ""

@login_required
def realinhamento_precos(request):
    contratos_base = (
        ContratoGerado.objects.filter(
            status__in=[
                ContratoGerado.STATUS_GERADO,
                ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
            ]
        )
        .select_related(
            "pregao",
            "escola",
            "escola__municipio",
            "fornecedor",
        )
        .order_by("-criado_em")
    )

    pregoes = (
        Pregao.objects.filter(
            contratos_gerados__status__in=[
                ContratoGerado.STATUS_GERADO,
                ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
            ]
        )
        .distinct()
        .prefetch_related("municipios")
        .order_by("-ano", "-numero")
    )

    escolas = Escola.objects.filter(
        contratos_gerados__status__in=[
            ContratoGerado.STATUS_GERADO,
            ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
        ]
    ).distinct().select_related("municipio").order_by("nome_escola")

    fornecedores = Fornecedor.objects.filter(
        contratos_gerados__status__in=[
            ContratoGerado.STATUS_GERADO,
            ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
        ]
    ).distinct().order_by("razao_social")

    filtros = {
        "pregao": request.GET.get("pregao", ""),
        "escola": request.GET.get("escola", ""),
        "fornecedor": request.GET.get("fornecedor", ""),
        "contrato": request.GET.get("contrato", "") or request.POST.get("contrato", ""),
    }

    if filtros["pregao"]:
        contratos_base = contratos_base.filter(pregao_id=filtros["pregao"])
        escolas = escolas.filter(contratos_gerados__pregao_id=filtros["pregao"]).distinct()
        fornecedores = fornecedores.filter(contratos_gerados__pregao_id=filtros["pregao"]).distinct()

    if filtros["escola"]:
        contratos_base = contratos_base.filter(escola_id=filtros["escola"])
        fornecedores = fornecedores.filter(contratos_gerados__escola_id=filtros["escola"]).distinct()

    if filtros["fornecedor"]:
        contratos_base = contratos_base.filter(fornecedor_id=filtros["fornecedor"])

    contrato = None
    itens_contexto = []

    if filtros["contrato"]:
        contrato = get_object_or_404(
            ContratoGerado.objects.select_related(
                "pregao",
                "escola",
                "escola__municipio",
                "fornecedor",
            ),
            id=filtros["contrato"],
            status__in=[
                ContratoGerado.STATUS_GERADO,
                ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
            ],
        )

        itens = (
            ContratoItemGerado.objects.filter(contrato=contrato)
            .select_related("item")
            .order_by("item__nome_item")
        )

        for item in itens:
            quantidade_distratada = obter_quantidade_distratada_contrato_item(item)
            quantidade_ativa = obter_saldo_ativo_contrato_item(item)
            valor_atual = obter_valor_unitario_atual_contrato_item(item)

            if quantidade_ativa <= 0:
                continue

            itens_contexto.append(
                {
                    "item_contrato": item,
                    "quantidade_contratada": item.quantidade_contratada,
                    "quantidade_distratada": quantidade_distratada,
                    "quantidade_ativa": quantidade_ativa,
                    "valor_unitario_original": item.valor_unitario,
                    "valor_unitario_atual": valor_atual,
                    "valor_total_atual": quantidade_ativa * valor_atual,
                }
            )

    if request.method == "POST":
        if not contrato:
            messages.error(request, "Selecione um contrato válido para registrar o realinhamento.")
            return redirect("documentos:realinhamento_precos")

        data_realinhamento_texto = request.POST.get("data_realinhamento", "").strip()
        justificativa = request.POST.get("justificativa", "").strip()
        selecionados = request.POST.getlist("selecionar_item")

        if not data_realinhamento_texto:
            messages.error(request, "Informe a data de vigência do realinhamento.")
            return redirect(f"{request.path}?contrato={contrato.id}")

        if not justificativa:
            messages.error(request, "Informe a justificativa do realinhamento.")
            return redirect(f"{request.path}?contrato={contrato.id}")

        if not selecionados:
            messages.error(request, "Selecione pelo menos um item para realinhar.")
            return redirect(f"{request.path}?contrato={contrato.id}")

        itens_por_id = {
            str(item["item_contrato"].id): item
            for item in itens_contexto
        }

        itens_para_salvar = []
        valor_total_anterior = Decimal("0")
        valor_total_novo = Decimal("0")
        erros = []

        for contrato_item_id in selecionados:
            item_contexto = itens_por_id.get(str(contrato_item_id))

            if not item_contexto:
                erros.append("Um dos itens selecionados não está disponível para realinhamento.")
                continue

            novo_valor_texto = request.POST.get(
                f"valor_novo_{contrato_item_id}",
                "",
            ).strip()

            if not novo_valor_texto:
                erros.append(
                    f"Informe o novo valor unitário do item {item_contexto['item_contrato'].item.nome_item}."
                )
                continue

            if "," in novo_valor_texto:
                novo_valor_texto = novo_valor_texto.replace(".", "").replace(",", ".")

            try:
                valor_unitario_novo = Decimal(novo_valor_texto)
            except InvalidOperation:
                erros.append(
                    f"Valor unitário novo inválido para o item {item_contexto['item_contrato'].item.nome_item}."
                )
                continue

            if valor_unitario_novo <= 0:
                erros.append(
                    f"O novo valor unitário do item {item_contexto['item_contrato'].item.nome_item} deve ser maior que zero."
                )
                continue

            quantidade_ativa = item_contexto["quantidade_ativa"]
            valor_unitario_anterior = item_contexto["valor_unitario_atual"]
            total_anterior_item = quantidade_ativa * valor_unitario_anterior
            total_novo_item = quantidade_ativa * valor_unitario_novo
            diferenca_item = total_novo_item - total_anterior_item

            itens_para_salvar.append(
                {
                    "contrato_item": item_contexto["item_contrato"],
                    "quantidade_ativa": quantidade_ativa,
                    "valor_unitario_anterior": valor_unitario_anterior,
                    "valor_unitario_novo": valor_unitario_novo,
                    "valor_total_anterior": total_anterior_item,
                    "valor_total_novo": total_novo_item,
                    "diferenca_valor": diferenca_item,
                }
            )

            valor_total_anterior += total_anterior_item
            valor_total_novo += total_novo_item

        if erros:
            for erro in erros:
                messages.error(request, erro)
            return redirect(f"{request.path}?contrato={contrato.id}")

        if not itens_para_salvar:
            messages.error(request, "Nenhum item válido foi encontrado para realinhamento.")
            return redirect(f"{request.path}?contrato={contrato.id}")

        realinhamento = RealinhamentoPreco.objects.create(
            contrato=contrato,
            data_realinhamento=data_realinhamento_texto,
            justificativa=justificativa,
            valor_total_anterior=valor_total_anterior,
            valor_total_novo=valor_total_novo,
            diferenca_total=valor_total_novo - valor_total_anterior,
            status=RealinhamentoPreco.STATUS_REGISTRADO,
        )

        for item in itens_para_salvar:
            RealinhamentoPrecoItem.objects.create(
                realinhamento=realinhamento,
                contrato_item=item["contrato_item"],
                quantidade_ativa=item["quantidade_ativa"],
                valor_unitario_anterior=item["valor_unitario_anterior"],
                valor_unitario_novo=item["valor_unitario_novo"],
                valor_total_anterior=item["valor_total_anterior"],
                valor_total_novo=item["valor_total_novo"],
                diferenca_valor=item["diferenca_valor"],
            )

        messages.success(
            request,
            f"Realinhamento de preços registrado com sucesso para o contrato {contrato.numero_contrato}.",
        )

        return redirect(f"{request.path}?contrato={contrato.id}")

    realinhamentos = (
        RealinhamentoPreco.objects.select_related(
            "contrato",
            "contrato__pregao",
            "contrato__escola",
            "contrato__fornecedor",
        )
        .prefetch_related("itens", "itens__contrato_item", "itens__contrato_item__item")
        .order_by("-data_realinhamento", "-criado_em")
    )

    if contrato:
        realinhamentos = realinhamentos.filter(contrato=contrato)

    return render(
        request,
        "documentos/realinhamento_precos.html",
        {
            "pregoes": pregoes,
            "escolas": escolas,
            "fornecedores": fornecedores,
            "contratos": contratos_base,
            "contrato": contrato,
            "itens_contexto": itens_contexto,
            "realinhamentos": realinhamentos[:50],
            "filtros": filtros,
            "data_padrao": timezone.localdate(),
        },
    )



def inserir_tabela_termo_aditivo_no_documento(documento, realinhamento):
    """
    Insere a tabela dos itens realinhados no modelo do termo aditivo.
    O modelo original possui uma tabela de exemplo; removemos as tabelas
    do modelo e inserimos uma nova tabela com os dados reais.
    """
    dados_tabela = [
        [
            "Item",
            "Unidade",
            "Marca",
            "Qtd. Ativa",
            "Valor Anterior",
            "Novo Valor",
            "Diferença",
        ]
    ]

    for item in realinhamento.itens.all():
        contrato_item = item.contrato_item
        dados_tabela.append(
            [
                contrato_item.item.nome_item,
                contrato_item.unidade,
                contrato_item.marca,
                formatar_decimal_br(item.quantidade_ativa),
                formatar_moeda_br(item.valor_unitario_anterior),
                formatar_moeda_br(item.valor_unitario_novo),
                formatar_moeda_br(item.diferenca_valor),
            ]
        )

    remover_tabelas_documento(documento)

    tabela = documento.add_table(rows=0, cols=7)

    try:
        tabela.style = "Table Grid"
    except KeyError:
        pass

    tabela.alignment = WD_TABLE_ALIGNMENT.CENTER
    aplicar_bordas_tabela(tabela)

    larguras = [
        2100,  # Item
        1000,  # Unidade
        1300,  # Marca
        1000,  # Qtd. Ativa
        1200,  # Valor Anterior
        1200,  # Novo Valor
        1200,  # Diferença
    ]

    for indice_linha, linha_dados in enumerate(dados_tabela):
        linha = tabela.add_row()

        for indice_coluna, valor in enumerate(linha_dados):
            celula = linha.cells[indice_coluna]
            celula.text = str(valor)
            definir_largura_coluna(celula, larguras[indice_coluna])

            if indice_linha == 0:
                formatar_celula_tabela(
                    celula,
                    negrito=True,
                    fundo="D9D9D9",
                    alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
                    tamanho_fonte=8,
                )
            else:
                alinhamento = WD_ALIGN_PARAGRAPH.LEFT if indice_coluna == 0 else WD_ALIGN_PARAGRAPH.CENTER
                formatar_celula_tabela(
                    celula,
                    negrito=False,
                    fundo=None,
                    alinhamento=alinhamento,
                    tamanho_fonte=8,
                )

    # Tenta inserir a tabela logo após a cláusula primeira; se não encontrar,
    # insere no final do documento.
    paragrafo_alvo = None

    for paragrafo in documento.paragraphs:
        texto = paragrafo.text or ""
        if "CLÁUSULA PRIMERIA" in texto or "CLÁUSULA PRIMEIRA" in texto:
            paragrafo_alvo = paragrafo
            break

    if paragrafo_alvo:
        paragrafo_alvo._p.addnext(tabela._tbl)
    else:
        documento.add_paragraph("Itens realinhados")
        documento.paragraphs[-1]._p.addnext(tabela._tbl)


def montar_documento_termo_aditivo_word(realinhamento):
    realinhamento = RealinhamentoPreco.objects.select_related(
        "contrato",
        "contrato__pregao",
        "contrato__escola",
        "contrato__escola__municipio",
        "contrato__fornecedor",
    ).prefetch_related(
        "itens",
        "itens__contrato_item",
        "itens__contrato_item__item",
    ).get(id=realinhamento.id)

    contrato = realinhamento.contrato

    if contrato.status not in [
        ContratoGerado.STATUS_GERADO,
        ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
    ]:
        raise ValueError("O termo aditivo só pode ser gerado para contratos ativos ou parcialmente distratados.")

    if not realinhamento.numero_termo_aditivo or not realinhamento.data_termo_aditivo:
        raise ValueError("Registre o número e a data do termo aditivo antes de gerar o documento.")

    if not realinhamento.itens.exists():
        raise ValueError("Este realinhamento não possui itens para gerar o termo aditivo.")

    modelo_path = (
        Path(settings.BASE_DIR)
        / "modelos"
        / "aditivos"
        / "modelo_termo_aditivo_valor.docx"
    )

    if not modelo_path.exists():
        raise FileNotFoundError(
            "Modelo de termo aditivo não encontrado em modelos/aditivos/modelo_termo_aditivo_valor.docx"
        )

    documento = Document(modelo_path)
    corrigir_margens_documento(documento)

    pregao = contrato.pregao
    escola = contrato.escola
    fornecedor = contrato.fornecedor
    municipio = escola.municipio

    numero_pregao = f"{pregao.numero}/{pregao.ano}"
    numero_contrato = contrato.numero_contrato or f"{contrato.id:04d}/{pregao.ano}"
    numero_termo = realinhamento.numero_termo_aditivo

    municipio_uf = ""
    if municipio:
        municipio_uf = f"{municipio.nome}/{municipio.uf}" if municipio.uf else municipio.nome

    endereco_escola_partes = []
    if escola.endereco:
        endereco_escola_partes.append(escola.endereco)
    if escola.numero:
        endereco_escola_partes.append(f"n.º {escola.numero}")
    if escola.bairro:
        endereco_escola_partes.append(escola.bairro)
    if municipio_uf:
        endereco_escola_partes.append(municipio_uf)
    endereco_escola = ", ".join(endereco_escola_partes)

    data_vigencia = data_por_extenso(realinhamento.data_realinhamento)
    data_termo = data_por_extenso(realinhamento.data_termo_aditivo)

    substituicoes = {
        "PRIMEIRO TERMO ADITIVO DE VALOR AO CONTRATO Nº_______/2025.": f"TERMO ADITIVO DE VALOR Nº {numero_termo} AO CONTRATO Nº {numero_contrato}.",
        "PREGÃO PRESENCIAL N.º _______/2025": f"PREGÃO PRESENCIAL N.º {numero_pregao}",
        "PREGÃO PRESENCIAL N.º _______/2025 PARA": f"PREGÃO PRESENCIAL N.º {numero_pregao} PARA",
        "ESCOLA ______________": f"ESCOLA {escola.nome_escola or ''}",
        "EMPRESA _________________________": f"EMPRESA {fornecedor.razao_social or ''}",
        "Escola Estadual ________": f"Escola Estadual {escola.nome_escola or ''}",
        "Rua _____________, n.º _____": endereco_escola,
        "____.___/____-__": escola.cnpj or "",
        "__________________ ___________________": escola.presidente_cdce or "",
        "Presidente do Conselho ________": "Presidente do Conselho Deliberativo da Comunidade Escolar",
        "n.º ______ , CPF/MF n.º _______": f"n.º {escola.rg_presidente or ''}, CPF/MF n.º {escola.cpf_presidente or ''}",
        "(empresa/fornecedor) _________": f"(empresa/fornecedor) {fornecedor.razao_social or ''}",
        "com endereço na _____________, n.º____, /UF _______": f"com endereço na {fornecedor.endereco or ''}",
        "CNPJ n.º ________________________": f"CNPJ n.º {fornecedor.cnpj or ''}",
        "Sr. (a) ___________________________": f"Sr. (a) {fornecedor.representante_legal or ''}",
        "nº____________________": f"nº {fornecedor.rg_representante or ''}",
        "CPF/MF sob o nº. ________________________": f"CPF/MF sob o nº. {fornecedor.cpf_representante or ''}",
        "PREGÃO nº. _______/202__": f"PREGÃO nº. {numero_pregao}",
        "data ___/___/2025": f"data {realinhamento.data_realinhamento.strftime('%d/%m/%Y')}",
        "processo nº ___/202__": f"processo nº {numero_pregao}",
        "Local e data: .................": f"{municipio_uf}, {data_termo}.",
        "( Nome do presidente CDCE)": escola.presidente_cdce or "",
        "(CPF do presidente CDCE)": escola.cpf_presidente or "",
        "(Razão Social Fornecedor)": fornecedor.razao_social or "",
        "(CNPJ do fornecedor)": fornecedor.cnpj or "",
        "(nome do representante)": fornecedor.representante_legal or "",
        "(CPF do representante)": fornecedor.cpf_representante or "",
    }

    substituir_placeholders_documento(documento, substituicoes)
    inserir_tabela_termo_aditivo_no_documento(documento, realinhamento)

    return documento


@login_required
def gerar_termo_aditivo_word(request, realinhamento_id):
    realinhamento = get_object_or_404(
        RealinhamentoPreco.objects.select_related(
            "contrato",
            "contrato__pregao",
            "contrato__escola",
            "contrato__fornecedor",
        ),
        id=realinhamento_id,
        status=RealinhamentoPreco.STATUS_REGISTRADO,
    )

    try:
        documento = montar_documento_termo_aditivo_word(realinhamento)
    except FileNotFoundError as erro:
        messages.error(request, str(erro))
        return redirect("documentos:realinhamento_precos")
    except ValueError as erro:
        messages.error(request, str(erro))
        return redirect("documentos:registrar_termo_aditivo", realinhamento_id=realinhamento.id)

    arquivo_saida = BytesIO()
    documento.save(arquivo_saida)
    arquivo_saida.seek(0)

    contrato = realinhamento.contrato
    nome_arquivo = (
        f"Termo_Aditivo_{realinhamento.numero_termo_aditivo}_{contrato.numero_contrato}_{contrato.escola.nome_escola}_{contrato.fornecedor.razao_social}"
        .replace("/", "-")
        .replace("\\", "-")
        .replace(":", "-")
    )

    response = HttpResponse(
        arquivo_saida.getvalue(),
        content_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )
    response["Content-Disposition"] = f'attachment; filename="{nome_arquivo}.docx"'

    return response


@login_required
def gerar_termo_aditivo_pdf(request, realinhamento_id):
    realinhamento = get_object_or_404(
        RealinhamentoPreco.objects.select_related(
            "contrato",
            "contrato__pregao",
            "contrato__escola",
            "contrato__fornecedor",
        ),
        id=realinhamento_id,
        status=RealinhamentoPreco.STATUS_REGISTRADO,
    )

    libreoffice = encontrar_libreoffice()

    if not libreoffice:
        messages.error(
            request,
            "LibreOffice não encontrado. Instale o LibreOffice ou verifique se o comando libreoffice/soffice está disponível no PATH.",
        )
        return redirect("documentos:realinhamento_precos")

    try:
        documento = montar_documento_termo_aditivo_word(realinhamento)
    except FileNotFoundError as erro:
        messages.error(request, str(erro))
        return redirect("documentos:realinhamento_precos")
    except ValueError as erro:
        messages.error(request, str(erro))
        return redirect("documentos:registrar_termo_aditivo", realinhamento_id=realinhamento.id)

    contrato = realinhamento.contrato
    nome_base = (
        f"Termo_Aditivo_{realinhamento.numero_termo_aditivo}_{contrato.numero_contrato}_{contrato.escola.nome_escola}_{contrato.fornecedor.razao_social}"
        .replace("/", "-")
        .replace("\\", "-")
        .replace(":", "-")
    )

    with tempfile.TemporaryDirectory() as pasta_temp:
        pasta_temp_path = Path(pasta_temp)

        caminho_docx = pasta_temp_path / f"{nome_base}.docx"
        caminho_pdf = pasta_temp_path / f"{nome_base}.pdf"

        documento.save(caminho_docx)

        comando = [
            libreoffice,
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            str(pasta_temp_path),
            str(caminho_docx),
        ]

        try:
            resultado = subprocess.run(
                comando,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                timeout=60,
            )
        except subprocess.TimeoutExpired:
            messages.error(
                request,
                "O LibreOffice demorou muito para converter o termo aditivo em PDF.",
            )
            return redirect("documentos:realinhamento_precos")

        if resultado.returncode != 0:
            messages.error(
                request,
                f"Erro ao converter termo aditivo para PDF pelo LibreOffice: {resultado.stderr or resultado.stdout}",
            )
            return redirect("documentos:realinhamento_precos")

        if not caminho_pdf.exists():
            arquivos_pdf = list(pasta_temp_path.glob("*.pdf"))

            if arquivos_pdf:
                caminho_pdf = arquivos_pdf[0]
            else:
                messages.error(
                    request,
                    "O LibreOffice não gerou o arquivo PDF esperado.",
                )
                return redirect("documentos:realinhamento_precos")

        pdf_bytes = caminho_pdf.read_bytes()

    response = HttpResponse(
        pdf_bytes,
        content_type="application/pdf",
    )
    response["Content-Disposition"] = f'attachment; filename="{nome_base}.pdf"'

    return response


@login_required
def troca_marca(request):
    contratos_base = (
        ContratoGerado.objects.filter(
            status__in=[
                ContratoGerado.STATUS_GERADO,
                ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
            ]
        )
        .select_related(
            "pregao",
            "escola",
            "escola__municipio",
            "fornecedor",
        )
        .order_by("-criado_em")
    )

    pregoes = (
        Pregao.objects.filter(
            contratos_gerados__status__in=[
                ContratoGerado.STATUS_GERADO,
                ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
            ]
        )
        .distinct()
        .prefetch_related("municipios")
        .order_by("-ano", "-numero")
    )

    escolas = Escola.objects.filter(
        contratos_gerados__status__in=[
            ContratoGerado.STATUS_GERADO,
            ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
        ]
    ).distinct().select_related("municipio").order_by("nome_escola")

    fornecedores = Fornecedor.objects.filter(
        contratos_gerados__status__in=[
            ContratoGerado.STATUS_GERADO,
            ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
        ]
    ).distinct().order_by("razao_social")

    filtros = {
        "pregao": request.GET.get("pregao", ""),
        "escola": request.GET.get("escola", ""),
        "fornecedor": request.GET.get("fornecedor", ""),
        "contrato": request.GET.get("contrato", "") or request.POST.get("contrato", ""),
    }

    if filtros["pregao"]:
        contratos_base = contratos_base.filter(pregao_id=filtros["pregao"])
        escolas = escolas.filter(contratos_gerados__pregao_id=filtros["pregao"]).distinct()
        fornecedores = fornecedores.filter(contratos_gerados__pregao_id=filtros["pregao"]).distinct()

    if filtros["escola"]:
        contratos_base = contratos_base.filter(escola_id=filtros["escola"])
        fornecedores = fornecedores.filter(contratos_gerados__escola_id=filtros["escola"]).distinct()

    if filtros["fornecedor"]:
        contratos_base = contratos_base.filter(fornecedor_id=filtros["fornecedor"])

    contrato = None
    itens_contexto = []

    if filtros["contrato"]:
        contrato = get_object_or_404(
            ContratoGerado.objects.select_related(
                "pregao",
                "escola",
                "escola__municipio",
                "fornecedor",
            ),
            id=filtros["contrato"],
            status__in=[
                ContratoGerado.STATUS_GERADO,
                ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
            ],
        )

        itens = (
            ContratoItemGerado.objects.filter(contrato=contrato)
            .select_related("item")
            .order_by("item__nome_item")
        )

        for item in itens:
            quantidade_distratada = obter_quantidade_distratada_contrato_item(item)
            quantidade_ativa = obter_saldo_ativo_contrato_item(item)
            marca_atual = obter_marca_atual_contrato_item(item)

            if quantidade_ativa <= 0:
                continue

            itens_contexto.append(
                {
                    "item_contrato": item,
                    "quantidade_contratada": item.quantidade_contratada,
                    "quantidade_distratada": quantidade_distratada,
                    "quantidade_ativa": quantidade_ativa,
                    "marca_original": item.marca or "",
                    "marca_atual": marca_atual,
                }
            )

    if request.method == "POST":
        if not contrato:
            messages.error(request, "Selecione um contrato válido para registrar a troca de marca.")
            return redirect("documentos:troca_marca")

        data_troca_texto = request.POST.get("data_troca_marca", "").strip()
        justificativa = request.POST.get("justificativa", "").strip()
        selecionados = request.POST.getlist("selecionar_item")

        if not data_troca_texto:
            messages.error(request, "Informe a data de vigência da troca de marca.")
            return redirect(f"{request.path}?contrato={contrato.id}")

        if not justificativa:
            messages.error(request, "Informe a justificativa da troca de marca.")
            return redirect(f"{request.path}?contrato={contrato.id}")

        if not selecionados:
            messages.error(request, "Selecione pelo menos um item para troca de marca.")
            return redirect(f"{request.path}?contrato={contrato.id}")

        itens_por_id = {
            str(item["item_contrato"].id): item
            for item in itens_contexto
        }

        itens_para_salvar = []
        erros = []

        for contrato_item_id in selecionados:
            item_contexto = itens_por_id.get(str(contrato_item_id))

            if not item_contexto:
                erros.append("Um dos itens selecionados não está disponível para troca de marca.")
                continue

            nova_marca = request.POST.get(
                f"marca_nova_{contrato_item_id}",
                "",
            ).strip()

            if not nova_marca:
                erros.append(
                    f"Informe a nova marca do item {item_contexto['item_contrato'].item.nome_item}."
                )
                continue

            marca_anterior = item_contexto["marca_atual"] or item_contexto["marca_original"]

            if nova_marca.strip().lower() == (marca_anterior or "").strip().lower():
                erros.append(
                    f"A nova marca do item {item_contexto['item_contrato'].item.nome_item} é igual à marca atual."
                )
                continue

            itens_para_salvar.append(
                {
                    "contrato_item": item_contexto["item_contrato"],
                    "quantidade_ativa": item_contexto["quantidade_ativa"],
                    "marca_anterior": marca_anterior,
                    "marca_nova": nova_marca,
                }
            )

        if erros:
            for erro in erros:
                messages.error(request, erro)
            return redirect(f"{request.path}?contrato={contrato.id}")

        if not itens_para_salvar:
            messages.error(request, "Nenhum item válido foi encontrado para troca de marca.")
            return redirect(f"{request.path}?contrato={contrato.id}")

        troca = TrocaMarca.objects.create(
            contrato=contrato,
            data_troca_marca=data_troca_texto,
            justificativa=justificativa,
            status=TrocaMarca.STATUS_REGISTRADO,
        )

        for item in itens_para_salvar:
            TrocaMarcaItem.objects.create(
                troca_marca=troca,
                contrato_item=item["contrato_item"],
                quantidade_ativa=item["quantidade_ativa"],
                marca_anterior=item["marca_anterior"],
                marca_nova=item["marca_nova"],
            )

        messages.success(
            request,
            f"Troca de marca registrada com sucesso para o contrato {contrato.numero_contrato}.",
        )

        return redirect(f"{request.path}?contrato={contrato.id}")

    trocas_marca = (
        TrocaMarca.objects.select_related(
            "contrato",
            "contrato__pregao",
            "contrato__escola",
            "contrato__fornecedor",
        )
        .prefetch_related("itens", "itens__contrato_item", "itens__contrato_item__item")
        .order_by("-data_troca_marca", "-criado_em")
    )

    if contrato:
        trocas_marca = trocas_marca.filter(contrato=contrato)

    return render(
        request,
        "documentos/troca_marca.html",
        {
            "pregoes": pregoes,
            "escolas": escolas,
            "fornecedores": fornecedores,
            "contratos": contratos_base,
            "contrato": contrato,
            "itens_contexto": itens_contexto,
            "trocas_marca": trocas_marca[:50],
            "filtros": filtros,
            "data_padrao": timezone.localdate(),
        },
    )


@login_required
def registrar_termo_aditivo_marca(request, troca_id):
    troca = get_object_or_404(
        TrocaMarca.objects.select_related(
            "contrato",
            "contrato__pregao",
            "contrato__escola",
            "contrato__escola__municipio",
            "contrato__fornecedor",
        ).prefetch_related(
            "itens",
            "itens__contrato_item",
            "itens__contrato_item__item",
        ),
        id=troca_id,
        status=TrocaMarca.STATUS_REGISTRADO,
    )

    contrato = troca.contrato

    if contrato.status not in [
        ContratoGerado.STATUS_GERADO,
        ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
    ]:
        messages.error(
            request,
            "Só é possível registrar termo aditivo de marca para contratos ativos ou parcialmente distratados.",
        )
        return redirect("documentos:troca_marca")

    numero_padrao = troca.numero_termo_aditivo or f"{troca.id:04d}/{contrato.pregao.ano}"
    data_padrao = troca.data_termo_aditivo or timezone.localdate()

    if request.method == "POST":
        numero_termo = request.POST.get("numero_termo_aditivo", "").strip()
        data_termo = request.POST.get("data_termo_aditivo", "").strip()
        observacoes = request.POST.get("observacoes_termo_aditivo", "").strip()

        if not numero_termo:
            messages.error(request, "Informe o número do termo aditivo.")
            return redirect("documentos:registrar_termo_aditivo_marca", troca_id=troca.id)

        if not data_termo:
            messages.error(request, "Informe a data do termo aditivo.")
            return redirect("documentos:registrar_termo_aditivo_marca", troca_id=troca.id)

        troca.numero_termo_aditivo = numero_termo
        troca.data_termo_aditivo = data_termo
        troca.observacoes_termo_aditivo = observacoes
        troca.save(
            update_fields=[
                "numero_termo_aditivo",
                "data_termo_aditivo",
                "observacoes_termo_aditivo",
                "atualizado_em",
            ]
        )

        messages.success(
            request,
            f"Termo aditivo de marca {numero_termo} registrado com sucesso.",
        )

        return redirect(f"{reverse('documentos:troca_marca')}?contrato={contrato.id}")

    return render(
        request,
        "documentos/registrar_termo_aditivo_marca.html",
        {
            "troca": troca,
            "contrato": contrato,
            "itens": troca.itens.all(),
            "numero_padrao": numero_padrao,
            "data_padrao": data_padrao,
        },
    )


def inserir_tabela_termo_aditivo_marca_no_documento(documento, troca):
    """
    Insere a tabela dos itens com troca de marca no modelo.

    Colunas solicitadas:
    - Item
    - Marca Anterior
    - Nova Marca
    """
    dados_tabela = [
        [
            "Item",
            "Marca Anterior",
            "Nova Marca",
        ]
    ]

    for item in troca.itens.all():
        contrato_item = item.contrato_item
        dados_tabela.append(
            [
                contrato_item.item.nome_item,
                item.marca_anterior,
                item.marca_nova,
            ]
        )

    remover_tabelas_documento(documento)

    tabela = documento.add_table(rows=0, cols=3)

    try:
        tabela.style = "Table Grid"
    except KeyError:
        pass

    tabela.alignment = WD_TABLE_ALIGNMENT.CENTER
    aplicar_bordas_tabela(tabela)

    larguras = [
        3400,  # Item
        2400,  # Marca anterior
        2400,  # Nova marca
    ]

    for indice_linha, linha_dados in enumerate(dados_tabela):
        linha = tabela.add_row()

        for indice_coluna, valor in enumerate(linha_dados):
            celula = linha.cells[indice_coluna]
            celula.text = str(valor)
            definir_largura_coluna(celula, larguras[indice_coluna])

            if indice_linha == 0:
                formatar_celula_tabela(
                    celula,
                    negrito=True,
                    fundo="D9D9D9",
                    alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
                    tamanho_fonte=9,
                )
            else:
                alinhamento = WD_ALIGN_PARAGRAPH.LEFT if indice_coluna == 0 else WD_ALIGN_PARAGRAPH.CENTER
                formatar_celula_tabela(
                    celula,
                    negrito=False,
                    fundo=None,
                    alinhamento=alinhamento,
                    tamanho_fonte=9,
                )

    paragrafo_alvo = None

    for paragrafo in documento.paragraphs:
        texto = paragrafo.text or ""
        if "CLÁUSULA PRIMERIA" in texto or "CLÁUSULA PRIMEIRA" in texto:
            paragrafo_alvo = paragrafo
            break

    if paragrafo_alvo:
        paragrafo_alvo._p.addnext(tabela._tbl)
    else:
        documento.add_paragraph("Itens com troca de marca")
        documento.paragraphs[-1]._p.addnext(tabela._tbl)


def montar_documento_termo_aditivo_marca_word(troca):
    troca = TrocaMarca.objects.select_related(
        "contrato",
        "contrato__pregao",
        "contrato__escola",
        "contrato__escola__municipio",
        "contrato__fornecedor",
    ).prefetch_related(
        "itens",
        "itens__contrato_item",
        "itens__contrato_item__item",
    ).get(id=troca.id)

    contrato = troca.contrato

    if contrato.status not in [
        ContratoGerado.STATUS_GERADO,
        ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
    ]:
        raise ValueError("O termo aditivo de marca só pode ser gerado para contratos ativos ou parcialmente distratados.")

    if not troca.numero_termo_aditivo or not troca.data_termo_aditivo:
        raise ValueError("Registre o número e a data do termo aditivo de marca antes de gerar o documento.")

    if not troca.itens.exists():
        raise ValueError("Esta troca de marca não possui itens para gerar o termo aditivo.")

    modelo_path = (
        Path(settings.BASE_DIR)
        / "modelos"
        / "aditivos"
        / "modelo_termo_aditivo_marca.docx"
    )

    if not modelo_path.exists():
        raise FileNotFoundError(
            "Modelo de termo aditivo de marca não encontrado em modelos/aditivos/modelo_termo_aditivo_marca.docx"
        )

    documento = Document(modelo_path)
    corrigir_margens_documento(documento)

    pregao = contrato.pregao
    escola = contrato.escola
    fornecedor = contrato.fornecedor
    municipio = escola.municipio

    numero_pregao = f"{pregao.numero}/{pregao.ano}"
    numero_contrato = contrato.numero_contrato or f"{contrato.id:04d}/{pregao.ano}"
    numero_termo = troca.numero_termo_aditivo

    municipio_uf = ""
    if municipio:
        municipio_uf = f"{municipio.nome}/{municipio.uf}" if municipio.uf else municipio.nome

    endereco_escola_partes = []
    if escola.endereco:
        endereco_escola_partes.append(escola.endereco)
    if escola.numero:
        endereco_escola_partes.append(f"n.º {escola.numero}")
    if escola.bairro:
        endereco_escola_partes.append(escola.bairro)
    if municipio_uf:
        endereco_escola_partes.append(municipio_uf)
    endereco_escola = ", ".join(endereco_escola_partes)

    data_termo = data_por_extenso(troca.data_termo_aditivo)

    substituicoes = {
        "PRIMEIRO TERMO ADITIVO AO CONTRATO Nº_______/2025.": f"TERMO ADITIVO DE MARCA Nº {numero_termo} AO CONTRATO Nº {numero_contrato}.",
        "PREGÃO PRESENCIAL N.º _______/2025": f"PREGÃO PRESENCIAL N.º {numero_pregao}",
        "PREGÃO PRESENCIAL N.º _______/2025 PARA": f"PREGÃO PRESENCIAL N.º {numero_pregao} PARA",
        "ESCOLA ______________": f"ESCOLA {escola.nome_escola or ''}",
        "EMPRESA _________________________": f"EMPRESA {fornecedor.razao_social or ''}",
        "Escola Estadual ________": f"Escola Estadual {escola.nome_escola or ''}",
        "Rua _____________, n.º _____": endereco_escola,
        "____.___/____-__": escola.cnpj or "",
        "__________________ ___________________": escola.presidente_cdce or "",
        "Presidente do Conselho ________": "Presidente do Conselho Deliberativo da Comunidade Escolar",
        "n.º ______ , CPF/MF n.º _______": f"n.º {escola.rg_presidente or ''}, CPF/MF n.º {escola.cpf_presidente or ''}",
        "(empresa/fornecedor) _________": f"(empresa/fornecedor) {fornecedor.razao_social or ''}",
        "com endereço na _____________, n.º____, /UF _______": f"com endereço na {fornecedor.endereco or ''}",
        "CNPJ n.º ________________________": f"CNPJ n.º {fornecedor.cnpj or ''}",
        "Sr. (a) ___________________________": f"Sr. (a) {fornecedor.representante_legal or ''}",
        "nº____________________": f"nº {fornecedor.rg_representante or ''}",
        "CPF/MF sob o nº. ________________________": f"CPF/MF sob o nº. {fornecedor.cpf_representante or ''}",
        "PREGÃO nº. _______/202__": f"PREGÃO nº. {numero_pregao}",
        "data ___/___/2025": f"data {troca.data_troca_marca.strftime('%d/%m/%Y')}",
        "processo nº ___/202__": f"processo nº {numero_pregao}",
        "Local e data: .................": f"{municipio_uf}, {data_termo}.",
        "( Nome do presidente CDCE)": escola.presidente_cdce or "",
        "(CPF do presidente CDCE)": escola.cpf_presidente or "",
        "(Razão Social Fornecedor)": fornecedor.razao_social or "",
        "(CNPJ do fornecedor)": fornecedor.cnpj or "",
        "(nome do representante)": fornecedor.representante_legal or "",
        "(CPF do representante)": fornecedor.cpf_representante or "",
    }

    substituir_placeholders_documento(documento, substituicoes)
    inserir_tabela_termo_aditivo_marca_no_documento(documento, troca)

    return documento


@login_required
def gerar_termo_aditivo_marca_word(request, troca_id):
    troca = get_object_or_404(
        TrocaMarca.objects.select_related(
            "contrato",
            "contrato__pregao",
            "contrato__escola",
            "contrato__fornecedor",
        ),
        id=troca_id,
        status=TrocaMarca.STATUS_REGISTRADO,
    )

    try:
        documento = montar_documento_termo_aditivo_marca_word(troca)
    except FileNotFoundError as erro:
        messages.error(request, str(erro))
        return redirect("documentos:troca_marca")
    except ValueError as erro:
        messages.error(request, str(erro))
        return redirect("documentos:registrar_termo_aditivo_marca", troca_id=troca.id)

    arquivo_saida = BytesIO()
    documento.save(arquivo_saida)
    arquivo_saida.seek(0)

    contrato = troca.contrato
    nome_arquivo = (
        f"Termo_Aditivo_Marca_{troca.numero_termo_aditivo}_{contrato.numero_contrato}_{contrato.escola.nome_escola}_{contrato.fornecedor.razao_social}"
        .replace("/", "-")
        .replace("\\", "-")
        .replace(":", "-")
    )

    response = HttpResponse(
        arquivo_saida.getvalue(),
        content_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )
    response["Content-Disposition"] = f'attachment; filename="{nome_arquivo}.docx"'

    return response


@login_required
def gerar_termo_aditivo_marca_pdf(request, troca_id):
    troca = get_object_or_404(
        TrocaMarca.objects.select_related(
            "contrato",
            "contrato__pregao",
            "contrato__escola",
            "contrato__fornecedor",
        ),
        id=troca_id,
        status=TrocaMarca.STATUS_REGISTRADO,
    )

    libreoffice = encontrar_libreoffice()

    if not libreoffice:
        messages.error(
            request,
            "LibreOffice não encontrado. Instale o LibreOffice ou verifique se o comando libreoffice/soffice está disponível no PATH.",
        )
        return redirect("documentos:troca_marca")

    try:
        documento = montar_documento_termo_aditivo_marca_word(troca)
    except FileNotFoundError as erro:
        messages.error(request, str(erro))
        return redirect("documentos:troca_marca")
    except ValueError as erro:
        messages.error(request, str(erro))
        return redirect("documentos:registrar_termo_aditivo_marca", troca_id=troca.id)

    contrato = troca.contrato
    nome_base = (
        f"Termo_Aditivo_Marca_{troca.numero_termo_aditivo}_{contrato.numero_contrato}_{contrato.escola.nome_escola}_{contrato.fornecedor.razao_social}"
        .replace("/", "-")
        .replace("\\", "-")
        .replace(":", "-")
    )

    with tempfile.TemporaryDirectory() as pasta_temp:
        pasta_temp_path = Path(pasta_temp)

        caminho_docx = pasta_temp_path / f"{nome_base}.docx"
        caminho_pdf = pasta_temp_path / f"{nome_base}.pdf"

        documento.save(caminho_docx)

        comando = [
            libreoffice,
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            str(pasta_temp_path),
            str(caminho_docx),
        ]

        try:
            resultado = subprocess.run(
                comando,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                timeout=60,
            )
        except subprocess.TimeoutExpired:
            messages.error(
                request,
                "O LibreOffice demorou muito para converter o termo aditivo de marca em PDF.",
            )
            return redirect("documentos:troca_marca")

        if resultado.returncode != 0:
            messages.error(
                request,
                f"Erro ao converter termo aditivo de marca para PDF pelo LibreOffice: {resultado.stderr or resultado.stdout}",
            )
            return redirect("documentos:troca_marca")

        if not caminho_pdf.exists():
            arquivos_pdf = list(pasta_temp_path.glob("*.pdf"))

            if arquivos_pdf:
                caminho_pdf = arquivos_pdf[0]
            else:
                messages.error(
                    request,
                    "O LibreOffice não gerou o arquivo PDF esperado.",
                )
                return redirect("documentos:troca_marca")

        pdf_bytes = caminho_pdf.read_bytes()

    response = HttpResponse(
        pdf_bytes,
        content_type="application/pdf",
    )
    response["Content-Disposition"] = f'attachment; filename="{nome_base}.pdf"'

    return response


@login_required
def documentos_escolas_por_pregao(request, pregao_id):
    pregao = get_object_or_404(Pregao, id=pregao_id)

    municipios_ids = pregao.municipios.values_list("id", flat=True)

    escolas = (
        Escola.objects.filter(
            ativo=True,
            municipio_id__in=municipios_ids,
        )
        .select_related("municipio")
        .order_by("nome_escola")
    )

    if usuario_eh_consulta_escola(request):
        contratos = aplicar_restricao_escola_contratos(request, ContratoGerado.objects.filter(pregao=pregao))
        escolas = Escola.objects.filter(contratos_gerados__in=contratos).distinct().order_by("nome_escola")

    dados = []

    for escola in escolas:
        dados.append(
            {
                "id": escola.id,
                "nome": escola.nome_escola,
                "municipio": escola.municipio.nome if escola.municipio else "",
                "uf": escola.municipio.uf if escola.municipio and escola.municipio.uf else "",
            }
        )

    return JsonResponse({"escolas": dados})


@login_required
def documentos_fornecedores_por_pregao(request, pregao_id):
    pregao = get_object_or_404(Pregao, id=pregao_id)

    fornecedores = (
        pregao.fornecedores.filter(ativo=True)
        .order_by("razao_social")
    )

    if usuario_eh_consulta_escola(request):
        contratos = aplicar_restricao_escola_contratos(request, ContratoGerado.objects.filter(pregao=pregao))
        fornecedores = Fornecedor.objects.filter(contratos_gerados__in=contratos).distinct().order_by("razao_social")

    dados = []

    for fornecedor in fornecedores:
        dados.append(
            {
                "id": fornecedor.id,
                "nome": fornecedor.razao_social,
                "cnpj": fornecedor.cnpj or "",
            }
        )

    return JsonResponse({"fornecedores": dados})



@login_required
def documentos_contratos_por_filtros(request):
    """
    Retorna contratos ativos/parcialmente distratados conforme os filtros
    selecionados nas telas de Realinhamento de Preços e Troca de Marca.
    """
    contratos = (
        ContratoGerado.objects.filter(
            status__in=[
                ContratoGerado.STATUS_GERADO,
                ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
            ]
        )
        .select_related(
            "pregao",
            "escola",
            "escola__municipio",
            "fornecedor",
        )
        .order_by("-criado_em")
    )

    pregao_id = request.GET.get("pregao", "").strip()
    escola_id = request.GET.get("escola", "").strip()
    fornecedor_id = request.GET.get("fornecedor", "").strip()

    if pregao_id:
        contratos = contratos.filter(pregao_id=pregao_id)

    if escola_id:
        contratos = contratos.filter(escola_id=escola_id)

    if fornecedor_id:
        contratos = contratos.filter(fornecedor_id=fornecedor_id)

    contratos = aplicar_restricao_escola_contratos(request, contratos)

    dados = []

    for contrato in contratos[:200]:
        escola_texto = contrato.escola.nome_escola if contrato.escola else ""
        municipio_texto = ""

        if contrato.escola and contrato.escola.municipio:
            municipio_texto = contrato.escola.municipio.nome
            if contrato.escola.municipio.uf:
                municipio_texto += f"/{contrato.escola.municipio.uf}"

        fornecedor_texto = contrato.fornecedor.razao_social if contrato.fornecedor else ""
        pregao_texto = ""

        if contrato.pregao:
            pregao_texto = f"{contrato.pregao.numero}/{contrato.pregao.ano}"

        texto = f"{contrato.numero_contrato} - {escola_texto} - {fornecedor_texto}"

        dados.append(
            {
                "id": contrato.id,
                "numero": contrato.numero_contrato,
                "texto": texto,
                "pregao": pregao_texto,
                "escola": escola_texto,
                "municipio": municipio_texto,
                "fornecedor": fornecedor_texto,
                "status": contrato.get_status_display(),
            }
        )

    return JsonResponse({"contratos": dados})

@login_required
def registrar_termo_aditivo(request, realinhamento_id):
    realinhamento = get_object_or_404(
        RealinhamentoPreco.objects.select_related(
            "contrato",
            "contrato__pregao",
            "contrato__escola",
            "contrato__escola__municipio",
            "contrato__fornecedor",
        ).prefetch_related(
            "itens",
            "itens__contrato_item",
            "itens__contrato_item__item",
        ),
        id=realinhamento_id,
        status=RealinhamentoPreco.STATUS_REGISTRADO,
    )

    contrato = realinhamento.contrato

    if contrato.status not in [
        ContratoGerado.STATUS_GERADO,
        ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
    ]:
        messages.error(
            request,
            "Só é possível registrar termo aditivo para contratos ativos ou parcialmente distratados.",
        )
        return redirect("documentos:realinhamento_precos")

    numero_padrao = realinhamento.numero_termo_aditivo or f"{realinhamento.id:04d}/{contrato.pregao.ano}"
    data_padrao = realinhamento.data_termo_aditivo or timezone.localdate()

    if request.method == "POST":
        numero_termo = request.POST.get("numero_termo_aditivo", "").strip()
        data_termo = request.POST.get("data_termo_aditivo", "").strip()
        observacoes = request.POST.get("observacoes_termo_aditivo", "").strip()

        if not numero_termo:
            messages.error(request, "Informe o número do termo aditivo.")
            return redirect("documentos:registrar_termo_aditivo", realinhamento_id=realinhamento.id)

        if not data_termo:
            messages.error(request, "Informe a data do termo aditivo.")
            return redirect("documentos:registrar_termo_aditivo", realinhamento_id=realinhamento.id)

        realinhamento.numero_termo_aditivo = numero_termo
        realinhamento.data_termo_aditivo = data_termo
        realinhamento.observacoes_termo_aditivo = observacoes
        realinhamento.save(
            update_fields=[
                "numero_termo_aditivo",
                "data_termo_aditivo",
                "observacoes_termo_aditivo",
                "atualizado_em",
            ]
        )

        messages.success(
            request,
            f"Termo aditivo {numero_termo} registrado com sucesso.",
        )

        return redirect(f"{reverse('documentos:realinhamento_precos')}?contrato={contrato.id}")

    return render(
        request,
        "documentos/registrar_termo_aditivo.html",
        {
            "realinhamento": realinhamento,
            "contrato": contrato,
            "itens": realinhamento.itens.all(),
            "numero_padrao": numero_padrao,
            "data_padrao": data_padrao,
        },
    )

# ============================================================
# DOCUMENTOS DO REALINHAMENTO DE PREÇOS - MODELOS NOVOS
# ============================================================

def caminho_modelo_realinhamento(nome_arquivo):
    return Path(settings.BASE_DIR) / "modelos" / "aditivos" / nome_arquivo


def carregar_realinhamento_completo(realinhamento_id):
    return (
        RealinhamentoPreco.objects.select_related(
            "contrato", "contrato__pregao", "contrato__escola", "contrato__escola__municipio", "contrato__fornecedor",
        )
        .prefetch_related("itens", "itens__contrato_item", "itens__contrato_item__item")
        .get(id=realinhamento_id)
    )


def texto_municipio_escola(escola):
    municipio = getattr(escola, "municipio", None)
    if not municipio:
        return ""
    return f"{municipio.nome}/{municipio.uf}" if getattr(municipio, "uf", "") else municipio.nome or ""


def texto_municipio_nome(escola):
    municipio = getattr(escola, "municipio", None)
    return municipio.nome if municipio else ""


def data_curta_br(data):
    return data.strftime("%d/%m/%Y") if data else ""


def limpar_nome_download(texto):
    return limpar_nome_arquivo(texto).replace(" ", "_")


def substituir_em_todos_elementos(documento, substituicoes):
    substituir_placeholders_documento(documento, substituicoes)


def definir_texto_celula(celula, texto, negrito=False, tamanho=9, alinhamento=WD_ALIGN_PARAGRAPH.CENTER):
    celula.text = str(texto or "")
    celula.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    for paragrafo in celula.paragraphs:
        paragrafo.alignment = alinhamento
        for run in paragrafo.runs:
            run.font.name = "Arial"
            run.font.size = Pt(tamanho)
            run.bold = negrito


def dados_linhas_itens_revisao(realinhamento, incluir_cnpj_fornecedor=False):
    contrato = realinhamento.contrato
    fornecedor = contrato.fornecedor
    linhas = []
    for indice, item_realinhado in enumerate(realinhamento.itens.all(), start=1):
        contrato_item = item_realinhado.contrato_item
        fornecedor_texto = fornecedor.razao_social or ""
        if incluir_cnpj_fornecedor and fornecedor.cnpj:
            fornecedor_texto = f"{fornecedor_texto} - {fornecedor.cnpj}"
        linhas.append([
            str(indice), contrato_item.item.nome_item, contrato_item.marca, contrato_item.unidade,
            fornecedor_texto, formatar_moeda_br(item_realinhado.valor_unitario_novo),
        ])
    return linhas


def preencher_tabela_revisao_precos(documento, realinhamento, tabela_indice=0, incluir_cnpj_fornecedor=False, municipio_no_cabecalho=False):
    if len(documento.tables) <= tabela_indice:
        return
    tabela = documento.tables[tabela_indice]
    contrato = realinhamento.contrato
    municipio = texto_municipio_nome(contrato.escola)

    indice_cabecalho = 0
    if municipio_no_cabecalho and len(tabela.rows) >= 1:
        for celula in tabela.rows[0].cells:
            if "Município" in celula.text:
                definir_texto_celula(celula, f"Município: {municipio}", negrito=True, tamanho=9)
                break
        indice_cabecalho = 1

    while len(tabela.rows) > indice_cabecalho + 1:
        linha = tabela.rows[-1]
        linha._tr.getparent().remove(linha._tr)

    for linha_dados in dados_linhas_itens_revisao(realinhamento, incluir_cnpj_fornecedor=incluir_cnpj_fornecedor):
        nova_linha = tabela.add_row()
        for indice, valor in enumerate(linha_dados):
            if indice < len(nova_linha.cells):
                alinhamento = WD_ALIGN_PARAGRAPH.LEFT if indice in [1, 4] else WD_ALIGN_PARAGRAPH.CENTER
                definir_texto_celula(nova_linha.cells[indice], valor, tamanho=8, alinhamento=alinhamento)
    aplicar_bordas_tabela(tabela)


def inserir_paragrafos_itens_termo_valor(documento, realinhamento):
    paragrafo_alvo = None
    for paragrafo in documento.paragraphs:
        if "fica aditado o valor dos itens" in (paragrafo.text or "").strip().lower():
            paragrafo_alvo = paragrafo
            break
    if paragrafo_alvo is None:
        paragrafo_alvo = documento.add_paragraph("Fica aditado o valor dos Itens:")
    ultimo_elemento = paragrafo_alvo._p
    contrato = realinhamento.contrato
    municipio = texto_municipio_nome(contrato.escola)
    pregao = contrato.pregao
    for indice, item_realinhado in enumerate(realinhamento.itens.all(), start=1):
        contrato_item = item_realinhado.contrato_item
        texto = (
            f"{indice} - {contrato_item.item.nome_item}, marca {contrato_item.marca}, "
            f"adquirido junto ao Processo Licitatório do Pregão Presencial de n.º {pregao.numero}/{pregao.ano}, "
            f"realizado pela Câmara de Negócios do Município de {municipio}/MT, cujo valor unitário "
            f"({contrato_item.unidade}) do produto passa a ser na quantia de {formatar_moeda_br(item_realinhado.valor_unitario_novo)}."
        )
        novo = documento.add_paragraph()
        novo.style = paragrafo_alvo.style
        novo.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        run = novo.add_run(texto)
        run.font.name = "Arial"
        run.font.size = Pt(11)
        ultimo_elemento.addnext(novo._p)
        ultimo_elemento = novo._p


def montar_substituicoes_realinhamento(realinhamento, dados_extra=None):
    dados_extra = dados_extra or {}
    contrato = realinhamento.contrato
    pregao = contrato.pregao
    escola = contrato.escola
    fornecedor = contrato.fornecedor
    municipio_nome = texto_municipio_nome(escola)
    municipio_uf = texto_municipio_escola(escola)
    ano_curto = str(pregao.ano)[-2:]
    data_base = realinhamento.data_termo_aditivo or realinhamento.data_realinhamento or timezone.localdate()
    numero_pregao = f"{pregao.numero}/{pregao.ano}"
    numero_pregao_curto = f"{pregao.numero}/{ano_curto}"
    numero_contrato = contrato.numero_contrato or f"{contrato.id:04d}/{pregao.ano}"
    produtos_resumo = "; ".join([
        f"{item.contrato_item.item.nome_item} - {formatar_moeda_br(item.valor_unitario_novo)}"
        for item in realinhamento.itens.all()
    ])
    endereco_escola = ", ".join([p for p in [
        escola.endereco or "",
        f"nº {escola.numero}" if escola.numero else "",
        f"Bairro {escola.bairro}" if escola.bairro else "",
        municipio_uf,
    ] if p])
    return {
        "_____/202__": numero_contrato,
        "_____/20__": numero_pregao_curto,
        "___/20__": numero_pregao_curto,
        "____/20__": numero_pregao_curto,
        "____/___": numero_pregao,
        "____/202__": numero_pregao,
        "____/202___": numero_pregao,
        "ESCOLA __________________": f"ESCOLA {escola.nome_escola or ''}",
        "A EMPRESA __________________": f"A EMPRESA {fornecedor.razao_social or ''}",
        "A Escola Estadual ________________________": f"A Escola Estadual {escola.nome_escola or ''}",
        "à Rua _________, nº ________, Bairro _____________": f"à {endereco_escola}",
        "no município de _______- MT": f"no município de {municipio_nome}- MT",
        "inscrita no CNPJ nº. ________________": f"inscrita no CNPJ nº. {escola.cnpj or ''}",
        "representada pelo (a) Senhor (a) _____________": f"representada pelo (a) Senhor (a) {escola.presidente_cdce or ''}",
        "(Presidente) __________": f"(Presidente) {escola.presidente_cdce or ''}",
        "a Empresa\n______________________.": f"a Empresa\n{fornecedor.razao_social or ''}.",
        "inscrita no CNPJ/MF sob o nº. ____________": f"inscrita no CNPJ/MF sob o nº. {fornecedor.cnpj or ''}",
        "com sede social\nna Rua ______________, nº ______, bairro _______": f"com sede social\n{fornecedor.endereco or ''}",
        "representada pelo Senhor _________": f"representada pelo Senhor {fornecedor.representante_legal or ''}",
        "RG nº. _________ SSP/____": f"RG nº. {fornecedor.rg_representante or ''} {fornecedor.orgao_expedidor_representante or ''}",
        "CPF/MF\nsob o nº. _________": f"CPF/MF\nsob o nº. {fornecedor.cpf_representante or ''}",
        "16720/2026/UNGR/SEDUC": dados_extra.get("manifestacao_juridica") or "________/____/UNGR/SEDUC",
        "Contrato nº _______/202__": f"Contrato nº {numero_contrato}",
        "Contrato n° _____/202__": f"Contrato n° {numero_contrato}",
        "Município, data mês e ano.": f"{municipio_uf}, {data_por_extenso(data_base)}.",
        "( Nome do presidente CDCE)": escola.presidente_cdce or "",
        "(CPF do presidente CDCE)": escola.cpf_presidente or "",
        "(Razão Social Fornecedor)": fornecedor.razao_social or "",
        "(CNPJ do fornecedor)": fornecedor.cnpj or "",
        "(nome do representante)": fornecedor.representante_legal or "",
        "(CPF do representante)": fornecedor.cpf_representante or "",
        "___________/MT": f"{municipio_nome}/MT" if municipio_nome else "",
        "_________/MT": f"{municipio_nome}/MT" if municipio_nome else "",
        "(MUNICÍPIO)": municipio_nome or "",
        "(RAZÃO SOCIAL DO FORNECEDOR)": fornecedor.razao_social or "",
        "(CNPJ DO FORNECEDOR)": fornecedor.cnpj or "",
        "solicitado pela empresa\n_______________________, CNPJ:": f"solicitado pela empresa\n{fornecedor.razao_social or ''}, CNPJ:",
        "Contratada: _______________; CNPJ\n_______": f"Contratada: {fornecedor.razao_social or ''}; CNPJ\n{fornecedor.cnpj or ''}",
        "(nome do produto) (novo valor)": produtos_resumo,
        "segundo manifestação jurídico nº\n_________________": f"segundo manifestação jurídico nº\n{dados_extra.get('manifestacao_juridica', '')}",
        "Processo n.º _________": f"Processo n.º {dados_extra.get('numero_processo', '')}",
        "PARECER Nº _____/20__ – REVISÃO DE PREÇO": f"PARECER Nº {dados_extra.get('numero_parecer', '')} – REVISÃO DE PREÇO",
        "PARECER Nº _____/20__": f"PARECER Nº {dados_extra.get('numero_parecer', '')}",
        "Processo Administrativo n° ______________": f"Processo Administrativo n° {dados_extra.get('processo_administrativo') or dados_extra.get('numero_processo') or ''}",
        "Sinop/MT, ____ de _____ de ____": f"Sinop/MT, {data_por_extenso(data_base)}",
        "Sinop/MT, ___ de _______de 20__.": f"Sinop/MT, {data_por_extenso(data_base)}.",
        "_____ dias do mês de ____ de ________ (___/___/____)": data_por_extenso(data_base) + f" ({data_curta_br(data_base)})",
        "____________________, Coordenador": f"{dados_extra.get('nome_lavrador_ata', '')}, Coordenador",
        "Representante legal da DRE\n(nome completo CPF e cargo)": (
            f"Representante legal da DRE\n{dados_extra.get('representante_dre', '')} - CPF: {dados_extra.get('cpf_representante_dre', '')} - {dados_extra.get('cargo_representante_dre', '')}"
        ),
        "CNPJ: ___________": f"CNPJ: {fornecedor.cnpj or ''}",
    }


def montar_documento_termo_aditivo_word(realinhamento):
    realinhamento = carregar_realinhamento_completo(realinhamento.id)
    contrato = realinhamento.contrato
    if contrato.status not in [ContratoGerado.STATUS_GERADO, ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO]:
        raise ValueError("O termo aditivo só pode ser gerado para contratos ativos ou parcialmente distratados.")
    if not realinhamento.numero_termo_aditivo or not realinhamento.data_termo_aditivo:
        raise ValueError("Registre o número e a data do termo aditivo antes de gerar o documento.")
    if not realinhamento.itens.exists():
        raise ValueError("Este realinhamento não possui itens para gerar o termo aditivo.")
    modelo_path = caminho_modelo_realinhamento("modelo_termo_aditivo_valor.docx")
    if not modelo_path.exists():
        raise FileNotFoundError("Modelo de termo aditivo não encontrado em modelos/aditivos/modelo_termo_aditivo_valor.docx")
    documento = Document(modelo_path)
    corrigir_margens_documento(documento)
    substituir_em_todos_elementos(documento, montar_substituicoes_realinhamento(realinhamento))
    inserir_paragrafos_itens_termo_valor(documento, realinhamento)
    return documento


DOCUMENTOS_REALINHAMENTO = {
    "extrato": {"titulo": "Extrato do Termo Aditivo", "modelo": "modelo_extrato_termo_aditivo_valor.docx", "nome": "Extrato_Termo_Aditivo", "campos": [("manifestacao_juridica", "Número da Manifestação Jurídica", "text", True), ("numero_processo", "Número do Processo", "text", True), ("representante_dre", "Representante Legal da DRE", "text", True), ("cpf_representante_dre", "CPF", "text", True), ("cargo_representante_dre", "Cargo", "text", True)]},
    "parecer": {"titulo": "Parecer de Revisão de Preços", "modelo": "modelo_parecer_revisao_precos.docx", "nome": "Parecer_Revisao_Precos", "campos": [("numero_parecer", "Número do Parecer da Revisão de Preços. Ex.: 0005/2025", "text", True), ("processo_administrativo", "Número do Processo Administrativo", "text", True)]},
    "ata": {"titulo": "Ata de Revisão de Preços", "modelo": "modelo_ata_revisao_precos.docx", "nome": "Ata_Revisao_Precos", "campos": [("nome_lavrador_ata", "Nome de quem lavra a ata", "text", True)]},
    "resultado": {"titulo": "Resultado Final da Revisão de Preços", "modelo": "modelo_resultado_final_revisao_precos.docx", "nome": "Resultado_Final_Revisao_Precos", "campos": []},
}


def montar_documento_realinhamento_por_tipo(realinhamento, tipo_documento, dados_extra=None):
    if tipo_documento not in DOCUMENTOS_REALINHAMENTO:
        raise ValueError("Tipo de documento inválido.")
    realinhamento = carregar_realinhamento_completo(realinhamento.id)
    config = DOCUMENTOS_REALINHAMENTO[tipo_documento]
    modelo_path = caminho_modelo_realinhamento(config["modelo"])
    if not modelo_path.exists():
        raise FileNotFoundError(f"Modelo não encontrado em modelos/aditivos/{config['modelo']}")
    documento = Document(modelo_path)
    corrigir_margens_documento(documento)
    substituir_em_todos_elementos(documento, montar_substituicoes_realinhamento(realinhamento, dados_extra))
    if tipo_documento == "parecer":
        contrato = realinhamento.contrato
        if len(documento.tables) >= 1 and len(documento.tables[0].rows) >= 2:
            definir_texto_celula(documento.tables[0].rows[1].cells[0], contrato.fornecedor.razao_social, tamanho=10, alinhamento=WD_ALIGN_PARAGRAPH.LEFT)
            definir_texto_celula(documento.tables[0].rows[1].cells[1], contrato.fornecedor.cnpj, tamanho=10, alinhamento=WD_ALIGN_PARAGRAPH.LEFT)
        preencher_tabela_revisao_precos(documento, realinhamento, tabela_indice=1, municipio_no_cabecalho=True)
    elif tipo_documento == "ata":
        preencher_tabela_revisao_precos(documento, realinhamento, tabela_indice=0)
    elif tipo_documento == "resultado":
        preencher_tabela_revisao_precos(documento, realinhamento, tabela_indice=0, incluir_cnpj_fornecedor=True)
    return documento


def resposta_download_docx(documento, nome_base):
    arquivo_saida = BytesIO(); documento.save(arquivo_saida); arquivo_saida.seek(0)
    response = HttpResponse(arquivo_saida.getvalue(), content_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
    response["Content-Disposition"] = f'attachment; filename="{limpar_nome_download(nome_base)}.docx"'
    return response


def resposta_download_pdf(documento, nome_base):
    libreoffice = encontrar_libreoffice()
    if not libreoffice:
        raise FileNotFoundError("LibreOffice não encontrado. Instale o LibreOffice ou verifique se o comando libreoffice/soffice está disponível no PATH.")
    with tempfile.TemporaryDirectory() as pasta_temp:
        pasta_temp_path = Path(pasta_temp)
        caminho_docx = pasta_temp_path / f"{limpar_nome_download(nome_base)}.docx"
        caminho_pdf = pasta_temp_path / f"{limpar_nome_download(nome_base)}.pdf"
        documento.save(caminho_docx)
        resultado = subprocess.run([libreoffice, "--headless", "--convert-to", "pdf", "--outdir", str(pasta_temp_path), str(caminho_docx)], stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, timeout=60)
        if resultado.returncode != 0:
            raise ValueError(resultado.stderr or resultado.stdout or "Erro ao converter documento para PDF.")
        if not caminho_pdf.exists():
            arquivos_pdf = list(pasta_temp_path.glob("*.pdf"))
            if arquivos_pdf:
                caminho_pdf = arquivos_pdf[0]
            else:
                raise ValueError("O LibreOffice não gerou o arquivo PDF esperado.")
        pdf_bytes = caminho_pdf.read_bytes()
    response = HttpResponse(pdf_bytes, content_type="application/pdf")
    response["Content-Disposition"] = f'attachment; filename="{limpar_nome_download(nome_base)}.pdf"'
    return response


@login_required
def gerar_documento_realinhamento(request, realinhamento_id, tipo_documento, formato):
    formato = (formato or "").lower(); tipo_documento = (tipo_documento or "").lower()
    if tipo_documento not in DOCUMENTOS_REALINHAMENTO:
        messages.error(request, "Tipo de documento inválido."); return redirect("documentos:realinhamento_precos")
    if formato not in ["word", "pdf"]:
        messages.error(request, "Formato inválido."); return redirect("documentos:realinhamento_precos")
    realinhamento = get_object_or_404(RealinhamentoPreco.objects.select_related("contrato", "contrato__pregao", "contrato__escola", "contrato__escola__municipio", "contrato__fornecedor"), id=realinhamento_id, status=RealinhamentoPreco.STATUS_REGISTRADO)
    contrato = realinhamento.contrato; config = DOCUMENTOS_REALINHAMENTO[tipo_documento]; campos = config.get("campos", [])
    if request.method != "POST":
        return render(request, "documentos/dados_documento_realinhamento.html", {"realinhamento": realinhamento, "contrato": contrato, "tipo_documento": tipo_documento, "formato": formato, "titulo_documento": config["titulo"], "campos": campos})
    dados_extra = {}
    for nome, rotulo, tipo_campo, obrigatorio in campos:
        valor = request.POST.get(nome, "").strip()
        if obrigatorio and not valor:
            messages.error(request, f"Informe: {rotulo}.")
            return redirect("documentos:gerar_documento_realinhamento", realinhamento_id=realinhamento.id, tipo_documento=tipo_documento, formato=formato)
        dados_extra[nome] = valor
    try:
        documento = montar_documento_realinhamento_por_tipo(realinhamento, tipo_documento, dados_extra)
        nome_base = f"{config['nome']}_{contrato.numero_contrato}_{contrato.escola.nome_escola}_{contrato.fornecedor.razao_social}"
        return resposta_download_pdf(documento, nome_base) if formato == "pdf" else resposta_download_docx(documento, nome_base)
    except Exception as erro:
        messages.error(request, str(erro)); return redirect("documentos:realinhamento_precos")


# ============================================================
# AJUSTES V2 - DOCUMENTOS DE REALINHAMENTO / REVISÃO DE PREÇOS
# ============================================================


def mes_extenso_pt(data):
    meses = [
        "janeiro", "fevereiro", "março", "abril", "maio", "junho",
        "julho", "agosto", "setembro", "outubro", "novembro", "dezembro",
    ]
    if not data:
        return ""
    return meses[data.month - 1]


def data_extenso_simples(data):
    if not data:
        return ""
    return f"{data.day:02d} de {mes_extenso_pt(data)} de {data.year}"


def data_ata_extenso(data):
    if not data:
        return ""
    return f"{data.day:02d} dias do mês de {mes_extenso_pt(data)} de {data.year}"


def texto_pregao_ano(pregao):
    return f"{pregao.numero}/{pregao.ano}" if pregao else ""


def texto_pregao_ano_curto(pregao):
    if not pregao:
        return ""
    return f"{pregao.numero}/{str(pregao.ano)[-2:]}"


def texto_fornecedor_cnpj(fornecedor):
    if not fornecedor:
        return ""
    return f"{fornecedor.razao_social or ''} - CNPJ: {fornecedor.cnpj or ''}"


def produtos_realinhados_texto(realinhamento):
    partes = []
    for item in realinhamento.itens.all():
        ci = item.contrato_item
        partes.append(f"{ci.item.nome_item} - {formatar_moeda_br(item.valor_unitario_novo)}")
    return "; ".join(partes)


def produtos_realinhados_texto_com_marca(realinhamento):
    partes = []
    for item in realinhamento.itens.all():
        ci = item.contrato_item
        partes.append(
            f"{ci.item.nome_item}, marca {ci.marca}, novo valor unitário {formatar_moeda_br(item.valor_unitario_novo)}"
        )
    return "; ".join(partes)


def remover_paragrafo(paragrafo):
    elemento = paragrafo._element
    pai = elemento.getparent()
    if pai is not None:
        pai.remove(elemento)


def remover_paragrafos_modelo_termo(documento):
    remover = []
    for paragrafo in documento.paragraphs:
        texto = (paragrafo.text or "").lower()
        if "(nome do item)" in texto or "valor unitário (unidade de medida)" in texto:
            remover.append(paragrafo)
    for paragrafo in remover:
        remover_paragrafo(paragrafo)


def substituir_em_todos_elementos(documento, substituicoes):
    # Remove chaves vazias e converte valores para string.
    substituicoes = {
        str(chave): str(valor or "")
        for chave, valor in (substituicoes or {}).items()
        if chave is not None and str(chave) != ""
    }
    substituir_placeholders_documento(documento, substituicoes)


def montar_substituicoes_realinhamento(realinhamento, dados_extra=None):
    dados_extra = dados_extra or {}
    contrato = realinhamento.contrato
    pregao = contrato.pregao
    escola = contrato.escola
    fornecedor = contrato.fornecedor
    municipio_nome = texto_municipio_nome(escola)
    municipio_uf = texto_municipio_escola(escola)
    numero_pregao = texto_pregao_ano(pregao)
    numero_pregao_curto = texto_pregao_ano_curto(pregao)
    numero_contrato = contrato.numero_contrato or f"{contrato.id:04d}/{pregao.ano}"
    data_base = realinhamento.data_termo_aditivo or realinhamento.data_realinhamento or timezone.localdate()
    endereco_escola = ", ".join([p for p in [
        escola.endereco or "",
        f"nº {escola.numero}" if escola.numero else "",
        f"Bairro {escola.bairro}" if escola.bairro else "",
        municipio_uf,
    ] if p])

    manifestacao = dados_extra.get("manifestacao_juridica", "")
    numero_processo = dados_extra.get("numero_processo", "")
    processo_adm = dados_extra.get("processo_administrativo") or numero_processo
    numero_parecer = dados_extra.get("numero_parecer", "")
    lavrador = dados_extra.get("nome_lavrador_ata", "")

    return {
        # TERMO ADITIVO
        "AO CONTRATO N°. _____/202__": f"AO CONTRATO N°. {numero_contrato}",
        "PREGÃO PRESENCIAL N.º___/20__": f"PREGÃO PRESENCIAL N.º {numero_pregao}",
        "CELEBRAM A ESCOLA  __________________ E A EMPRESA __________________.": f"CELEBRAM A ESCOLA {escola.nome_escola or ''} E A EMPRESA {fornecedor.razao_social or ''}.",
        "A Escola Estadual ________________________": f"A Escola Estadual {escola.nome_escola or ''}",
        "situada à Rua _________, nº ________, Bairro _____________": f"situada à {endereco_escola}",
        "no município de _______- MT": f"no município de {municipio_nome}- MT",
        "inscrita no CNPJ nº. ________________": f"inscrita no CNPJ nº. {escola.cnpj or ''}",
        "representada pelo (a) Senhor (a) _____________": f"representada pelo (a) Senhor (a) {escola.presidente_cdce or ''}",
        "(Presidente) __________": f"(Presidente) {escola.presidente_cdce or ''}",
        "Empresa ______________________.": f"Empresa {fornecedor.razao_social or ''}.",
        "inscrita no CNPJ/MF sob o nº. ____________": f"inscrita no CNPJ/MF sob o nº. {fornecedor.cnpj or ''}",
        "com sede social na Rua ______________, nº ______, bairro _______": f"com sede social em {fornecedor.endereco or ''}",
        "representada pelo Senhor _________": f"representada pelo Senhor {fornecedor.representante_legal or ''}",
        "RG nº. _________ SSP/____": f"RG nº. {fornecedor.rg_representante or ''} {fornecedor.orgao_expedidor_representante or ''}",
        "sob o nº. _________": f"sob o nº. {fornecedor.cpf_representante or ''}",
        "Manifestação Jurídica de\n16720/2026/UNGR/SEDUC": f"Manifestação Jurídica de\n{manifestacao or '______/____/UNGR/SEDUC'}",
        "Contrato nº _______/202__": f"Contrato nº {numero_contrato}",
        "Contrato n° _____/202__": f"Contrato n° {numero_contrato}",
        "Município, data mês e ano.": f"{municipio_uf}, {data_extenso_simples(data_base)}.",
        "( Nome do presidente CDCE)": escola.presidente_cdce or "",
        "(CPF do presidente CDCE)": escola.cpf_presidente or "",
        "(Razão Social Fornecedor)": fornecedor.razao_social or "",
        "(CNPJ do fornecedor)": fornecedor.cnpj or "",
        "(nome do representante)": fornecedor.representante_legal or "",
        "(CPF do representante)": fornecedor.cpf_representante or "",

        # EXTRATO
        "Pregão Presencial n.º ____/202__": f"Pregão Presencial n.º {numero_pregao}",
        "manifestação jurídico nº _________________": f"manifestação jurídico nº {manifestacao}",
        "Processo n.º _________": f"Processo n.º {numero_processo}",
        "RP n.º ____/202___": f"RP n.º {numero_pregao}",
        "município de _________/MT": f"município de {municipio_nome}/MT",
        "Município de__________": f"Município de {municipio_nome}",
        "Contratada: _______________;  CNPJ _______": f"Contratada: {fornecedor.razao_social or ''}; CNPJ {fornecedor.cnpj or ''}",
        "Produtos realinhados: (nome do produto) (novo valor).": f"Produtos realinhados: {produtos_realinhados_texto(realinhamento)}.",
        "(nome completo CPF e cargo)": f"{dados_extra.get('representante_dre', '')} - CPF: {dados_extra.get('cpf_representante_dre', '')} - {dados_extra.get('cargo_representante_dre', '')}",

        # PARECER
        "PARECER Nº _____/20__ – REVISÃO DE PREÇO": f"PARECER Nº {numero_parecer} – REVISÃO DE PREÇO",
        "PARECER Nº  _____/20__ – REVISÃO DE PREÇO": f"PARECER Nº {numero_parecer} – REVISÃO DE PREÇO",
        "PARECER Nº _____/20__": f"PARECER Nº {numero_parecer}",
        "Ref.: Pregão Presencial SRP no ____/___": f"Ref.: Pregão Presencial SRP no {numero_pregao}",
        "Processo Administrativo n° ______________": f"Processo Administrativo n° {processo_adm}",
        "Sinop/MT, ____  de _____ de ____": f"Sinop/MT, {data_extenso_simples(data_base)}",
        "Pregão Presencial nº ____/____- (MUNICÍPIO)": f"Pregão Presencial nº {numero_pregao}- {municipio_nome}",
        "(RAZÃO SOCIAL DO FORNECEDOR)": fornecedor.razao_social or "",
        "(CNPJ DO FORNECEDOR)": fornecedor.cnpj or "",
        "Município: _____________": f"Município: {municipio_nome}",

        # ATA
        "Referente Pregão Presencial SRP no ____/20__, Município de __________": f"Referente Pregão Presencial SRP no {numero_pregao}, Município de {municipio_nome}",
        "Aos _____ dias do mês de ____ de ________ (___/___/____)": f"Aos {data_ata_extenso(data_base)} ({data_curta_br(data_base)})",
        "pregão ____/20__- (MUNICÍPIO)": f"pregão {numero_pregao}- {municipio_nome}",
        "solicitado pela empresa _______________________, CNPJ: _________": f"solicitado pela empresa {fornecedor.razao_social or ''}, CNPJ: {fornecedor.cnpj or ''}",
        "eu, ____________________, Coordenador": f"eu, {lavrador}, Coordenador",

        # RESULTADO FINAL
        "RESULTADO DO PREGÃO PRESENCIAL SRP Nº ______/20___ – (MUNICÍPIO)": f"RESULTADO DO PREGÃO PRESENCIAL SRP Nº {numero_pregao} – {municipio_nome}",
        "Pregão Presencial SRP Nº ______/20___ – (MUNICÍPIO)": f"Pregão Presencial SRP Nº {numero_pregao} – {municipio_nome}",
        "fornecedor _______________________ - CNPJ: ___________": f"fornecedor {fornecedor.razao_social or ''} - CNPJ: {fornecedor.cnpj or ''}",
        "Sinop/MT, ___  de _______de 20__.": f"Sinop/MT, {data_extenso_simples(data_base)}.",
        "Sinop/MT, ___ de _______de 20__.": f"Sinop/MT, {data_extenso_simples(data_base)}.",
    }


def inserir_paragrafos_itens_termo_valor(documento, realinhamento):
    remover_paragrafos_modelo_termo(documento)
    paragrafo_alvo = None
    for paragrafo in documento.paragraphs:
        if "fica aditado o valor dos itens" in (paragrafo.text or "").strip().lower():
            paragrafo_alvo = paragrafo
            break
    if paragrafo_alvo is None:
        paragrafo_alvo = documento.add_paragraph("Fica aditado o valor dos Itens:")
    ultimo_elemento = paragrafo_alvo._p
    contrato = realinhamento.contrato
    municipio = texto_municipio_nome(contrato.escola)
    pregao = contrato.pregao
    for indice, item_realinhado in enumerate(realinhamento.itens.all(), start=1):
        contrato_item = item_realinhado.contrato_item
        texto = (
            f"{indice} - {contrato_item.item.nome_item}, marca {contrato_item.marca}, "
            f"adquirido junto ao Processo Licitatório do Pregão Presencial de n.º {texto_pregao_ano(pregao)}, "
            f"realizado pela Câmara de Negócios do Município de {municipio}/MT, cujo valor unitário "
            f"({contrato_item.unidade}) do produto passa a ser na quantia de {formatar_moeda_br(item_realinhado.valor_unitario_novo)}."
        )
        novo = documento.add_paragraph()
        novo.style = paragrafo_alvo.style
        novo.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        run = novo.add_run(texto)
        run.font.name = "Arial"
        run.font.size = Pt(11)
        ultimo_elemento.addnext(novo._p)
        ultimo_elemento = novo._p


def preencher_tabela_revisao_precos(documento, realinhamento, tabela_indice=0, incluir_cnpj_fornecedor=False, municipio_no_cabecalho=False):
    if len(documento.tables) <= tabela_indice:
        return
    tabela = documento.tables[tabela_indice]
    municipio = texto_municipio_nome(realinhamento.contrato.escola)
    indice_cabecalho = 0
    if municipio_no_cabecalho and len(tabela.rows) >= 1:
        for celula in tabela.rows[0].cells:
            if "Município" in celula.text:
                definir_texto_celula(celula, f"Município: {municipio}", negrito=True, tamanho=9)
                break
        indice_cabecalho = 1
    while len(tabela.rows) > indice_cabecalho + 1:
        linha = tabela.rows[-1]
        linha._tr.getparent().remove(linha._tr)
    for linha_dados in dados_linhas_itens_revisao(realinhamento, incluir_cnpj_fornecedor=incluir_cnpj_fornecedor):
        nova_linha = tabela.add_row()
        for indice, valor in enumerate(linha_dados):
            if indice < len(nova_linha.cells):
                alinhamento = WD_ALIGN_PARAGRAPH.LEFT if indice in [1, 4] else WD_ALIGN_PARAGRAPH.CENTER
                definir_texto_celula(nova_linha.cells[indice], valor, tamanho=8, alinhamento=alinhamento)
    aplicar_bordas_tabela(tabela)


def montar_documento_termo_aditivo_word(realinhamento):
    realinhamento = carregar_realinhamento_completo(realinhamento.id)
    contrato = realinhamento.contrato
    if contrato.status not in [ContratoGerado.STATUS_GERADO, ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO]:
        raise ValueError("O termo aditivo só pode ser gerado para contratos ativos ou parcialmente distratados.")
    if not realinhamento.numero_termo_aditivo or not realinhamento.data_termo_aditivo:
        raise ValueError("Registre o número e a data do termo aditivo antes de gerar o documento.")
    if not realinhamento.itens.exists():
        raise ValueError("Este realinhamento não possui itens para gerar o termo aditivo.")
    modelo_path = caminho_modelo_realinhamento("modelo_termo_aditivo_valor.docx")
    if not modelo_path.exists():
        raise FileNotFoundError("Modelo de termo aditivo não encontrado em modelos/aditivos/modelo_termo_aditivo_valor.docx")
    documento = Document(modelo_path)
    corrigir_margens_documento(documento)
    substituir_em_todos_elementos(documento, montar_substituicoes_realinhamento(realinhamento))
    inserir_paragrafos_itens_termo_valor(documento, realinhamento)
    return documento


def montar_documento_realinhamento_por_tipo(realinhamento, tipo_documento, dados_extra=None):
    if tipo_documento not in DOCUMENTOS_REALINHAMENTO:
        raise ValueError("Tipo de documento inválido.")
    realinhamento = carregar_realinhamento_completo(realinhamento.id)
    config = DOCUMENTOS_REALINHAMENTO[tipo_documento]
    modelo_path = caminho_modelo_realinhamento(config["modelo"])
    if not modelo_path.exists():
        raise FileNotFoundError(f"Modelo não encontrado em modelos/aditivos/{config['modelo']}")
    documento = Document(modelo_path)
    corrigir_margens_documento(documento)
    substituir_em_todos_elementos(documento, montar_substituicoes_realinhamento(realinhamento, dados_extra))
    if tipo_documento == "parecer":
        contrato = realinhamento.contrato
        if len(documento.tables) >= 1 and len(documento.tables[0].rows) >= 2:
            definir_texto_celula(documento.tables[0].rows[1].cells[0], contrato.fornecedor.razao_social, tamanho=10, alinhamento=WD_ALIGN_PARAGRAPH.LEFT)
            definir_texto_celula(documento.tables[0].rows[1].cells[1], contrato.fornecedor.cnpj, tamanho=10, alinhamento=WD_ALIGN_PARAGRAPH.LEFT)
        preencher_tabela_revisao_precos(documento, realinhamento, tabela_indice=1, municipio_no_cabecalho=True)
    elif tipo_documento == "ata":
        preencher_tabela_revisao_precos(documento, realinhamento, tabela_indice=0)
    elif tipo_documento == "resultado":
        preencher_tabela_revisao_precos(documento, realinhamento, tabela_indice=0, incluir_cnpj_fornecedor=True)
    return documento

# ============================================================
# CHAMADA PÚBLICA - ADJUDICAÇÃO UNIFICADA
# ============================================================

def decimal_br_para_decimal(valor):
    """
    Converte quantidade digitada no padrão brasileiro para Decimal.

    Exemplos:
    1.939      -> 1939
    12.000     -> 12000
    1.939,500  -> 1939.500
    849        -> 849
    849,5      -> 849.5
    1,939      -> 1.939
    """
    texto = str(valor or "").strip()

    if not texto:
        return Decimal("0")

    texto = (
        texto.replace("R$", "")
        .replace(" ", "")
        .replace("\xa0", "")
        .strip()
    )

    if "," in texto:
        # Padrão brasileiro: pontos são milhares e vírgula é decimal.
        texto = texto.replace(".", "").replace(",", ".")
    elif "." in texto:
        partes = texto.split(".")

        # 1.939 / 12.000 / 1.939.500 => separador de milhar.
        if (
            len(partes) > 1
            and partes[0].isdigit()
            and all(parte.isdigit() and len(parte) == 3 for parte in partes[1:])
        ):
            texto = "".join(partes)

    return Decimal(texto)


def garantir_itens_chamada_publica(pregao):
    """
    Sincroniza PregaoItem com o QuantitativoPregao atual da Chamada Pública.

    Regras:
    - não depende de QuantitativoEscola;
    - cria itens adicionados posteriormente ao quantitativo do certame;
    - atualiza quantidade_total dos itens já existentes;
    - preserva PregaoItem antigos/IDs para não apagar adjudicações e histórico;
    - novos itens recebem ordem após a maior ordem existente.
    """
    quantitativos = list(
        QuantitativoPregao.objects.filter(pregao=pregao)
        .select_related("item")
        .order_by("item__nome_item", "item_id")
    )

    with transaction.atomic():
        existentes = list(
            PregaoItem.objects.select_for_update()
            .filter(pregao=pregao)
            .order_by("ordem", "id")
        )

        por_item = {
            registro.item_id: registro
            for registro in existentes
        }

        ultima_ordem = max(
            (registro.ordem for registro in existentes),
            default=0,
        )

        for quantitativo in quantitativos:
            registro = por_item.get(quantitativo.item_id)

            if registro:
                if registro.quantidade_total != quantitativo.quantidade:
                    registro.quantidade_total = quantitativo.quantidade
                    registro.save(update_fields=["quantidade_total"])
                continue

            ultima_ordem += 1
            registro = PregaoItem.objects.create(
                pregao=pregao,
                item=quantitativo.item,
                ordem=ultima_ordem,
                quantidade_total=quantitativo.quantidade,
                status=PregaoItem.STATUS_PENDENTE,
            )
            por_item[quantitativo.item_id] = registro

    return len(quantitativos)


def calcular_status_chamada_publica(pregao):
    """
    Calcula a situação da Chamada Pública pela cobertura dos fornecedores
    participantes: adjudicação principal, cadastro reserva válido ou nova
    adjudicação registrada ao fornecedor reserva.

    - Nenhum fornecedor contemplado: Não iniciado.
    - Parte dos fornecedores contemplada: Em andamento.
    - Todos contemplados em pelo menos uma dessas situações: Finalizado.

    O cadastro reserva não equivale a adjudicação nem a contratação.
    Sua inclusão serve exclusivamente ao cálculo de status para exibição.
    O campo Pregao.status não é gravado por esta rotina.
    """
    if pregao.tipo_certame != Pregao.TIPO_CHAMADA_PUBLICA:
        return pregao.status

    # Preserva o critério existente de participação na Chamada Pública.
    fornecedores_participantes = set(
        pregao.fornecedores.filter(
            tipo_fornecedor_chamada__in=[
                Fornecedor.TIPO_INDIVIDUAL,
                Fornecedor.TIPO_GRUPO_FORMAL,
            ],
        ).values_list("id", flat=True)
    )

    if not fornecedores_participantes:
        return Pregao.STATUS_NAO_INICIADO

    fornecedores_adjudicados = set(
        ResultadoChamadaPublicaItem.objects.filter(
            pregao=pregao,
            status=ResultadoChamadaPublicaItem.STATUS_REGISTRADO,
            quantidade_adjudicada__gt=0,
            fornecedor_id__in=fornecedores_participantes,
        )
        .order_by()
        .values_list("fornecedor_id", flat=True)
        .distinct()
    )

    # Inclui fornecedores exclusivamente no cadastro reserva. Usa a
    # quantidade cadastrada, não o saldo: uma reserva já utilizada continua
    # sendo uma participação válida. Exclui desistentes e cancelados.
    fornecedores_reserva = set(
        CadastroReservaChamadaPublica.objects.filter(
            pregao=pregao,
            status__in=[
                CadastroReservaChamadaPublica.STATUS_AGUARDANDO,
                CadastroReservaChamadaPublica.STATUS_AGUARDANDO_CONTRATO,
                CadastroReservaChamadaPublica.STATUS_CONTRATADO,
                CadastroReservaChamadaPublica.STATUS_ATIVO,
            ],
            quantidade_reserva__gt=0,
            fornecedor_id__in=fornecedores_participantes,
        )
        .order_by()
        .values_list("fornecedor_id", flat=True)
        .distinct()
    )

    # Uma nova adjudicação registrada também contempla o fornecedor, mesmo
    # que a reserva tenha mudado de situação após uma contratação anterior.
    fornecedores_readjudicados = set(
        AdjudicacaoReservaChamadaPublica.objects.filter(
            pregao=pregao,
            status=AdjudicacaoReservaChamadaPublica.STATUS_REGISTRADO,
            quantidade_adjudicada__gt=0,
            fornecedor_reserva_id__in=fornecedores_participantes,
        )
        .order_by()
        .values_list("fornecedor_reserva_id", flat=True)
        .distinct()
    )

    fornecedores_contemplados = (
        fornecedores_adjudicados
        | fornecedores_reserva
        | fornecedores_readjudicados
    )

    if not fornecedores_contemplados:
        return Pregao.STATUS_NAO_INICIADO

    if fornecedores_participantes.issubset(fornecedores_contemplados):
        return Pregao.STATUS_FINALIZADO

    return Pregao.STATUS_EM_ANDAMENTO


def aplicar_status_calculado_chamada_publica(pregao):
    """
    Ajusta apenas a instância em memória para que os templates existentes
    continuem usando {{ chamada.get_status_display }} / {{ pregao.get_status_display }}.

    Nenhum save() é executado.
    """
    if pregao and pregao.tipo_certame == Pregao.TIPO_CHAMADA_PUBLICA:
        pregao.status = calcular_status_chamada_publica(pregao)

    return pregao


def obter_chamadas_publicas_projetos():
    chamadas = list(
        Pregao.objects.filter(tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA)
        .prefetch_related("municipios", "fornecedores")
        .order_by("-ano", "-numero")
    )

    for chamada in chamadas:
        aplicar_status_calculado_chamada_publica(chamada)

    return chamadas


def fornecedores_validos_chamada_publica(pregao):
    return (
        pregao.fornecedores.filter(
            ativo=True,
            tipo_fornecedor_chamada__in=[
                Fornecedor.TIPO_INDIVIDUAL,
                Fornecedor.TIPO_GRUPO_FORMAL,
            ],
        )
        .order_by("razao_social")
    )


def total_adjudicado_item_chamada(pregao, pregao_item, projeto_excluir=None):
    queryset = ResultadoChamadaPublicaItem.objects.filter(
        pregao=pregao,
        pregao_item=pregao_item,
        status=ResultadoChamadaPublicaItem.STATUS_REGISTRADO,
    )

    if projeto_excluir:
        queryset = queryset.exclude(projeto=projeto_excluir)

    return queryset.aggregate(total=Sum("quantidade_adjudicada")).get("total") or Decimal("0.000")


def totais_adjudicados_por_fornecedor_ano(fornecedor_ids, ano, projeto_excluir=None):
    """Totais separados, apenas de adjudicações registradas no ano do certame."""
    fornecedor_ids = list(fornecedor_ids)
    principais = ResultadoChamadaPublicaItem.objects.filter(
        fornecedor_id__in=fornecedor_ids,
        pregao__ano=ano,
        status=ResultadoChamadaPublicaItem.STATUS_REGISTRADO,
    )
    if projeto_excluir is not None:
        principais = principais.exclude(projeto=projeto_excluir)

    reservas = AdjudicacaoReservaChamadaPublica.objects.filter(
        fornecedor_reserva_id__in=fornecedor_ids,
        pregao__ano=ano,
        status=AdjudicacaoReservaChamadaPublica.STATUS_REGISTRADO,
    )
    # CadastroReservaChamadaPublica (Aguardando) não representa adjudicação.
    # Apenas a adjudicação formal, inclusive quando aguarda contrato, conta.
    total_principal = {
        linha["fornecedor_id"]: linha["total"]
        for linha in principais.order_by().values("fornecedor_id").annotate(total=Sum("valor_total"))
    }
    total_reserva = {
        linha["fornecedor_reserva_id"]: linha["total"]
        for linha in reservas.order_by().values("fornecedor_reserva_id").annotate(total=Sum("valor_total"))
    }
    return {
        fornecedor_id: (
            total_principal.get(fornecedor_id) or Decimal("0.00"),
            total_reserva.get(fornecedor_id) or Decimal("0.00"),
        )
        for fornecedor_id in fornecedor_ids
    }


def total_adjudicado_fornecedor_ano(fornecedor, ano, projeto_excluir=None):
    principal, reserva = totais_adjudicados_por_fornecedor_ano(
        [fornecedor.id], ano, projeto_excluir=projeto_excluir,
    )[fornecedor.id]
    return principal + reserva


def contexto_form_adjudicacao(request, pregao, fornecedores, linhas_itens, projeto=None):
    """Contexto financeiro e dados do formulário, comum às duas telas."""
    fornecedores = list(fornecedores)
    totais = totais_adjudicados_por_fornecedor_ano(
        [fornecedor.id for fornecedor in fornecedores],
        pregao.ano,
        projeto_excluir=projeto,
    )
    resumo = {}
    for fornecedor in fornecedores:
        principal, reserva = totais[fornecedor.id]
        limite = fornecedor.limite_anual_chamada_publica or Decimal("0.00")
        saldo = limite - principal - reserva
        resumo[str(fornecedor.id)] = {
            "cafs": 1 if fornecedor.tipo_fornecedor_chamada == Fornecedor.TIPO_INDIVIDUAL else fornecedor.quantidade_caf_dap,
            "limite": formatar_moeda_br(limite),
            "principal": formatar_moeda_br(principal),
            "reserva": formatar_moeda_br(reserva),
            "saldo": formatar_moeda_br(saldo),
            "saldo_negativo": saldo < 0,
        }

    dados_post = request.POST if request.method == "POST" else {}
    campos_restaurar = None
    if request.method == "POST":
        campos_restaurar = {
            nome: dados_post.get(nome, "")
            for nome in ("fornecedor", "cronograma_entrega", "observacoes")
        }
        for linha in linhas_itens:
            item_id = linha["item_pregao"].id
            for prefixo in ("marca", "quantidade"):
                nome = f"{prefixo}_{item_id}"
                if nome in dados_post:
                    campos_restaurar[nome] = dados_post.get(nome, "")

    return {
        "pregao": pregao,
        "fornecedores": fornecedores,
        "linhas_itens": linhas_itens,
        "projeto": projeto,
        "modo_edicao": projeto is not None,
        "dados_post": dados_post,
        "resumo_financeiro_fornecedores": resumo,
        "campos_adjudicacao_restaurar": campos_restaurar,
    }



def renderizar_form_adjudicacao(request, pregao, fornecedores, linhas_itens, projeto=None):
    contexto = contexto_form_adjudicacao(
        request, pregao, fornecedores, linhas_itens, projeto=projeto,
    )
    # O marcador só escolhe o template de retorno; não concede permissões.
    # O POST continua passando pela mesma view autenticada e pelas validações.
    if (
        projeto is None
        and request.method == "POST"
        and request.POST.get("origem_adjudicacao") == "resultado"
        and not usuario_eh_consulta_escola(request)
    ):
        contexto.update({
            "chamadas_publicas": obter_chamadas_publicas_projetos(),
            "aba": "nova_adjudicacao",
            "dentro_resultado": True,
        })
        return render(request, "documentos/resultado_chamada_publica.html", contexto)

    return render(request, "documentos/registrar_projeto_venda.html", contexto)


@login_required
def projetos_venda(request):
    """
    Tela principal da adjudicação da Chamada Pública.

    O Projeto de Venda físico permanece como documento entregue pelo fornecedor.
    No sistema, esta tela lista os registros de adjudicação feitos a partir dele.
    """
    chamadas_publicas = obter_chamadas_publicas_projetos()

    pregao_id = request.GET.get("pregao")
    pregao = None

    projetos = (
        ProjetoVenda.objects.select_related("pregao", "fornecedor")
        .prefetch_related("itens", "resultados")
        .order_by("-criado_em")
    )

    if pregao_id:
        pregao = get_object_or_404(Pregao, id=pregao_id, tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA)
        aplicar_status_calculado_chamada_publica(pregao)
        projetos = projetos.filter(pregao=pregao)

    return render(
        request,
        "documentos/projetos_venda.html",
        {
            "chamadas_publicas": chamadas_publicas,
            "pregao": pregao,
            "projetos": projetos,
        },
    )


def montar_contexto_registro_projeto_venda(pregao, projeto=None):
    """
    Monta exclusivamente o contexto da adjudicação principal.

    O Cadastro Reserva passa a ter fluxo próprio e não é mais criado,
    alterado ou cancelado por esta tela.
    """
    garantir_itens_chamada_publica(pregao)

    fornecedores = fornecedores_validos_chamada_publica(pregao)

    itens_com_quantitativo = QuantitativoPregao.objects.filter(
        pregao=pregao,
    ).values_list("item_id", flat=True)

    itens_pregao = (
        PregaoItem.objects.filter(
            pregao=pregao,
            item_id__in=itens_com_quantitativo,
            media_preco__isnull=False,
        )
        .select_related("item")
        .order_by("ordem", "item__nome_item")
    )

    itens_salvos = {}

    if projeto:
        itens_salvos = {
            item_salvo.pregao_item_id: item_salvo
            for item_salvo in ProjetoVendaItem.objects.filter(projeto=projeto)
            .select_related("pregao_item", "item")
        }

    linhas_itens = []

    for item_pregao in itens_pregao:
        item_salvo = itens_salvos.get(item_pregao.id)
        ja_adjudicada = total_adjudicado_item_chamada(
            pregao=pregao,
            pregao_item=item_pregao,
            projeto_excluir=projeto,
        )
        saldo_restante = item_pregao.quantidade_total - ja_adjudicada

        linhas_itens.append(
            {
                "item_pregao": item_pregao,
                "item_salvo": item_salvo,
                "media_preco": item_pregao.media_preco,
                "ja_adjudicada": ja_adjudicada,
                "saldo_restante": saldo_restante,
            }
        )

    return fornecedores, linhas_itens



def ler_cadastros_reserva_post(
    request,
    pregao,
    linhas_itens,
    fornecedor_principal,
    projeto=None,
):
    """
    Lê e valida o cadastro reserva informado na tabela da adjudicação.

    O cadastro reserva:
    - é opcional;
    - não consome saldo adjudicado;
    - não entra no limite anual neste momento;
    - precisa ter fornecedor e quantidade informados em conjunto;
    - não pode usar fornecedor que já seja adjudicatário principal do mesmo item.
    """
    reservas_digitadas = []
    erros = []

    fornecedores_vinculados_ids = set(
        pregao.fornecedores.filter(
            ativo=True,
            tipo_fornecedor_chamada__in=[
                Fornecedor.TIPO_INDIVIDUAL,
                Fornecedor.TIPO_GRUPO_FORMAL,
            ],
        ).values_list("id", flat=True)
    )

    for linha in linhas_itens:
        item_pregao = linha["item_pregao"]

        fornecedor_reserva_texto = (
            request.POST.get(
                f"fornecedor_reserva_{item_pregao.id}",
                "",
            )
            or ""
        ).strip()

        quantidade_reserva_texto = (
            request.POST.get(
                f"quantidade_reserva_{item_pregao.id}",
                "",
            )
            or ""
        ).strip()

        marca_reserva_texto = (
            request.POST.get(
                f"marca_reserva_{item_pregao.id}",
                "",
            )
            or ""
        ).strip()

        linha["fornecedor_reserva_id"] = fornecedor_reserva_texto
        linha["quantidade_reserva_valor"] = quantidade_reserva_texto
        linha["marca_reserva_valor"] = marca_reserva_texto

        if not fornecedor_reserva_texto and not quantidade_reserva_texto:
            reservas_digitadas.append(
                {
                    "pregao_item": item_pregao,
                    "fornecedor": None,
                    "quantidade": None,
                    "marca": "",
                }
            )
            continue

        if not fornecedor_reserva_texto:
            erros.append(
                f"Selecione o fornecedor reserva do item "
                f"'{item_pregao.item.nome_item}' ou deixe também a quantidade vazia."
            )
            continue

        if not quantidade_reserva_texto:
            erros.append(
                f"Informe a quantidade do cadastro reserva do item "
                f"'{item_pregao.item.nome_item}' ou deixe também o fornecedor vazio."
            )
            continue

        try:
            fornecedor_reserva_id = int(fornecedor_reserva_texto)
        except (TypeError, ValueError):
            erros.append(
                f"O fornecedor reserva informado para o item "
                f"'{item_pregao.item.nome_item}' é inválido."
            )
            continue

        if fornecedor_reserva_id not in fornecedores_vinculados_ids:
            erros.append(
                f"O fornecedor reserva do item '{item_pregao.item.nome_item}' "
                f"não está vinculado a esta Chamada Pública."
            )
            continue

        fornecedor_reserva = Fornecedor.objects.filter(
            id=fornecedor_reserva_id,
        ).first()

        if not fornecedor_reserva:
            erros.append(
                f"O fornecedor reserva do item '{item_pregao.item.nome_item}' "
                f"não foi encontrado."
            )
            continue

        try:
            quantidade_reserva = decimal_br_para_decimal(
                quantidade_reserva_texto
            )
        except InvalidOperation:
            erros.append(
                f"A quantidade do cadastro reserva do item "
                f"'{item_pregao.item.nome_item}' é inválida."
            )
            continue

        if quantidade_reserva <= 0:
            erros.append(
                f"A quantidade do cadastro reserva do item "
                f"'{item_pregao.item.nome_item}' deve ser maior que zero."
            )
            continue

        if quantidade_reserva > item_pregao.quantidade_total:
            erros.append(
                f"A quantidade do cadastro reserva do item "
                f"'{item_pregao.item.nome_item}' não pode ultrapassar "
                f"o quantitativo total do certame ({item_pregao.quantidade_total})."
            )
            continue

        # Fornecedores principais já adjudicados para este item, desconsiderando
        # o projeto que está sendo editado.
        principais_queryset = ResultadoChamadaPublicaItem.objects.filter(
            pregao=pregao,
            pregao_item=item_pregao,
            status=ResultadoChamadaPublicaItem.STATUS_REGISTRADO,
        )

        if projeto:
            principais_queryset = principais_queryset.exclude(
                projeto=projeto
            )

        fornecedores_principais_ids = set(
            principais_queryset.values_list("fornecedor_id", flat=True)
        )

        # Se o fornecedor atual receber quantidade principal neste mesmo POST,
        # também não pode ser o fornecedor reserva.
        quantidade_principal_texto = (
            request.POST.get(
                f"quantidade_{item_pregao.id}",
                "",
            )
            or ""
        ).strip()

        quantidade_principal = Decimal("0.000")
        if quantidade_principal_texto:
            try:
                quantidade_principal = decimal_br_para_decimal(
                    quantidade_principal_texto
                )
            except InvalidOperation:
                quantidade_principal = Decimal("0.000")

        if quantidade_principal > 0 and fornecedor_principal:
            fornecedores_principais_ids.add(fornecedor_principal.id)

        if fornecedor_reserva.id in fornecedores_principais_ids:
            erros.append(
                f"O fornecedor reserva do item '{item_pregao.item.nome_item}' "
                f"não pode ser o mesmo fornecedor adjudicado como principal "
                f"para esse item."
            )
            continue

        cadastro_existente = CadastroReservaChamadaPublica.objects.filter(
            pregao_item=item_pregao,
            ordem_classificacao=1,
        ).first()

        if cadastro_existente and cadastro_existente.quantidade_utilizada > 0:
            if fornecedor_reserva.id != cadastro_existente.fornecedor_id:
                erros.append(
                    f"Não é possível trocar o fornecedor reserva do item "
                    f"'{item_pregao.item.nome_item}' porque já existe "
                    f"quantidade utilizada deste cadastro."
                )
                continue

            if quantidade_reserva < cadastro_existente.quantidade_utilizada:
                erros.append(
                    f"A quantidade do cadastro reserva do item "
                    f"'{item_pregao.item.nome_item}' não pode ser menor que "
                    f"a quantidade já utilizada "
                    f"({cadastro_existente.quantidade_utilizada})."
                )
                continue

        reservas_digitadas.append(
            {
                "pregao_item": item_pregao,
                "fornecedor": fornecedor_reserva,
                "quantidade": quantidade_reserva,
                "marca": marca_reserva_texto,
            }
        )

    return reservas_digitadas, erros


def sincronizar_cadastros_reserva_chamada(
    request,
    pregao,
    reservas_digitadas,
):
    """
    Cria/atualiza um único cadastro reserva por PregaoItem.

    As regras de negócio já foram validadas por ler_cadastros_reserva_post().
    Aqui evitamos full_clean() redundante durante a transação e usamos
    update_or_create(), coerente com o OneToOneField de pregao_item.
    """
    usuario = request.user if request.user.is_authenticated else None

    for reserva in reservas_digitadas:
        item_pregao = reserva["pregao_item"]
        fornecedor = reserva["fornecedor"]
        quantidade = reserva["quantidade"]
        marca = (reserva.get("marca") or "").strip()

        if fornecedor is None or quantidade is None:
            CadastroReservaChamadaPublica.objects.filter(
                pregao_item=item_pregao,
                status=CadastroReservaChamadaPublica.STATUS_ATIVO,
            ).update(
                status=CadastroReservaChamadaPublica.STATUS_CANCELADO,
            )
            continue

        defaults = {
            "pregao": pregao,
            "item": item_pregao.item,
            "fornecedor": fornecedor,
            "quantidade_reserva": quantidade,
            "marca": marca,
            "status": CadastroReservaChamadaPublica.STATUS_ATIVO,
        }

        if usuario:
            defaults["registrado_por"] = usuario

        CadastroReservaChamadaPublica.objects.update_or_create(
            pregao_item=item_pregao,
            ordem_classificacao=1,
            defaults=defaults,
        )


def _mensagem_erro_adjudicacao(erro):
    if isinstance(erro, ValidationError):
        if hasattr(erro, "messages") and erro.messages:
            return " ".join(str(mensagem) for mensagem in erro.messages)
        if hasattr(erro, "message_dict"):
            mensagens = []
            for campo, lista in erro.message_dict.items():
                for mensagem in lista:
                    mensagens.append(str(mensagem))
            if mensagens:
                return " ".join(mensagens)

    return str(erro) or "Não foi possível salvar a adjudicação."


def salvar_adjudicacao_unificada(
    request,
    pregao,
    fornecedor,
    cronograma_entrega,
    observacoes,
    itens_digitados,
    reservas_digitadas=None,
    projeto=None,
):
    with transaction.atomic():
        if projeto is None:
            projeto = ProjetoVenda.objects.create(
                pregao=pregao,
                fornecedor=fornecedor,
                data_entrega=timezone.localdate(),
                cronograma_entrega=cronograma_entrega,
                observacoes=observacoes,
                valor_total=Decimal("0.00"),
                registrado_por=request.user if request.user.is_authenticated else None,
            )
        else:
            ResultadoChamadaPublicaItem.objects.filter(projeto=projeto).delete()
            projeto.itens.all().delete()

            projeto.fornecedor = fornecedor
            projeto.data_entrega = timezone.localdate()
            projeto.cronograma_entrega = cronograma_entrega
            projeto.observacoes = observacoes
            projeto.valor_total = Decimal("0.00")
            projeto.status = ProjetoVenda.STATUS_REGISTRADO
            projeto.save(
                update_fields=[
                    "fornecedor",
                    "data_entrega",
                    "cronograma_entrega",
                    "observacoes",
                    "valor_total",
                    "status",
                    "atualizado_em",
                ]
            )

        valor_total_geral = Decimal("0.00")

        for item in itens_digitados:
            projeto_item = ProjetoVendaItem.objects.create(
                projeto=projeto,
                pregao_item=item["pregao_item"],
                item=item["item"],
                marca=item["marca"],
                quantidade_ofertada=item["quantidade"],
                valor_unitario=item["valor_unitario"],
                valor_total=item["valor_total"],
                cronograma_entrega="",
            )

            ResultadoChamadaPublicaItem.objects.create(
                pregao=pregao,
                projeto=projeto,
                projeto_item=projeto_item,
                fornecedor=fornecedor,
                pregao_item=item["pregao_item"],
                item=item["item"],
                quantidade_adjudicada=item["quantidade"],
                valor_unitario=item["valor_unitario"],
                valor_total=item["valor_total"],
                registrado_por=request.user if request.user.is_authenticated else None,
            )

            valor_total_geral += item["valor_total"]

        projeto.valor_total = valor_total_geral
        projeto.save(update_fields=["valor_total", "atualizado_em"])

        if reservas_digitadas is not None:
            sincronizar_cadastros_reserva_chamada(
                request=request,
                pregao=pregao,
                reservas_digitadas=reservas_digitadas,
            )

        return projeto


@login_required
def registrar_projeto_venda(request, pregao_id):
    if usuario_eh_consulta_escola(request):
        messages.error(request, "Seu perfil permite apenas consultar informações. Esta ação não está disponível para usuários Consulta/Escola.")
        return redirect("documentos:resultado_chamada_publica")

    """
    Registra diretamente a adjudicação da Chamada Pública.

    O nome da URL foi mantido para não quebrar rotas/migrations anteriores,
    mas o fluxo agora é de adjudicação direta, sem etapa separada de Projeto de Venda.
    """
    pregao = get_object_or_404(Pregao, id=pregao_id, tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA)
    aplicar_status_calculado_chamada_publica(pregao)

    fornecedores, linhas_itens = montar_contexto_registro_projeto_venda(pregao)

    if request.method == "POST":
        fornecedor_id = request.POST.get("fornecedor")
        cronograma_entrega = (request.POST.get("cronograma_entrega") or "").strip()
        observacoes = (request.POST.get("observacoes") or "").strip()

        if not fornecedor_id:
            messages.error(request, "Selecione o fornecedor.")
            return renderizar_form_adjudicacao(request, pregao, fornecedores, linhas_itens)

        fornecedor = None
        if fornecedor_id.isascii() and fornecedor_id.isdigit() and len(fornecedor_id) <= 18:
            fornecedor = fornecedores.filter(pk=int(fornecedor_id)).first()
        if fornecedor is None:
            messages.error(request, "O fornecedor selecionado não está disponível para esta Chamada Pública.")
            return renderizar_form_adjudicacao(request, pregao, fornecedores, linhas_itens)

        itens_digitados = []
        erros = []
        valor_total_adjudicacao = Decimal("0.00")
        if len(cronograma_entrega) > 255:
            erros.append("O cronograma geral de entrega deve ter até 255 caracteres.")

        for linha in linhas_itens:
            item_pregao = linha["item_pregao"]
            quantidade_texto = request.POST.get(f"quantidade_{item_pregao.id}", "").strip()
            marca_item = (request.POST.get(f"marca_{item_pregao.id}") or "").strip()

            if not quantidade_texto:
                continue

            try:
                quantidade = decimal_br_para_decimal(quantidade_texto)
            except InvalidOperation:
                erros.append(f"A quantidade do item '{item_pregao.item.nome_item}' é inválida.")
                continue

            if not quantidade.is_finite() or quantidade < 0:
                erros.append(f"A quantidade do item '{item_pregao.item.nome_item}' é inválida.")
                continue
            if quantidade == 0:
                continue
            if len(marca_item) > 150:
                erros.append(f"A marca do item '{item_pregao.item.nome_item}' deve ter até 150 caracteres.")
                continue

            saldo_restante = linha["saldo_restante"]

            if quantidade > saldo_restante:
                erros.append(
                    f"A quantidade adjudicada do item '{item_pregao.item.nome_item}' ultrapassa o saldo restante. "
                    f"Saldo disponível: {saldo_restante}."
                )
                continue

            if not item_pregao.media_preco:
                erros.append(
                    f"O item '{item_pregao.item.nome_item}' não possui Média de Preço cadastrada."
                )
                continue

            valor_unitario = item_pregao.media_preco.quantize(Decimal("0.01"))
            valor_total = (quantidade * valor_unitario).quantize(Decimal("0.01"))
            valor_total_adjudicacao += valor_total

            itens_digitados.append(
                {
                    "pregao_item": item_pregao,
                    "item": item_pregao.item,
                    "quantidade": quantidade,
                    "marca": marca_item,
                    "valor_unitario": valor_unitario,
                    "valor_total": valor_total,
                }
            )


        if not itens_digitados:
            erros.append("Informe a quantidade adjudicada em pelo menos um item.")

        limite_fornecedor = fornecedor.limite_anual_chamada_publica or Decimal("0.00")
        valor_ja_adjudicado_fornecedor = total_adjudicado_fornecedor_ano(
            fornecedor=fornecedor,
            ano=pregao.ano,
        )

        saldo_disponivel = limite_fornecedor - valor_ja_adjudicado_fornecedor
        if valor_total_adjudicacao > saldo_disponivel:
            erros.append(
                "O valor total adjudicado ultrapassa o limite anual do fornecedor. "
                f"Limite: {formatar_moeda_br(limite_fornecedor)}. "
                f"Saldo disponível: {formatar_moeda_br(saldo_disponivel)}. "
                f"Valor informado: {formatar_moeda_br(valor_total_adjudicacao)}. "
                f"Excedente: {formatar_moeda_br(valor_total_adjudicacao - saldo_disponivel)}."
            )

        if erros:
            for erro in erros:
                messages.error(request, erro)

            return renderizar_form_adjudicacao(request, pregao, fornecedores, linhas_itens)

        try:
            salvar_adjudicacao_unificada(
                request=request,
                pregao=pregao,
                fornecedor=fornecedor,
                cronograma_entrega=cronograma_entrega,
                observacoes=observacoes,
                itens_digitados=itens_digitados,
            )
        except (ValidationError, IntegrityError) as erro:
            logger.exception(
                "Erro ao salvar adjudicação da Chamada Pública %s.",
                pregao.id,
            )
            messages.error(
                request,
                "Não foi possível salvar a adjudicação. "
                + _mensagem_erro_adjudicacao(erro),
            )
            return renderizar_form_adjudicacao(request, pregao, fornecedores, linhas_itens)

        messages.success(request, "Adjudicação registrada com sucesso.")
        return redirect(
            f"{reverse('documentos:resultado_chamada_publica')}"
            f"?pregao={pregao.id}&aba=resultado"
        )

    return renderizar_form_adjudicacao(request, pregao, fornecedores, linhas_itens)


@login_required
def editar_projeto_venda(request, projeto_id):
    if usuario_eh_consulta_escola(request):
        messages.error(request, "Seu perfil permite apenas consultar informações. Esta ação não está disponível para usuários Consulta/Escola.")
        return redirect("documentos:resultado_chamada_publica")

    projeto = get_object_or_404(
        ProjetoVenda.objects.select_related("pregao", "fornecedor"),
        id=projeto_id,
    )

    pregao = projeto.pregao
    aplicar_status_calculado_chamada_publica(pregao)

    # A situação "Finalizado" da Chamada Pública é apenas informativa.
    # A edição da adjudicação permanece permitida independentemente da situação.
    fornecedores, linhas_itens = montar_contexto_registro_projeto_venda(pregao, projeto=projeto)

    if projeto.status == ProjetoVenda.STATUS_CANCELADO:
        messages.error(request, "Registro cancelado não pode ser editado.")
        return redirect(
            f"{reverse('documentos:resultado_chamada_publica')}"
            f"?pregao={pregao.id}&aba=resultado"
        )

    if request.method == "POST":
        fornecedor_id = request.POST.get("fornecedor")
        cronograma_entrega = (request.POST.get("cronograma_entrega") or "").strip()
        observacoes = (request.POST.get("observacoes") or "").strip()

        if not fornecedor_id:
            messages.error(request, "Selecione o fornecedor.")
            return renderizar_form_adjudicacao(request, pregao, fornecedores, linhas_itens, projeto=projeto)

        fornecedor = None
        if fornecedor_id.isascii() and fornecedor_id.isdigit() and len(fornecedor_id) <= 18:
            fornecedor = fornecedores.filter(pk=int(fornecedor_id)).first()
        if fornecedor is None:
            messages.error(request, "O fornecedor selecionado não está disponível para esta Chamada Pública.")
            return renderizar_form_adjudicacao(request, pregao, fornecedores, linhas_itens, projeto=projeto)

        itens_digitados = []
        erros = []
        valor_total_adjudicacao = Decimal("0.00")
        if len(cronograma_entrega) > 255:
            erros.append("O cronograma geral de entrega deve ter até 255 caracteres.")

        for linha in linhas_itens:
            item_pregao = linha["item_pregao"]
            quantidade_texto = request.POST.get(f"quantidade_{item_pregao.id}", "").strip()
            marca_item = (request.POST.get(f"marca_{item_pregao.id}") or "").strip()

            if not quantidade_texto:
                continue

            try:
                quantidade = decimal_br_para_decimal(quantidade_texto)
            except InvalidOperation:
                erros.append(f"A quantidade do item '{item_pregao.item.nome_item}' é inválida.")
                continue

            if not quantidade.is_finite() or quantidade < 0:
                erros.append(f"A quantidade do item '{item_pregao.item.nome_item}' é inválida.")
                continue
            if quantidade == 0:
                continue
            if len(marca_item) > 150:
                erros.append(f"A marca do item '{item_pregao.item.nome_item}' deve ter até 150 caracteres.")
                continue

            saldo_restante = linha["saldo_restante"]

            if quantidade > saldo_restante:
                erros.append(
                    f"A quantidade adjudicada do item '{item_pregao.item.nome_item}' ultrapassa o saldo restante. "
                    f"Saldo disponível: {saldo_restante}."
                )
                continue

            if not item_pregao.media_preco:
                erros.append(
                    f"O item '{item_pregao.item.nome_item}' não possui Média de Preço cadastrada."
                )
                continue

            valor_unitario = item_pregao.media_preco.quantize(Decimal("0.01"))
            valor_total = (quantidade * valor_unitario).quantize(Decimal("0.01"))
            valor_total_adjudicacao += valor_total

            itens_digitados.append(
                {
                    "pregao_item": item_pregao,
                    "item": item_pregao.item,
                    "quantidade": quantidade,
                    "marca": marca_item,
                    "valor_unitario": valor_unitario,
                    "valor_total": valor_total,
                }
            )


        if not itens_digitados:
            erros.append("Informe a quantidade adjudicada em pelo menos um item.")

        limite_fornecedor = fornecedor.limite_anual_chamada_publica or Decimal("0.00")
        valor_ja_adjudicado_fornecedor = total_adjudicado_fornecedor_ano(
            fornecedor=fornecedor,
            ano=pregao.ano,
            projeto_excluir=projeto,
        )

        saldo_disponivel = limite_fornecedor - valor_ja_adjudicado_fornecedor
        if valor_total_adjudicacao > saldo_disponivel:
            erros.append(
                "O valor total adjudicado ultrapassa o limite anual do fornecedor. "
                f"Limite: {formatar_moeda_br(limite_fornecedor)}. "
                f"Saldo disponível: {formatar_moeda_br(saldo_disponivel)}. "
                f"Valor informado: {formatar_moeda_br(valor_total_adjudicacao)}. "
                f"Excedente: {formatar_moeda_br(valor_total_adjudicacao - saldo_disponivel)}."
            )

        if erros:
            for erro in erros:
                messages.error(request, erro)

            return renderizar_form_adjudicacao(request, pregao, fornecedores, linhas_itens, projeto=projeto)

        try:
            salvar_adjudicacao_unificada(
                request=request,
                pregao=pregao,
                fornecedor=fornecedor,
                cronograma_entrega=cronograma_entrega,
                observacoes=observacoes,
                itens_digitados=itens_digitados,
                projeto=projeto,
            )
        except (ValidationError, IntegrityError) as erro:
            logger.exception(
                "Erro ao atualizar adjudicação da Chamada Pública %s.",
                pregao.id,
            )
            messages.error(
                request,
                "Não foi possível atualizar a adjudicação. "
                + _mensagem_erro_adjudicacao(erro),
            )
            return renderizar_form_adjudicacao(request, pregao, fornecedores, linhas_itens, projeto=projeto)

        messages.success(request, "Adjudicação atualizada com sucesso.")
        return redirect(
            f"{reverse('documentos:resultado_chamada_publica')}"
            f"?pregao={pregao.id}&aba=resultado"
        )

    return renderizar_form_adjudicacao(request, pregao, fornecedores, linhas_itens, projeto=projeto)


@login_required
def cancelar_projeto_venda(request, projeto_id):
    if usuario_eh_consulta_escola(request):
        messages.error(
            request,
            "Seu perfil permite apenas consultar informações. "
            "Esta ação não está disponível para usuários Consulta/Escola.",
        )
        return redirect("documentos:resultado_chamada_publica")

    projeto = get_object_or_404(
        ProjetoVenda.objects.select_related("pregao"),
        id=projeto_id,
    )

    if request.method != "POST":
        return redirect(
            f"{reverse('documentos:resultado_chamada_publica')}"
            f"?pregao={projeto.pregao_id}&aba=resultado"
        )

    projeto.status = ProjetoVenda.STATUS_CANCELADO
    projeto.save(update_fields=["status", "atualizado_em"])

    ResultadoChamadaPublicaItem.objects.filter(projeto=projeto).update(
        status=ResultadoChamadaPublicaItem.STATUS_CANCELADO
    )

    messages.success(request, "Adjudicação cancelada com sucesso.")

    return redirect(
        f"{reverse('documentos:resultado_chamada_publica')}"
        f"?pregao={projeto.pregao_id}&aba=resultado"
    )


@login_required
def visualizar_projeto_venda(request, projeto_id):
    """
    Visualização somente leitura de uma adjudicação da Chamada Pública.
    """
    projeto = get_object_or_404(
        ProjetoVenda.objects.select_related("pregao", "fornecedor"),
        id=projeto_id,
    )

    pregao = projeto.pregao

    if usuario_eh_consulta_escola(request):
        if (projeto.status != ProjetoVenda.STATUS_REGISTRADO or not chamadas_permitidas_resultado(
            request, Pregao.objects.filter(pk=pregao.pk, tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA)
        ).exists()):
            raise Http404("Adjudicação não encontrada.")
    elif not usuario_pode_acessar_pregao_documentos(request, pregao):
        return redirect("documentos:resultado_chamada_publica")

    itens_projeto = list(
        ProjetoVendaItem.objects.filter(projeto=projeto)
        .select_related("pregao_item", "pregao_item__item", "item")
        .order_by("pregao_item__ordem", "item__nome_item")
    )

    resultados_por_item_projeto = {
        resultado.projeto_item_id: resultado
        for resultado in ResultadoChamadaPublicaItem.objects.filter(
            projeto=projeto,
        ).select_related("projeto_item", "pregao_item", "item")
    }

    linhas_itens = []

    for item_projeto in itens_projeto:
        resultado = resultados_por_item_projeto.get(item_projeto.id)
        if usuario_eh_consulta_escola(request) and (not resultado or resultado.status != ResultadoChamadaPublicaItem.STATUS_REGISTRADO):
            continue

        total_adjudicado_item = (
            ResultadoChamadaPublicaItem.objects.filter(
                pregao=pregao,
                pregao_item=item_projeto.pregao_item,
                status=ResultadoChamadaPublicaItem.STATUS_REGISTRADO,
            )
            .aggregate(total=Sum("quantidade_adjudicada"))
            .get("total")
            or Decimal("0.000")
        )

        saldo_restante = (
            item_projeto.pregao_item.quantidade_total
            - total_adjudicado_item
        )

        if saldo_restante < 0:
            saldo_restante = Decimal("0.000")

        linhas_itens.append(
            {
                "ordem": item_projeto.pregao_item.ordem,
                "produto": item_projeto.item,
                "unidade": item_projeto.item.get_unidade_medida_display(),
                "marca": item_projeto.marca,
                "preco_aquisicao": item_projeto.valor_unitario,
                "quantidade_total_certame": item_projeto.pregao_item.quantidade_total,
                "quantidade_adjudicada": (
                    resultado.quantidade_adjudicada
                    if resultado
                    else item_projeto.quantidade_ofertada
                ),
                "saldo_restante": saldo_restante,
            }
        )

    valor_total_fornecedor_certame = (
        ResultadoChamadaPublicaItem.objects.filter(
            pregao=pregao,
            fornecedor=projeto.fornecedor,
            status=ResultadoChamadaPublicaItem.STATUS_REGISTRADO,
        )
        .aggregate(total=Sum("valor_total"))
        .get("total")
        or Decimal("0.00")
    )

    return render(
        request,
        "documentos/visualizar_adjudicacao_chamada_publica.html",
        {
            "projeto": projeto,
            "pregao": pregao,
            "fornecedor": projeto.fornecedor,
            "linhas_itens": linhas_itens,
            "valor_total_fornecedor_certame": valor_total_fornecedor_certame,
        },
    )



@login_required
def adjudicacao_chamada_publica(request):
    """
    Mantido apenas por compatibilidade com o menu/rotas anteriores.
    Redireciona para a tela unificada de adjudicação.
    """
    pregao_id = request.GET.get("pregao") or request.POST.get("pregao")

    if pregao_id:
        return redirect(f"{reverse('documentos:projetos_venda')}?pregao={pregao_id}")

    return redirect("documentos:projetos_venda")




def obter_saldo_distrato_item_para_reserva(distrato_item):
    total_adjudicado = (
        AdjudicacaoReservaChamadaPublica.objects.filter(
            distrato_item=distrato_item,
            status=AdjudicacaoReservaChamadaPublica.STATUS_REGISTRADO,
        )
        .aggregate(total=Sum("quantidade_adjudicada"))
        .get("total")
        or Decimal("0.000")
    )

    saldo = distrato_item.quantidade_distratada - total_adjudicado

    if saldo < 0:
        return Decimal("0.000")

    return saldo


def obter_distratos_abertos_cadastro_reserva(pregao_item):
    """
    Retorna os itens de distrato de contratos PRINCIPAIS deste item que ainda
    possuem quantidade não coberta por adjudicação do Cadastro Reserva.

    Distratos de contratos que já nasceram do Cadastro Reserva não retornam
    automaticamente para a mesma fila.
    """
    distratos = (
        DistratoContratoItem.objects.filter(
            contrato_item__contrato__pregao=pregao_item.pregao,
            contrato_item__item=pregao_item.item,
            contrato_item__adjudicacao_reserva__isnull=True,
        )
        .select_related(
            "distrato",
            "contrato_item",
            "contrato_item__contrato",
            "contrato_item__contrato__escola",
            "contrato_item__contrato__fornecedor",
            "contrato_item__item",
        )
        .order_by("distrato__data_distrato", "id")
    )

    abertos = []

    for distrato_item in distratos:
        saldo = obter_saldo_distrato_item_para_reserva(distrato_item)

        if saldo > 0:
            abertos.append(
                {
                    "distrato_item": distrato_item,
                    "saldo": saldo,
                }
            )

    return abertos


def cadastro_reserva_tem_contrato_pendente(cadastro):
    """
    Indica se existe adjudicação registrada deste cadastro que ainda possui
    quantidade aguardando geração de contrato.
    """
    adjudicacoes = (
        AdjudicacaoReservaChamadaPublica.objects.filter(
            cadastro_reserva=cadastro,
            status=AdjudicacaoReservaChamadaPublica.STATUS_REGISTRADO,
        )
        .select_related("cadastro_reserva")
        .order_by("criado_em")
    )

    return any(
        obter_saldo_adjudicacao_reserva_para_contrato(adjudicacao) > 0
        for adjudicacao in adjudicacoes
    )


def cadastro_reserva_possui_contrato(cadastro):
    return ContratoItemGerado.objects.filter(
        adjudicacao_reserva__cadastro_reserva=cadastro,
        contrato__status__in=[
            ContratoGerado.STATUS_GERADO,
            ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
            ContratoGerado.STATUS_DISTRATADO,
        ],
    ).exists()


def obter_proximo_cadastro_reserva_fila(pregao_item):
    """
    Retorna o primeiro classificado ainda disponível para o item.

    - Desistente/cancelado sai da fila.
    - Cadastro com quantidade reserva já totalmente utilizada sai da fila.
    - Cadastro contratado com saldo reserva remanescente continua respeitando
      sua posição original para um eventual novo distrato futuro.
    """
    cadastros = (
        CadastroReservaChamadaPublica.objects.filter(
            pregao_item=pregao_item,
            status__in=[
                CadastroReservaChamadaPublica.STATUS_AGUARDANDO,
                CadastroReservaChamadaPublica.STATUS_AGUARDANDO_CONTRATO,
                CadastroReservaChamadaPublica.STATUS_CONTRATADO,
                CadastroReservaChamadaPublica.STATUS_ATIVO,
            ],
        )
        .select_related("fornecedor", "pregao_item", "item")
        .order_by("ordem_classificacao", "id")
    )

    for cadastro in cadastros:
        if cadastro.saldo_reserva > 0:
            return cadastro

    return None


def sincronizar_status_cadastro_reserva_pos_contrato(cadastro):
    """
    Depois da geração de contrato:
    - se ainda existe quantidade adjudicada sem contrato, mantém
      Aguardando Contrato;
    - caso contrário, marca Contratado.
    """
    if cadastro.status in [
        CadastroReservaChamadaPublica.STATUS_DESISTENTE,
        CadastroReservaChamadaPublica.STATUS_CANCELADO,
    ]:
        return

    if cadastro_reserva_tem_contrato_pendente(cadastro):
        novo_status = CadastroReservaChamadaPublica.STATUS_AGUARDANDO_CONTRATO
    else:
        possui_adjudicacao = AdjudicacaoReservaChamadaPublica.objects.filter(
            cadastro_reserva=cadastro,
            status=AdjudicacaoReservaChamadaPublica.STATUS_REGISTRADO,
        ).exists()

        if not possui_adjudicacao:
            return

        novo_status = CadastroReservaChamadaPublica.STATUS_CONTRATADO

    if cadastro.status != novo_status:
        cadastro.status = novo_status
        cadastro.save(update_fields=["status", "atualizado_em"])


@login_required
def adjudicar_cadastro_reserva_chamada_publica(
    request,
    distrato_item_id,
    cadastro_id=None,
):
    """
    Adjudica quantidade liberada por distrato ao PRÓXIMO fornecedor elegível
    do Cadastro Reserva, respeitando rigorosamente a classificação.
    """
    if usuario_eh_consulta_escola(request):
        messages.error(
            request,
            "Seu perfil permite apenas consultar informações.",
        )
        return redirect("documentos:resultado_chamada_publica")

    distrato_item = get_object_or_404(
        DistratoContratoItem.objects.select_related(
            "distrato",
            "contrato_item",
            "contrato_item__contrato",
            "contrato_item__contrato__pregao",
            "contrato_item__contrato__escola",
            "contrato_item__contrato__fornecedor",
            "contrato_item__item",
            "contrato_item__adjudicacao_reserva",
        ),
        id=distrato_item_id,
    )

    contrato_item = distrato_item.contrato_item
    contrato = contrato_item.contrato
    pregao = contrato.pregao

    destino_resultado = (
        f"{reverse('documentos:resultado_chamada_publica')}"
        f"?pregao={pregao.id}&aba=cadastro_reserva"
    )

    if pregao.tipo_certame != Pregao.TIPO_CHAMADA_PUBLICA:
        messages.error(
            request,
            "Esta ação está disponível somente para Chamada Pública.",
        )
        return redirect("documentos:contratos_gerados")

    if contrato_item.adjudicacao_reserva_id:
        messages.error(
            request,
            "Este contrato já foi originado do Cadastro Reserva. "
            "O distrato desse contrato não retorna automaticamente "
            "para a mesma fila de reserva.",
        )
        return redirect(destino_resultado)

    pregao_item = get_object_or_404(
        PregaoItem,
        pregao=pregao,
        item=contrato_item.item,
    )

    distratos_abertos = obter_distratos_abertos_cadastro_reserva(
        pregao_item
    )
    distrato_aberto = next(
        (
            registro
            for registro in distratos_abertos
            if registro["distrato_item"].id == distrato_item.id
        ),
        None,
    )

    if not distrato_aberto:
        messages.error(
            request,
            "Este distrato não possui mais quantidade disponível para "
            "adjudicação ao Cadastro Reserva.",
        )
        return redirect(destino_resultado)

    cadastro_elegivel = obter_proximo_cadastro_reserva_fila(
        pregao_item
    )

    if not cadastro_elegivel:
        messages.error(
            request,
            f"O item '{contrato_item.item.nome_item}' não possui "
            "fornecedor reserva elegível com saldo disponível.",
        )
        return redirect(destino_resultado)

    if cadastro_id is not None and cadastro_elegivel.id != cadastro_id:
        messages.error(
            request,
            "O fornecedor selecionado não é o próximo classificado "
            "elegível para este item.",
        )
        return redirect(destino_resultado)

    cadastro = cadastro_elegivel

    if cadastro_reserva_tem_contrato_pendente(cadastro):
        messages.error(
            request,
            f"O fornecedor {cadastro.fornecedor.razao_social} já possui "
            "adjudicação do Cadastro Reserva aguardando contrato. "
            "Conclua a contratação antes de uma nova convocação.",
        )
        return redirect(destino_resultado)

    saldo_distrato = distrato_aberto["saldo"]
    saldo_reserva = cadastro.saldo_reserva
    quantidade_maxima = min(saldo_distrato, saldo_reserva)

    if quantidade_maxima <= 0:
        messages.error(
            request,
            "Não existe saldo disponível para nova adjudicação deste item.",
        )
        return redirect(destino_resultado)

    quantidade_valor = formatar_decimal_br(quantidade_maxima)
    marca_valor = cadastro.marca or ""

    if request.method == "POST":
        quantidade_texto = (
            request.POST.get("quantidade_adjudicar") or ""
        ).strip()
        quantidade_valor = quantidade_texto
        marca_valor = cadastro.marca or ""

        erros = []

        try:
            quantidade = converter_decimal_brasileiro(quantidade_texto)
        except InvalidOperation:
            quantidade = None
            erros.append("A quantidade informada é inválida.")

        if quantidade is not None:
            if quantidade <= 0:
                erros.append(
                    "A quantidade a adjudicar deve ser maior que zero."
                )
            if quantidade > saldo_distrato:
                erros.append(
                    "A quantidade informada ultrapassa o saldo liberado "
                    f"pelo distrato ({formatar_decimal_br(saldo_distrato)})."
                )
            if quantidade > saldo_reserva:
                erros.append(
                    "A quantidade informada ultrapassa o saldo do Cadastro "
                    f"Reserva ({formatar_decimal_br(saldo_reserva)})."
                )

        if not pregao_item.media_preco:
            erros.append(
                "O item não possui Média de Preço cadastrada."
            )

        valor_unitario = (
            pregao_item.media_preco.quantize(Decimal("0.01"))
            if pregao_item.media_preco
            else Decimal("0.00")
        )

        if quantidade is not None and quantidade > 0 and not erros:
            valor_nova_adjudicacao = (
                quantidade * valor_unitario
            ).quantize(Decimal("0.01"))

            limite_fornecedor = (
                cadastro.fornecedor.limite_anual_chamada_publica
                or Decimal("0.00")
            )
            valor_ja_adjudicado = total_adjudicado_fornecedor_ano(
                fornecedor=cadastro.fornecedor,
                ano=pregao.ano,
            )

            if (
                limite_fornecedor
                and valor_ja_adjudicado + valor_nova_adjudicacao
                > limite_fornecedor
            ):
                erros.append(
                    "A nova adjudicação ultrapassa o limite anual do "
                    f"fornecedor reserva. Limite: "
                    f"{cadastro.fornecedor.get_limite_anual_chamada_publica_display()}."
                )

        if erros:
            for erro in erros:
                messages.error(request, erro)
        else:
            try:
                with transaction.atomic():
                    cadastro_bloqueado = (
                        CadastroReservaChamadaPublica.objects.select_for_update()
                        .select_related("fornecedor", "pregao_item", "item")
                        .get(pk=cadastro.pk)
                    )

                    distrato_bloqueado = (
                        DistratoContratoItem.objects.select_for_update()
                        .select_related(
                            "contrato_item",
                            "contrato_item__contrato",
                        )
                        .get(pk=distrato_item.pk)
                    )

                    # Revalida a classificação dentro da transação.
                    cadastro_elegivel_atual = (
                        obter_proximo_cadastro_reserva_fila(pregao_item)
                    )

                    if (
                        not cadastro_elegivel_atual
                        or cadastro_elegivel_atual.id
                        != cadastro_bloqueado.id
                    ):
                        raise ValidationError(
                            "A ordem de elegibilidade do Cadastro Reserva "
                            "foi alterada. Atualize a página e tente novamente."
                        )

                    if cadastro_reserva_tem_contrato_pendente(
                        cadastro_bloqueado
                    ):
                        raise ValidationError(
                            "Este fornecedor já possui adjudicação aguardando "
                            "contrato."
                        )

                    saldo_distrato_atual = (
                        obter_saldo_distrato_item_para_reserva(
                            distrato_bloqueado
                        )
                    )
                    saldo_reserva_atual = cadastro_bloqueado.saldo_reserva

                    if quantidade > saldo_distrato_atual:
                        raise ValidationError(
                            "O saldo liberado pelo distrato foi alterado. "
                            "Atualize a página e tente novamente."
                        )

                    if quantidade > saldo_reserva_atual:
                        raise ValidationError(
                            "O saldo do Cadastro Reserva foi alterado. "
                            "Atualize a página e tente novamente."
                        )

                    valor_total = (
                        quantidade * valor_unitario
                    ).quantize(Decimal("0.01"))

                    adjudicacao = AdjudicacaoReservaChamadaPublica(
                        cadastro_reserva=cadastro_bloqueado,
                        distrato_item=distrato_bloqueado,
                        pregao=pregao,
                        pregao_item=pregao_item,
                        item=contrato_item.item,
                        escola=contrato.escola,
                        fornecedor_original=contrato.fornecedor,
                        fornecedor_reserva=cadastro_bloqueado.fornecedor,
                        quantidade_adjudicada=quantidade,
                        marca=cadastro_bloqueado.marca or "",
                        valor_unitario=valor_unitario,
                        valor_total=valor_total,
                        status=(
                            AdjudicacaoReservaChamadaPublica
                            .STATUS_REGISTRADO
                        ),
                        registrado_por=(
                            request.user
                            if request.user.is_authenticated
                            else None
                        ),
                    )
                    adjudicacao.full_clean()
                    adjudicacao.save()

                    cadastro_bloqueado.quantidade_utilizada = (
                        cadastro_bloqueado.quantidade_utilizada
                        + quantidade
                    )
                    cadastro_bloqueado.status = (
                        CadastroReservaChamadaPublica
                        .STATUS_AGUARDANDO_CONTRATO
                    )
                    cadastro_bloqueado.save(
                        update_fields=[
                            "quantidade_utilizada",
                            "status",
                            "atualizado_em",
                        ]
                    )
            except (ValidationError, IntegrityError) as erro:
                logger.exception(
                    "Erro ao adjudicar cadastro reserva. Distrato item %s.",
                    distrato_item.id,
                )
                messages.error(
                    request,
                    "Não foi possível registrar a adjudicação ao Cadastro "
                    "Reserva. " + _mensagem_erro_adjudicacao(erro),
                )
            else:
                messages.success(
                    request,
                    f"{formatar_decimal_br(quantidade)} de "
                    f"'{contrato_item.item.nome_item}' foi adjudicado ao "
                    f"{cadastro.ordem_classificacao}º fornecedor reserva "
                    f"{cadastro.fornecedor.razao_social}. "
                    "O status agora é Aguardando Contrato.",
                )
                return redirect(destino_resultado)

    return render(
        request,
        "documentos/adjudicar_cadastro_reserva.html",
        {
            "pregao": pregao,
            "pregao_item": pregao_item,
            "cadastro": cadastro,
            "distrato_item": distrato_item,
            "contrato": contrato,
            "contrato_item": contrato_item,
            "saldo_distrato": saldo_distrato,
            "saldo_reserva": saldo_reserva,
            "quantidade_maxima": quantidade_maxima,
            "quantidade_valor": quantidade_valor,
            "marca_valor": marca_valor,
        },
    )



@login_required
def desistir_cadastro_reserva_chamada_publica(request, cadastro_id):
    """
    Marca o próximo fornecedor elegível como Desistente e libera
    automaticamente o próximo classificado.
    """
    cadastro = get_object_or_404(
        CadastroReservaChamadaPublica.objects.select_related(
            "pregao",
            "pregao_item",
            "item",
            "fornecedor",
        ),
        id=cadastro_id,
    )
    pregao = cadastro.pregao

    destino = (
        f"{reverse('documentos:resultado_chamada_publica')}"
        f"?pregao={pregao.id}&aba=cadastro_reserva"
    )

    if request.method != "POST":
        return redirect(destino)

    if usuario_eh_consulta_escola(request):
        messages.error(
            request,
            "Seu perfil permite apenas consultar informações.",
        )
        return redirect(destino)

    if pregao.tipo_certame != Pregao.TIPO_CHAMADA_PUBLICA:
        messages.error(
            request,
            "Esta ação está disponível somente para Chamada Pública.",
        )
        return redirect(destino)

    distratos_abertos = obter_distratos_abertos_cadastro_reserva(
        cadastro.pregao_item
    )

    if not distratos_abertos:
        messages.error(
            request,
            "Não existe distrato com saldo disponível para este item.",
        )
        return redirect(destino)

    cadastro_elegivel = obter_proximo_cadastro_reserva_fila(
        cadastro.pregao_item
    )

    if not cadastro_elegivel or cadastro_elegivel.id != cadastro.id:
        messages.error(
            request,
            "Somente o próximo fornecedor elegível na ordem de classificação "
            "pode ser marcado como desistente.",
        )
        return redirect(destino)

    if cadastro_reserva_tem_contrato_pendente(cadastro):
        messages.error(
            request,
            "Este fornecedor já possui adjudicação aguardando contrato e "
            "não pode ser marcado como desistente neste momento.",
        )
        return redirect(destino)

    try:
        with transaction.atomic():
            cadastro_bloqueado = (
                CadastroReservaChamadaPublica.objects.select_for_update()
                .select_related("pregao_item", "fornecedor")
                .get(pk=cadastro.pk)
            )

            cadastro_elegivel_atual = (
                obter_proximo_cadastro_reserva_fila(
                    cadastro_bloqueado.pregao_item
                )
            )

            if (
                not cadastro_elegivel_atual
                or cadastro_elegivel_atual.id
                != cadastro_bloqueado.id
            ):
                raise ValidationError(
                    "A ordem de elegibilidade foi alterada. "
                    "Atualize a página e tente novamente."
                )

            if cadastro_reserva_tem_contrato_pendente(
                cadastro_bloqueado
            ):
                raise ValidationError(
                    "O fornecedor já possui adjudicação aguardando contrato."
                )

            cadastro_bloqueado.status = (
                CadastroReservaChamadaPublica.STATUS_DESISTENTE
            )
            cadastro_bloqueado.save(
                update_fields=["status", "atualizado_em"]
            )

    except (ValidationError, IntegrityError) as erro:
        logger.exception(
            "Erro ao registrar desistência do cadastro reserva %s.",
            cadastro.id,
        )
        messages.error(
            request,
            "Não foi possível registrar a desistência. "
            + _mensagem_erro_adjudicacao(erro),
        )
    else:
        messages.success(
            request,
            f"{cadastro.ordem_classificacao}º classificado "
            f"{cadastro.fornecedor.razao_social} marcado como Desistente. "
            "O próximo fornecedor elegível foi liberado automaticamente.",
        )

    return redirect(destino)



@login_required
def editar_cadastro_reserva_chamada_publica(request, pregao_item_id):
    """
    Cadastra ou edita o fornecedor/quantidade do cadastro reserva de um item.

    Regras:
    - disponível somente para Chamada Pública;
    - o fornecedor precisa participar do certame;
    - não pode ser fornecedor principal já adjudicado para o mesmo item;
    - quantidade > 0 e <= quantitativo total do item;
    - quantidade não pode ser reduzida abaixo da quantidade já utilizada;
    - se já houve utilização da reserva, o fornecedor não pode ser trocado.
    """
    if usuario_eh_consulta_escola(request):
        messages.error(
            request,
            "Seu perfil permite apenas consultar informações. "
            "Esta ação não está disponível para usuários Consulta/Escola.",
        )
        return redirect("documentos:resultado_chamada_publica")

    item_pregao = get_object_or_404(
        PregaoItem.objects.select_related("pregao", "item"),
        id=pregao_item_id,
        pregao__tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA,
    )
    pregao = item_pregao.pregao
    aplicar_status_calculado_chamada_publica(pregao)

    # O item precisa continuar pertencendo ao quantitativo atual do certame.
    possui_quantitativo = QuantitativoPregao.objects.filter(
        pregao=pregao,
        item_id=item_pregao.item_id,
    ).exists()

    if not possui_quantitativo:
        messages.error(
            request,
            "Este item não possui mais Quantitativo do Certame e não pode "
            "receber novo cadastro reserva.",
        )
        return redirect(
            f"{reverse('documentos:resultado_chamada_publica')}?pregao={pregao.id}"
        )

    cadastro = CadastroReservaChamadaPublica.objects.filter(
        pregao_item=item_pregao,
    ).select_related("fornecedor").first()

    fornecedores_principais_ids = set(
        ResultadoChamadaPublicaItem.objects.filter(
            pregao=pregao,
            pregao_item=item_pregao,
            status=ResultadoChamadaPublicaItem.STATUS_REGISTRADO,
        ).values_list("fornecedor_id", flat=True)
    )

    fornecedores = (
        fornecedores_validos_chamada_publica(pregao)
        .exclude(id__in=fornecedores_principais_ids)
        .order_by("razao_social")
    )

    if request.method == "POST":
        fornecedor_id = (request.POST.get("fornecedor_reserva") or "").strip()
        quantidade_texto = (request.POST.get("quantidade_reserva") or "").strip()
        marca_texto = (request.POST.get("marca_reserva") or "").strip()

        erros = []

        if not fornecedor_id:
            erros.append("Selecione o fornecedor do cadastro reserva.")

        if not quantidade_texto:
            erros.append("Informe a quantidade do cadastro reserva.")

        fornecedor = None
        if fornecedor_id:
            try:
                fornecedor_id_int = int(fornecedor_id)
            except (TypeError, ValueError):
                fornecedor_id_int = None
                erros.append("O fornecedor selecionado é inválido.")

            if fornecedor_id_int:
                fornecedor = fornecedores_validos_chamada_publica(
                    pregao
                ).filter(id=fornecedor_id_int).first()

                if not fornecedor:
                    erros.append(
                        "O fornecedor selecionado não está vinculado à Chamada Pública."
                    )
                elif fornecedor.id in fornecedores_principais_ids:
                    erros.append(
                        "O fornecedor reserva não pode ser um fornecedor já "
                        "adjudicado como principal para este item."
                    )

        quantidade = None
        if quantidade_texto:
            try:
                quantidade = decimal_br_para_decimal(quantidade_texto)
            except InvalidOperation:
                erros.append("A quantidade informada para o cadastro reserva é inválida.")

        if quantidade is not None:
            if quantidade <= 0:
                erros.append("A quantidade do cadastro reserva deve ser maior que zero.")

            if quantidade > item_pregao.quantidade_total:
                erros.append(
                    "A quantidade do cadastro reserva não pode ultrapassar "
                    f"o quantitativo total do item ({item_pregao.quantidade_total})."
                )

            quantidade_utilizada = (
                cadastro.quantidade_utilizada
                if cadastro
                else Decimal("0.000")
            )

            if quantidade < quantidade_utilizada:
                erros.append(
                    "A quantidade do cadastro reserva não pode ser menor que "
                    f"a quantidade já utilizada ({quantidade_utilizada})."
                )

        if (
            cadastro
            and cadastro.quantidade_utilizada > 0
            and fornecedor
            and fornecedor.id != cadastro.fornecedor_id
        ):
            erros.append(
                "Não é possível trocar o fornecedor reserva porque já existe "
                "quantidade utilizada deste cadastro."
            )

        if erros:
            for erro in erros:
                messages.error(request, erro)

            fornecedor_selecionado = fornecedor_id
            quantidade_valor = quantidade_texto
            marca_valor = marca_texto
        else:
            usuario = request.user if request.user.is_authenticated else None

            defaults = {
                "pregao": pregao,
                "item": item_pregao.item,
                "fornecedor": fornecedor,
                "quantidade_reserva": quantidade,
                "marca": marca_texto,
                "status": CadastroReservaChamadaPublica.STATUS_ATIVO,
            }

            if usuario:
                defaults["registrado_por"] = usuario

            try:
                with transaction.atomic():
                    CadastroReservaChamadaPublica.objects.update_or_create(
                        pregao_item=item_pregao,
                        defaults=defaults,
                    )
            except (ValidationError, IntegrityError) as erro:
                logger.exception(
                    "Erro ao salvar cadastro reserva do item %s da Chamada Pública %s.",
                    item_pregao.id,
                    pregao.id,
                )
                messages.error(
                    request,
                    "Não foi possível salvar o cadastro reserva. "
                    + _mensagem_erro_adjudicacao(erro),
                )
                fornecedor_selecionado = fornecedor_id
                quantidade_valor = quantidade_texto
                marca_valor = marca_texto
            else:
                messages.success(
                    request,
                    f"Cadastro reserva do item '{item_pregao.item.nome_item}' "
                    "salvo com sucesso.",
                )
                return redirect(
                    f"{reverse('documentos:resultado_chamada_publica')}?pregao={pregao.id}"
                )
    else:
        fornecedor_selecionado = (
            str(cadastro.fornecedor_id)
            if cadastro and cadastro.status == CadastroReservaChamadaPublica.STATUS_ATIVO
            else ""
        )
        quantidade_valor = (
            str(cadastro.quantidade_reserva).replace(".", ",")
            if cadastro and cadastro.status == CadastroReservaChamadaPublica.STATUS_ATIVO
            else ""
        )
        marca_valor = (
            cadastro.marca
            if cadastro and cadastro.status == CadastroReservaChamadaPublica.STATUS_ATIVO
            else ""
        )

    return render(
        request,
        "documentos/cadastro_reserva_chamada_publica_form.html",
        {
            "pregao": pregao,
            "item_pregao": item_pregao,
            "cadastro": cadastro,
            "fornecedores": fornecedores,
            "fornecedor_selecionado": fornecedor_selecionado,
            "quantidade_valor": quantidade_valor,
            "marca_valor": marca_valor,
        },
    )


@login_required
def cancelar_cadastro_reserva_chamada_publica(request, pregao_item_id):
    """
    Cancela logicamente o cadastro reserva, preservando todo o histórico.

    A quantidade já utilizada, quando existir no futuro, permanece gravada.
    """
    if usuario_eh_consulta_escola(request):
        messages.error(
            request,
            "Seu perfil permite apenas consultar informações. "
            "Esta ação não está disponível para usuários Consulta/Escola.",
        )
        return redirect("documentos:resultado_chamada_publica")

    item_pregao = get_object_or_404(
        PregaoItem.objects.select_related("pregao", "item"),
        id=pregao_item_id,
        pregao__tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA,
    )
    pregao = item_pregao.pregao

    if request.method != "POST":
        return redirect(
            f"{reverse('documentos:resultado_chamada_publica')}?pregao={pregao.id}"
        )

    cadastro = CadastroReservaChamadaPublica.objects.filter(
        pregao_item=item_pregao,
        status=CadastroReservaChamadaPublica.STATUS_ATIVO,
    ).first()

    if not cadastro:
        messages.warning(
            request,
            f"O item '{item_pregao.item.nome_item}' não possui cadastro reserva ativo.",
        )
        return redirect(
            f"{reverse('documentos:resultado_chamada_publica')}?pregao={pregao.id}"
        )

    cadastro.status = CadastroReservaChamadaPublica.STATUS_CANCELADO
    cadastro.save(update_fields=["status", "atualizado_em"])

    messages.success(
        request,
        f"Cadastro reserva do item '{item_pregao.item.nome_item}' cancelado. "
        "O histórico foi preservado.",
    )

    return redirect(
        f"{reverse('documentos:resultado_chamada_publica')}?pregao={pregao.id}"
    )




def _status_cadastro_reserva_exibicao(cadastro):
    status = cadastro.status

    # Compatibilidade com registros antigos: o estado operacional real
    # prevalece sobre "ativo"/"aguardando" quando já houve adjudicação.
    if status not in [
        CadastroReservaChamadaPublica.STATUS_DESISTENTE,
        CadastroReservaChamadaPublica.STATUS_CANCELADO,
    ]:
        if cadastro_reserva_tem_contrato_pendente(cadastro):
            return "Aguardando Contrato", "warning"

        if cadastro_reserva_possui_contrato(cadastro):
            return "Contratado", "success"

    if status == CadastroReservaChamadaPublica.STATUS_AGUARDANDO_CONTRATO:
        return "Aguardando Contrato", "warning"

    if status in [
        CadastroReservaChamadaPublica.STATUS_AGUARDANDO,
        CadastroReservaChamadaPublica.STATUS_ATIVO,
    ]:
        return "Aguardando", "warning"

    if status == CadastroReservaChamadaPublica.STATUS_CONTRATADO:
        return "Contratado", "success"

    if status in [
        CadastroReservaChamadaPublica.STATUS_DESISTENTE,
        CadastroReservaChamadaPublica.STATUS_CANCELADO,
    ]:
        return "Desistente", "danger"

    return cadastro.get_status_display(), "secondary"


@login_required
def cadastrar_fornecedores_reserva_chamada_publica(request, pregao_id):
    """
    Página exclusiva para cadastro/edição em lote dos fornecedores
    do Cadastro Reserva da Chamada Pública.
    """
    if usuario_eh_consulta_escola(request):
        messages.error(
            request,
            "Seu perfil permite apenas consultar informações.",
        )
        return redirect(
            f"{reverse('documentos:resultado_chamada_publica')}"
            f"?pregao={pregao_id}&aba=cadastro_reserva"
        )

    pregao = get_object_or_404(
        Pregao,
        id=pregao_id,
        tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA,
    )

    aplicar_status_calculado_chamada_publica(pregao)

    itens_com_quantitativo = set(
        QuantitativoPregao.objects.filter(
            pregao=pregao,
        ).values_list("item_id", flat=True)
    )

    itens_pregao = list(
        PregaoItem.objects.filter(
            pregao=pregao,
            item_id__in=itens_com_quantitativo,
        )
        .select_related("item")
        .order_by("ordem", "item__nome_item")
    )

    fornecedores_reserva = list(
        fornecedores_validos_chamada_publica(pregao)
    )

    cadastros_por_item = defaultdict(list)

    cadastros_atuais = (
        CadastroReservaChamadaPublica.objects.filter(
            pregao=pregao,
        )
        .select_related(
            "fornecedor",
            "pregao_item",
            "pregao_item__item",
            "item",
        )
        .order_by(
            "pregao_item__ordem",
            "ordem_classificacao",
            "fornecedor__razao_social",
        )
    )

    for cadastro in cadastros_atuais:
        fornecedor = cadastro.fornecedor

        documento_fornecedor = (
            getattr(fornecedor, "cnpj", "")
            or getattr(
                fornecedor,
                "cpf_fornecedor_individual",
                "",
            )
            or getattr(fornecedor, "cpf", "")
            or ""
        )

        status_exibicao, status_classe = (
            _status_cadastro_reserva_exibicao(cadastro)
        )

        cadastros_por_item[cadastro.pregao_item_id].append(
            {
                "id": cadastro.id,
                "fornecedor": fornecedor,
                "documento": documento_fornecedor,
                "marca": cadastro.marca or "",
                "quantidade": cadastro.quantidade_reserva,
                "ordem_classificacao": cadastro.ordem_classificacao,
                "status": status_exibicao,
                "status_classe": status_classe,
                "status_codigo": cadastro.status,
                "quantidade_utilizada": cadastro.quantidade_utilizada,
            }
        )

    cadastro_reserva_itens = []

    for item_pregao in itens_pregao:
        reservas_item = cadastros_por_item.get(
            item_pregao.id,
            [],
        )

        proxima_ordem = (
            max(
                [
                    reserva["ordem_classificacao"]
                    for reserva in reservas_item
                ],
                default=0,
            )
            + 1
        )

        cadastro_reserva_itens.append(
            {
                "item_pregao": item_pregao,
                "reservas": reservas_item,
                "proxima_ordem": proxima_ordem,
            }
        )

    return render(
        request,
        "documentos/cadastrar_fornecedores_reserva_chamada_publica.html",
        {
            "pregao": pregao,
            "fornecedores_reserva": fornecedores_reserva,
            "cadastro_reserva_itens": cadastro_reserva_itens,
        },
    )



@login_required
def salvar_cadastros_reserva_lote(request, pregao_id):
    """
    Salva vários fornecedores reserva para vários itens em uma única operação.

    Cada item pode possuir diversos fornecedores reserva, desde que:
    - o fornecedor participe da Chamada Pública;
    - o mesmo fornecedor não se repita no mesmo item;
    - a ordem de classificação não se repita no mesmo item;
    - fornecedor e ordem não coincidam com uma adjudicação principal do item;
    - quantidade seja válida e não ultrapasse o quantitativo do certame.
    """
    if request.method != "POST":
        return redirect(
            f"{reverse('documentos:resultado_chamada_publica')}"
            f"?pregao={pregao_id}&aba=cadastro_reserva"
        )

    if usuario_eh_consulta_escola(request):
        messages.error(
            request,
            "Seu perfil permite apenas consultar informações.",
        )
        return redirect(
            f"{reverse('documentos:resultado_chamada_publica')}"
            f"?pregao={pregao_id}&aba=cadastro_reserva"
        )

    pregao = get_object_or_404(
        Pregao,
        id=pregao_id,
        tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA,
    )

    aplicar_status_calculado_chamada_publica(pregao)

    itens_com_quantitativo = set(
        QuantitativoPregao.objects.filter(
            pregao=pregao,
        ).values_list("item_id", flat=True)
    )

    itens_pregao = list(
        PregaoItem.objects.filter(
            pregao=pregao,
            item_id__in=itens_com_quantitativo,
        )
        .select_related("item")
        .order_by("ordem", "item__nome_item")
    )

    fornecedores_validos = list(
        fornecedores_validos_chamada_publica(pregao)
    )
    fornecedores_por_id = {
        fornecedor.id: fornecedor
        for fornecedor in fornecedores_validos
    }

    principais_por_item = defaultdict(set)

    for pregao_item_id, fornecedor_id in (
        ResultadoChamadaPublicaItem.objects.filter(
            pregao=pregao,
            status=ResultadoChamadaPublicaItem.STATUS_REGISTRADO,
        ).values_list("pregao_item_id", "fornecedor_id")
    ):
        principais_por_item[pregao_item_id].add(fornecedor_id)

    dados_por_item = {}
    erros = []

    for item_pregao in itens_pregao:
        cadastro_ids = request.POST.getlist(
            f"cadastro_id_{item_pregao.id}"
        )
        fornecedor_ids = request.POST.getlist(
            f"fornecedor_reserva_{item_pregao.id}"
        )
        marcas = request.POST.getlist(
            f"marca_reserva_{item_pregao.id}"
        )
        quantidades = request.POST.getlist(
            f"quantidade_reserva_{item_pregao.id}"
        )
        ordens = request.POST.getlist(
            f"ordem_classificacao_{item_pregao.id}"
        )

        total_linhas = max(
            len(cadastro_ids),
            len(fornecedor_ids),
            len(marcas),
            len(quantidades),
            len(ordens),
            0,
        )

        linhas_validas = []
        fornecedores_usados = set()
        ordens_usadas = set()

        for indice in range(total_linhas):
            cadastro_id_texto = (
                cadastro_ids[indice].strip()
                if indice < len(cadastro_ids)
                else ""
            )
            fornecedor_id_texto = (
                fornecedor_ids[indice].strip()
                if indice < len(fornecedor_ids)
                else ""
            )
            marca = (
                marcas[indice].strip()
                if indice < len(marcas)
                else ""
            )
            quantidade_texto = (
                quantidades[indice].strip()
                if indice < len(quantidades)
                else ""
            )
            ordem_texto = (
                ordens[indice].strip()
                if indice < len(ordens)
                else ""
            )

            # Linha nova totalmente vazia: ignora.
            if (
                not cadastro_id_texto
                and not fornecedor_id_texto
                and not marca
                and not quantidade_texto
                and not ordem_texto
            ):
                continue

            cadastro_existente = None

            if cadastro_id_texto:
                try:
                    cadastro_id = int(cadastro_id_texto)
                except (TypeError, ValueError):
                    erros.append(
                        f"Cadastro reserva inválido no item "
                        f"'{item_pregao.item.nome_item}'."
                    )
                    continue

                cadastro_existente = (
                    CadastroReservaChamadaPublica.objects.filter(
                        id=cadastro_id,
                        pregao=pregao,
                        pregao_item=item_pregao,
                    )
                    .select_related("fornecedor")
                    .first()
                )

                if not cadastro_existente:
                    erros.append(
                        f"Um cadastro reserva informado para o item "
                        f"'{item_pregao.item.nome_item}' não foi encontrado."
                    )
                    continue

            if not fornecedor_id_texto:
                erros.append(
                    f"Selecione o fornecedor reserva do item "
                    f"'{item_pregao.item.nome_item}'."
                )
                continue

            try:
                fornecedor_id = int(fornecedor_id_texto)
            except (TypeError, ValueError):
                erros.append(
                    f"O fornecedor reserva do item "
                    f"'{item_pregao.item.nome_item}' é inválido."
                )
                continue

            fornecedor = fornecedores_por_id.get(fornecedor_id)

            if not fornecedor:
                erros.append(
                    f"O fornecedor selecionado para o item "
                    f"'{item_pregao.item.nome_item}' não participa "
                    "desta Chamada Pública."
                )
                continue

            if fornecedor_id in principais_por_item[item_pregao.id]:
                erros.append(
                    f"O fornecedor '{fornecedor.razao_social}' já está "
                    f"adjudicado como principal para o item "
                    f"'{item_pregao.item.nome_item}' e não pode ser "
                    "cadastrado como reserva do mesmo item."
                )
                continue

            if fornecedor_id in fornecedores_usados:
                erros.append(
                    f"O fornecedor '{fornecedor.razao_social}' foi repetido "
                    f"no Cadastro Reserva do item "
                    f"'{item_pregao.item.nome_item}'."
                )
                continue

            fornecedores_usados.add(fornecedor_id)

            if not quantidade_texto:
                erros.append(
                    f"Informe a quantidade reserva do fornecedor "
                    f"'{fornecedor.razao_social}' no item "
                    f"'{item_pregao.item.nome_item}'."
                )
                continue

            try:
                quantidade = decimal_br_para_decimal(
                    quantidade_texto
                )
            except InvalidOperation:
                erros.append(
                    f"A quantidade reserva do fornecedor "
                    f"'{fornecedor.razao_social}' no item "
                    f"'{item_pregao.item.nome_item}' é inválida."
                )
                continue

            if quantidade <= 0:
                erros.append(
                    f"A quantidade reserva do fornecedor "
                    f"'{fornecedor.razao_social}' no item "
                    f"'{item_pregao.item.nome_item}' deve ser maior que zero."
                )
                continue

            if quantidade > item_pregao.quantidade_total:
                erros.append(
                    f"A quantidade reserva do fornecedor "
                    f"'{fornecedor.razao_social}' no item "
                    f"'{item_pregao.item.nome_item}' não pode ultrapassar "
                    f"o quantitativo do certame "
                    f"({formatar_quantidade_chamada(item_pregao.quantidade_total)})."
                )
                continue

            try:
                ordem = int(ordem_texto)
            except (TypeError, ValueError):
                erros.append(
                    f"Informe uma ordem de classificação válida para "
                    f"'{fornecedor.razao_social}' no item "
                    f"'{item_pregao.item.nome_item}'."
                )
                continue

            if ordem < 1:
                erros.append(
                    f"A ordem de classificação de "
                    f"'{fornecedor.razao_social}' no item "
                    f"'{item_pregao.item.nome_item}' deve ser maior que zero."
                )
                continue

            if ordem in ordens_usadas:
                erros.append(
                    f"A ordem de classificação {ordem} foi repetida no item "
                    f"'{item_pregao.item.nome_item}'."
                )
                continue

            ordens_usadas.add(ordem)

            if cadastro_existente:
                if (
                    cadastro_existente.quantidade_utilizada > 0
                    and fornecedor_id
                    != cadastro_existente.fornecedor_id
                ):
                    erros.append(
                        f"Não é possível trocar o fornecedor do cadastro "
                        f"reserva {cadastro_existente.ordem_classificacao}º "
                        f"do item '{item_pregao.item.nome_item}', pois já "
                        "existe quantidade utilizada."
                    )
                    continue

                if (
                    cadastro_existente.quantidade_utilizada > 0
                    and quantidade
                    < cadastro_existente.quantidade_utilizada
                ):
                    erros.append(
                        f"A quantidade reserva de "
                        f"'{fornecedor.razao_social}' no item "
                        f"'{item_pregao.item.nome_item}' não pode ser menor "
                        f"que a quantidade já utilizada "
                        f"({formatar_quantidade_chamada(cadastro_existente.quantidade_utilizada)})."
                    )
                    continue

                if (
                    cadastro_existente.quantidade_utilizada > 0
                    and ordem
                    != cadastro_existente.ordem_classificacao
                ):
                    erros.append(
                        f"A classificação de "
                        f"'{fornecedor.razao_social}' no item "
                        f"'{item_pregao.item.nome_item}' não pode ser alterada "
                        "porque este cadastro já possui quantidade utilizada."
                    )
                    continue

            linhas_validas.append(
                {
                    "cadastro": cadastro_existente,
                    "fornecedor": fornecedor,
                    "marca": marca,
                    "quantidade": quantidade,
                    "ordem": ordem,
                }
            )

        dados_por_item[item_pregao.id] = (
            item_pregao,
            linhas_validas,
        )

    if erros:
        for erro in erros:
            messages.error(request, erro)

        return redirect(
            f"{reverse('documentos:resultado_chamada_publica')}"
            f"?pregao={pregao.id}&aba=cadastro_reserva"
        )

    usuario = (
        request.user
        if request.user.is_authenticated
        else None
    )

    try:
        with transaction.atomic():
            for item_pregao, linhas_validas in dados_por_item.values():
                # Evita conflitos temporários ao trocar classificações
                # entre registros já existentes.
                existentes_submetidos = [
                    linha["cadastro"]
                    for linha in linhas_validas
                    if linha["cadastro"] is not None
                ]

                for indice, cadastro in enumerate(
                    existentes_submetidos,
                    start=1,
                ):
                    CadastroReservaChamadaPublica.objects.filter(
                        pk=cadastro.pk
                    ).update(
                        ordem_classificacao=1000000 + indice
                    )

                for linha in linhas_validas:
                    cadastro = linha["cadastro"]

                    if cadastro is None:
                        cadastro = CadastroReservaChamadaPublica(
                            pregao=pregao,
                            pregao_item=item_pregao,
                            item=item_pregao.item,
                            fornecedor=linha["fornecedor"],
                            quantidade_reserva=linha["quantidade"],
                            marca=linha["marca"],
                            ordem_classificacao=linha["ordem"],
                            status=(
                                CadastroReservaChamadaPublica
                                .STATUS_AGUARDANDO
                            ),
                            registrado_por=usuario,
                        )
                    else:
                        cadastro.pregao = pregao
                        cadastro.pregao_item = item_pregao
                        cadastro.item = item_pregao.item
                        cadastro.fornecedor = linha["fornecedor"]
                        cadastro.quantidade_reserva = linha["quantidade"]
                        cadastro.marca = linha["marca"]
                        cadastro.ordem_classificacao = linha["ordem"]

                        if usuario:
                            cadastro.registrado_por = usuario

                    cadastro.full_clean()
                    cadastro.save()

    except (ValidationError, IntegrityError) as erro:
        logger.exception(
            "Erro ao salvar Cadastro Reserva múltiplo da Chamada Pública %s.",
            pregao.id,
        )
        messages.error(
            request,
            "Não foi possível salvar o Cadastro Reserva. "
            + _mensagem_erro_adjudicacao(erro),
        )
    else:
        messages.success(
            request,
            "Fornecedores do Cadastro Reserva salvos com sucesso.",
        )

    return redirect(
        f"{reverse('documentos:resultado_chamada_publica')}"
        f"?pregao={pregao.id}&aba=cadastro_reserva"
    )



@login_required
def resultado_chamada_publica(request):
    """
    Central da Chamada Pública organizada em abas:
    Resultado, Documentos, Cadastro Reserva e Nova Adjudicação.
    """
    chamadas_queryset = (
        Pregao.objects.filter(
            tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA
        )
        .prefetch_related("municipios", "fornecedores")
        .order_by("-ano", "-numero")
    )

    chamadas_queryset = chamadas_permitidas_resultado(
        request,
        chamadas_queryset,
    )

    chamadas_publicas = list(chamadas_queryset)

    for chamada in chamadas_publicas:
        aplicar_status_calculado_chamada_publica(chamada)

    pregao_id = request.GET.get("pregao")
    aba = (request.GET.get("aba") or "resultado").strip().lower()

    abas_validas = {
        "resultado",
        "documentos",
        "cadastro_reserva",
        "nova_adjudicacao",
    }

    restrito_escola = usuario_eh_consulta_escola(request)
    if restrito_escola and aba == "nova_adjudicacao":
        return HttpResponseForbidden("Acesso não autorizado.")

    if aba not in abas_validas:
        aba = "resultado"

    pregao = None
    projetos = ProjetoVenda.objects.none()
    resultado_por_item = []
    cadastro_reserva_itens = []
    fornecedores_reserva = []
    fornecedores = []
    linhas_itens = []
    contexto_adjudicacao = {}

    if pregao_id:
        pregao_queryset = chamadas_permitidas_resultado(
            request,
            Pregao.objects.filter(
                tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA
            ),
        )

        pregao = get_object_or_404(
            pregao_queryset,
            id=pregao_id,
        )
        aplicar_status_calculado_chamada_publica(pregao)

        projetos = (
            ProjetoVenda.objects.filter(pregao=pregao)
            .select_related("pregao", "fornecedor")
            .prefetch_related("itens", "resultados")
            .order_by("-criado_em")
        )

        if restrito_escola:
            projetos = projetos.filter(status=ProjetoVenda.STATUS_REGISTRADO)

        resultados_ativos = list(
            ResultadoChamadaPublicaItem.objects.filter(
                pregao=pregao,
                status=ResultadoChamadaPublicaItem.STATUS_REGISTRADO,
            )
            .select_related(
                "fornecedor",
                "item",
                "pregao_item",
                "projeto",
                "projeto_item",
            )
            .order_by(
                "pregao_item__ordem",
                "fornecedor__razao_social",
            )
        )

        resultados_por_pregao_item = defaultdict(list)

        for resultado in resultados_ativos:
            resultados_por_pregao_item[
                resultado.pregao_item_id
            ].append(resultado)

        itens_com_quantitativo = set(
            QuantitativoPregao.objects.filter(
                pregao=pregao,
            ).values_list("item_id", flat=True)
        )

        itens_pregao = list(
            PregaoItem.objects.filter(
                pregao=pregao,
                item_id__in=itens_com_quantitativo,
            )
            .select_related("item")
            .order_by("ordem", "item__nome_item")
        )

        for item_pregao in itens_pregao:
            adjudicacoes = []

            for resultado in resultados_por_pregao_item.get(
                item_pregao.id,
                [],
            ):
                adjudicacoes.append(
                    {
                        "fornecedor": resultado.fornecedor,
                        "quantidade": resultado.quantidade_adjudicada,
                        "preco_aquisicao": resultado.valor_unitario,
                        "valor_total": resultado.valor_total,
                    }
                )

            resultado_por_item.append(
                {
                    "item_pregao": item_pregao,
                    "adjudicacoes": adjudicacoes,
                }
            )

        fornecedores_reserva = list(
            fornecedores_validos_chamada_publica(pregao)
        )

        cadastros_por_item = defaultdict(list)

        distratos_abertos_por_item = {
            item_pregao.id: obter_distratos_abertos_cadastro_reserva(
                item_pregao
            )
            for item_pregao in itens_pregao
        } if not restrito_escola else {}

        proximo_cadastro_por_item = {
            item_pregao.id: obter_proximo_cadastro_reserva_fila(
                item_pregao
            )
            for item_pregao in itens_pregao
        } if not restrito_escola else {}

        cadastros_atuais = (
            CadastroReservaChamadaPublica.objects.filter(
                pregao=pregao,
            )
            .select_related(
                "fornecedor",
                "pregao_item",
                "pregao_item__item",
                "item",
            )
            .order_by(
                "pregao_item__ordem",
                "ordem_classificacao",
                "fornecedor__razao_social",
            )
        )

        for cadastro in cadastros_atuais:
            fornecedor = cadastro.fornecedor
            documento_fornecedor = (
                getattr(fornecedor, "cnpj", "")
                or getattr(
                    fornecedor,
                    "cpf_fornecedor_individual",
                    "",
                )
                or getattr(fornecedor, "cpf", "")
                or ""
            )

            status_exibicao, status_classe = (
                _status_cadastro_reserva_exibicao(cadastro)
            )

            distratos_abertos_item = distratos_abertos_por_item.get(
                cadastro.pregao_item_id,
                [],
            )
            proximo_cadastro = proximo_cadastro_por_item.get(
                cadastro.pregao_item_id
            )
            tem_pendente = (cadastro_reserva_tem_contrato_pendente(cadastro) if not restrito_escola else False)

            pode_acionar = bool(
                not restrito_escola
                and distratos_abertos_item
                and proximo_cadastro
                and proximo_cadastro.id == cadastro.id
                and not tem_pendente
            )

            primeiro_distrato = (
                distratos_abertos_item[0]
                if pode_acionar
                else None
            )

            cadastros_por_item[cadastro.pregao_item_id].append(
                {
                    "id": cadastro.id,
                    "fornecedor": fornecedor,
                    "documento": documento_fornecedor,
                    "marca": cadastro.marca or "",
                    "quantidade": cadastro.quantidade_reserva,
                    "ordem_classificacao": cadastro.ordem_classificacao,
                    "status": status_exibicao,
                    "status_classe": status_classe,
                    "status_codigo": cadastro.status,
                    "quantidade_utilizada": cadastro.quantidade_utilizada,
                    "saldo_reserva": cadastro.saldo_reserva,
                    "pode_acionar": pode_acionar,
                    "distrato_item_id": (
                        primeiro_distrato["distrato_item"].id
                        if primeiro_distrato
                        else None
                    ),
                    "saldo_distrato_aberto": (
                        primeiro_distrato["saldo"]
                        if primeiro_distrato
                        else Decimal("0.000")
                    ),
                }
            )

        for item_pregao in itens_pregao:
            reservas_item = cadastros_por_item.get(
                item_pregao.id,
                [],
            )

            proxima_ordem = (
                max(
                    [
                        reserva["ordem_classificacao"]
                        for reserva in reservas_item
                    ],
                    default=0,
                )
                + 1
            )

            cadastro_reserva_itens.append(
                {
                    "item_pregao": item_pregao,
                    "reservas": reservas_item,
                    "proxima_ordem": proxima_ordem,
                }
            )

        if (
            aba == "nova_adjudicacao"
            and not usuario_eh_consulta_escola(request)
        ):
            fornecedores, linhas_itens = (
                montar_contexto_registro_projeto_venda(pregao)
            )
            contexto_adjudicacao = contexto_form_adjudicacao(
                request, pregao, fornecedores, linhas_itens,
            )

    return render(
        request,
        "documentos/resultado_chamada_publica.html",
        {
            "chamadas_publicas": chamadas_publicas,
            "pregao": pregao,
            "aba": aba,
            "projetos": projetos,
            "resultado_por_item": resultado_por_item,
            "cadastro_reserva_itens": cadastro_reserva_itens,
            "fornecedores_reserva": fornecedores_reserva,
            "fornecedores": fornecedores,
            "linhas_itens": linhas_itens,
            "projeto": None,
            "modo_edicao": False,
            "dados_post": {},
            "dentro_resultado": True,
            **contexto_adjudicacao,
        },
    )



def limpar_nome_arquivo_chamada_publica(nome):
    texto = str(nome or "").strip()

    for caractere in ['/', '\\', ':', '*', '?', '"', '<', '>', '|']:
        texto = texto.replace(caractere, "-")

    return texto or "arquivo"


def formatar_quantidade_chamada(valor):
    if valor is None:
        return "0"

    numero = Decimal(valor)
    numero = numero.quantize(Decimal("0.001"))

    if numero == numero.to_integral():
        return f"{int(numero)}"

    texto = f"{numero:,.3f}"
    texto = texto.replace(",", "X").replace(".", ",").replace("X", ".")
    texto = texto.rstrip("0").rstrip(",")

    return texto


def obter_primeiro_municipio_certame(pregao):
    municipio = pregao.municipios.all().order_by("nome").first()

    if not municipio:
        return None

    return municipio


def obter_municipio_texto_resultado(pregao):
    municipio = obter_primeiro_municipio_certame(pregao)

    if not municipio:
        return "-"

    if municipio.uf:
        return f"{municipio.nome}/{municipio.uf}"

    return municipio.nome


def obter_fornecedor_documento_chamada(fornecedor):
    if not fornecedor:
        return "-"

    documento = ""

    tipo = getattr(fornecedor, "tipo_fornecedor_chamada", "")

    if tipo == getattr(Fornecedor, "TIPO_INDIVIDUAL", "individual"):
        documento = getattr(fornecedor, "cpf_fornecedor_individual", "") or getattr(fornecedor, "cpf", "")
    else:
        documento = getattr(fornecedor, "cnpj", "") or getattr(fornecedor, "cpf_fornecedor_individual", "")

    if documento:
        return f"{fornecedor.razao_social} - {documento}"

    return fornecedor.razao_social


def obter_unidade_resultado_chamada(item):
    unidade = ""

    if hasattr(item, "unidade_medida"):
        unidade = str(item.unidade_medida or "").strip()

    if not unidade:
        try:
            unidade = str(item.get_unidade_medida_display() or "").strip()
        except Exception:
            unidade = ""

    mapa = {
        "quilograma": "KG",
        "quilo": "KG",
        "kg": "KG",
        "litro": "Litro",
        "l": "Litro",
        "unidade": "Unid.",
        "unid": "Unid.",
    }

    return mapa.get(unidade.lower(), unidade or "-")


def obter_resultados_chamada_publica(pregao):
    return (
        ResultadoChamadaPublicaItem.objects.filter(
            pregao=pregao,
            status=ResultadoChamadaPublicaItem.STATUS_REGISTRADO,
        )
        .select_related(
            "fornecedor",
            "item",
            "pregao_item",
            "projeto",
            "projeto_item",
        )
        .order_by("item__nome_item", "fornecedor__razao_social", "pregao_item__ordem")
    )


def montar_linhas_resultado_final_chamada_publica(pregao):
    """
    Monta a tabela conforme o modelo:
    1. Primeiro todos os itens adjudicados, ordenados por Gênero Alimentício
       e, dentro do mesmo gênero, por Fornecedor.
    2. Depois os itens desertos/saldos não adjudicados, ao final da tabela.
    3. A coluna Item é sequencial no documento, não necessariamente a ordem original do cadastro.
    """
    resultados = list(obter_resultados_chamada_publica(pregao))

    # Garante explicitamente a ordem da tabela principal:
    # 1º Gênero Alimentício / item; 2º Fornecedor.
    # Assim, todos os fornecedores do mesmo produto ficam em linhas consecutivas.
    resultados.sort(
        key=lambda resultado: (
            (resultado.item.nome_item or "").casefold(),
            (resultado.fornecedor.razao_social or "").casefold(),
            resultado.pregao_item.ordem or 0,
        )
    )

    quantidade_adjudicada_por_item = {}

    for resultado in resultados:
        quantidade_adjudicada_por_item[resultado.pregao_item_id] = (
            quantidade_adjudicada_por_item.get(resultado.pregao_item_id, Decimal("0.000"))
            + (resultado.quantidade_adjudicada or Decimal("0.000"))
        )

    linhas_adjudicadas = []
    linhas_desertas = []

    for resultado in resultados:
        linhas_adjudicadas.append(
            {
                "genero": resultado.item.nome_item,
                "unidade": obter_unidade_resultado_chamada(resultado.item),
                "quantidade": resultado.quantidade_adjudicada,
                "marca": resultado.projeto_item.marca or "-",
                "fornecedor": obter_fornecedor_documento_chamada(resultado.fornecedor),
                "preco": resultado.valor_unitario,
                "valor_total": resultado.valor_total,
                "deserto": False,
            }
        )

    itens_pregao = (
        PregaoItem.objects.filter(pregao=pregao)
        .select_related("item")
        .order_by("ordem", "item__nome_item")
    )

    for item_pregao in itens_pregao:
        quantidade_total = item_pregao.quantidade_total or Decimal("0.000")
        quantidade_adjudicada = quantidade_adjudicada_por_item.get(item_pregao.id, Decimal("0.000"))
        saldo = quantidade_total - quantidade_adjudicada

        if saldo > 0:
            linhas_desertas.append(
                {
                    "genero": item_pregao.item.nome_item,
                    "unidade": obter_unidade_resultado_chamada(item_pregao.item),
                    "quantidade": saldo,
                    "marca": "",
                    "fornecedor": "DESERTO -",
                    "preco": None,
                    "valor_total": Decimal("0.00"),
                    "deserto": True,
                }
            )

    linhas = linhas_adjudicadas + linhas_desertas

    for indice, linha in enumerate(linhas, start=1):
        linha["ordem"] = indice

    return linhas


def aplicar_fonte_run_resultado(run, tamanho=10, negrito=False):
    run.bold = negrito
    run.font.size = Pt(tamanho)
    run.font.name = "Arial"
    try:
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
    except Exception:
        pass


def configurar_celula_texto_resultado(
    celula,
    texto,
    negrito=False,
    tamanho=10,
    alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
):
    celula.text = ""

    paragrafo = celula.paragraphs[0]
    paragrafo.alignment = alinhamento
    paragrafo.paragraph_format.space_before = Pt(0)
    paragrafo.paragraph_format.space_after = Pt(0)
    paragrafo.paragraph_format.line_spacing = 1

    run = paragrafo.add_run(str(texto or ""))
    aplicar_fonte_run_resultado(run, tamanho=tamanho, negrito=negrito)

    celula.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

def ajustar_largura_celula(celula, largura_cm):
    tc = celula._tc
    tcPr = tc.get_or_add_tcPr()
    tcW = tcPr.find(qn("w:tcW"))

    if tcW is None:
        tcW = OxmlElement("w:tcW")
        tcPr.append(tcW)

    tcW.set(qn("w:w"), str(int(largura_cm * 567)))
    tcW.set(qn("w:type"), "dxa")

def configurar_largura_tabela(tabela, largura_pct=5000):
    """
    Configura a largura da tabela em percentual.

    Compatível com versões do python-docx em que tblPr não possui
    o atributo tblW diretamente.
    """
    tbl = tabela._tbl
    tblPr = tbl.tblPr

    tblW = tblPr.find(qn("w:tblW"))

    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)

    tblW.set(qn("w:w"), str(largura_pct))
    tblW.set(qn("w:type"), "pct")



def montar_linhas_cadastro_reserva_resultado_final_chamada_publica(pregao):
    """
    Monta a relação do Cadastro Reserva exibida no Resultado Final da
    Chamada Pública.

    A seção é apenas informativa e, por isso, os valores do Cadastro Reserva
    não são somados ao VALOR TOTAL DA CHAMADA PÚBLICA.
    """
    status_cancelado = getattr(
        CadastroReservaChamadaPublica,
        "STATUS_CANCELADO",
        "cancelado",
    )

    cadastros = (
        CadastroReservaChamadaPublica.objects.filter(
            pregao=pregao,
        )
        .exclude(status=status_cancelado)
        .select_related(
            "pregao_item",
            "pregao_item__item",
            "item",
            "fornecedor",
        )
        .order_by(
            "pregao_item__ordem",
            "ordem_classificacao",
            "fornecedor__razao_social",
        )
    )

    linhas = []

    for cadastro in cadastros:
        fornecedor = cadastro.fornecedor
        pregao_item = cadastro.pregao_item
        item = cadastro.item or pregao_item.item

        documento_fornecedor = (
            (getattr(fornecedor, "cnpj", "") or "").strip()
            or (
                getattr(
                    fornecedor,
                    "cpf_fornecedor_individual",
                    "",
                )
                or ""
            ).strip()
        )

        fornecedor_documento = (
            f"{fornecedor.razao_social} - {documento_fornecedor}"
            if documento_fornecedor
            else fornecedor.razao_social
        )

        preco_aquisicao = (
            pregao_item.media_preco
            if pregao_item and pregao_item.media_preco is not None
            else Decimal("0.00")
        )

        quantidade_reserva = (
            cadastro.quantidade_reserva
            or Decimal("0.000")
        )

        valor_total_reserva = (
            quantidade_reserva * preco_aquisicao
        ).quantize(Decimal("0.01"))

        linhas.append(
            {
                "classificacao": cadastro.ordem_classificacao,
                "produto": item.nome_item,
                "marca": cadastro.marca or "",
                "fornecedor": fornecedor_documento,
                "unidade": obter_unidade_resultado_chamada(item),
                "quantidade": quantidade_reserva,
                "preco_aquisicao": preco_aquisicao,
                "valor_total": valor_total_reserva,
            }
        )

    return linhas



def montar_documento_resultado_final_chamada_publica(pregao):
    linhas = montar_linhas_resultado_final_chamada_publica(pregao)

    documento = Document()

    section = documento.sections[0]
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(1.91)
    section.right_margin = Cm(1.91)

    style = documento.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(10)

    titulo = documento.add_paragraph()
    titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    titulo.paragraph_format.space_after = Pt(18)
    run = titulo.add_run(f"RESULTADO DA CHAMADA PÚBLICA N° {pregao.numero}/{pregao.ano}")
    run.bold = True
    run.font.name = "Arial"
    run.font.size = Pt(10)

    municipio_texto = obter_municipio_texto_resultado(pregao)

    introducao = documento.add_paragraph()
    introducao.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    introducao.paragraph_format.space_after = Pt(10)
    introducao.paragraph_format.line_spacing = 1

    texto_intro = (
        "A CÂMARA DE NEGÓCIOS DA ALIMENTAÇÃO ESCOLAR DA DIRETORIA REGIONAL DO "
        "MUNICÍPIO DE SINOP, torna público para conhecimento dos interessados o Resultado da Chamada Pública "
        f"n°{pregao.numero}/{pregao.ano} para Aquisição de Gêneros Alimentícios da Agricultura Familiar e do "
        "Empreendedor Familiar Rural, e de suas organizações, para atendimento dos alunos matriculados Rede Pública "
        f"Estadual, do município de {municipio_texto}, em observância, ao FNDE/PNAE, Resolução CD/FNDE nº 04 de "
        "26/02/2026 e nº 17 de 23/10/2026, IN nº 011/2024/GS/SEDUC/MT, nos termos do Edital, declarado (s) vencedor (es) :"
    )

    run = introducao.add_run(texto_intro)
    run.font.name = "Arial"
    run.font.size = Pt(10)

    tabela = documento.add_table(rows=1, cols=8)
    tabela.style = "Table Grid"
    tabela.alignment = WD_TABLE_ALIGNMENT.CENTER
    tabela.autofit = False
    configurar_largura_tabela(tabela)

    # Larguras fixas das colunas do Resultado Final da Chamada Pública (cm).
    # A coluna Quant. não teve nova largura informada e, por isso, foi mantida em 0,75 cm.
    larguras = [1.00, 3.30, 1.20, 1.20, 2.00, 5.25, 2.00, 2.21]
    cabecalhos = [
        "Item",
        "Gênero Alimentício",
        "Unid.",
        "Quant.",
        "Marca",
        "Fornecedor/CNPJ/CPF",
        "Preço\nAquisição",
        "Valor Total",
    ]

    for indice, cabecalho in enumerate(cabecalhos):
        celula = tabela.rows[0].cells[indice]
        ajustar_largura_celula(celula, larguras[indice])
        configurar_celula_texto_resultado(celula, cabecalho, negrito=True, tamanho=8)

    total_geral = Decimal("0.00")

    for linha in linhas:
        cells = tabela.add_row().cells

        valores = [
            linha["ordem"],
            linha["genero"],
            linha["unidade"],
            formatar_quantidade_chamada(linha["quantidade"]),
            linha["marca"],
            linha["fornecedor"],
            formatar_moeda_br(linha["preco"]) if linha["preco"] is not None else "",
            formatar_moeda_br(linha["valor_total"]) if linha["valor_total"] is not None else "",
        ]

        for indice, valor in enumerate(valores):
            ajustar_largura_celula(cells[indice], larguras[indice])

            alinhamento = WD_ALIGN_PARAGRAPH.LEFT if indice in [1, 5] else WD_ALIGN_PARAGRAPH.CENTER
            configurar_celula_texto_resultado(
                cells[indice],
                valor,
                negrito=False,
                tamanho=8,
                alinhamento=alinhamento,
            )

        if linha["valor_total"] is not None:
            total_geral += linha["valor_total"]

    # Linhas em branco com zeros ao final, seguindo o padrão do modelo enviado.
    for _ in range(4):
        cells = tabela.add_row().cells

        for indice in range(7):
            ajustar_largura_celula(cells[indice], larguras[indice])
            configurar_celula_texto_resultado(cells[indice], "", tamanho=8)

        ajustar_largura_celula(cells[7], larguras[7])
        configurar_celula_texto_resultado(cells[7], "R$ 0,00", tamanho=8)

    # Cadastro de Fornecedores Reserva.
    # Esta parte só é exibida quando houver pelo menos um cadastro reserva
    # vigente para a Chamada Pública.
    linhas_cadastro_reserva = (
        montar_linhas_cadastro_reserva_resultado_final_chamada_publica(
            pregao
        )
    )

    if linhas_cadastro_reserva:
        paragrafo_reserva = documento.add_paragraph()
        paragrafo_reserva.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        paragrafo_reserva.paragraph_format.space_before = Pt(10)
        paragrafo_reserva.paragraph_format.space_after = Pt(8)
        paragrafo_reserva.paragraph_format.line_spacing = 1

        run = paragrafo_reserva.add_run(
            "Abaixo segue a ordem de classificação dos fornecedores "
            "habilitados não selecionados inicialmente, para fins de "
            "constituição de cadastro de reserva, a ser utilizado em caso "
            "de inexecução contratual, observada a ordem de classificação "
            "estabelecida no edital."
        )
        aplicar_fonte_run_resultado(
            run,
            tamanho=10,
            negrito=False,
        )

        tabela_reserva = documento.add_table(
            rows=1,
            cols=8,
        )
        tabela_reserva.style = "Table Grid"
        tabela_reserva.alignment = WD_TABLE_ALIGNMENT.CENTER
        tabela_reserva.autofit = False
        configurar_largura_tabela(tabela_reserva)

        larguras_reserva = [
            1.35,  # Classificação
            3.25,  # Produto
            1.75,  # Marca
            4.70,  # Fornecedor/CNPJ ou CPF
            1.40,  # Unidade de Medida
            1.25,  # Quant.
            2.00,  # Preço Aquisição
            2.21,  # Valor Total
        ]

        cabecalhos_reserva = [
            "Classificação",
            "Produto",
            "Marca",
            "Fornecedor/CNPJ ou CPF",
            "Unidade de\nMedida",
            "Quant.",
            "Preço\nAquisição",
            "Valor Total",
        ]

        for indice, cabecalho in enumerate(
            cabecalhos_reserva
        ):
            celula = tabela_reserva.rows[0].cells[indice]
            ajustar_largura_celula(
                celula,
                larguras_reserva[indice],
            )
            configurar_celula_texto_resultado(
                celula,
                cabecalho,
                negrito=True,
                tamanho=8,
            )

        for linha_reserva in linhas_cadastro_reserva:
            cells = tabela_reserva.add_row().cells

            valores_reserva = [
                linha_reserva["classificacao"],
                linha_reserva["produto"],
                linha_reserva["marca"],
                linha_reserva["fornecedor"],
                linha_reserva["unidade"],
                formatar_quantidade_chamada(
                    linha_reserva["quantidade"]
                ),
                formatar_moeda_br(
                    linha_reserva["preco_aquisicao"]
                ),
                formatar_moeda_br(
                    linha_reserva["valor_total"]
                ),
            ]

            for indice, valor in enumerate(
                valores_reserva
            ):
                ajustar_largura_celula(
                    cells[indice],
                    larguras_reserva[indice],
                )

                alinhamento = (
                    WD_ALIGN_PARAGRAPH.LEFT
                    if indice in [1, 3]
                    else WD_ALIGN_PARAGRAPH.CENTER
                )

                configurar_celula_texto_resultado(
                    cells[indice],
                    valor,
                    negrito=False,
                    tamanho=8,
                    alinhamento=alinhamento,
                )

    # Valor total geral da Chamada Pública, com valor numérico e por extenso.
    # O total é a soma da coluna "Valor Total" de todas as linhas adjudicadas
    # que compõem este documento.
    valor_total_extenso = valor_por_extenso(total_geral).upper()
    texto_valor_total = (
        f"VALOR TOTAL DA CHAMADA PÚBLICA {formatar_moeda_br(total_geral)} "
        f"({valor_total_extenso})."
    )

    paragrafo_total = documento.add_paragraph()
    paragrafo_total.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragrafo_total.paragraph_format.space_before = Pt(8)
    paragrafo_total.paragraph_format.space_after = Pt(0)
    paragrafo_total.paragraph_format.line_spacing = 1

    run = paragrafo_total.add_run(texto_valor_total)
    aplicar_fonte_run_resultado(run, tamanho=10, negrito=True)

    documento.add_paragraph("")

    municipio_assinatura = obter_primeiro_municipio_certame(pregao)
    nome_municipio_assinatura = municipio_assinatura.nome if municipio_assinatura else "Sinop"

    data_documento = timezone.localdate()
    meses = [
        "",
        "janeiro",
        "fevereiro",
        "março",
        "abril",
        "maio",
        "junho",
        "julho",
        "agosto",
        "setembro",
        "outubro",
        "novembro",
        "dezembro",
    ]

    p_data = documento.add_paragraph()
    p_data.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_data.paragraph_format.space_before = Pt(18)
    run = p_data.add_run(
        f"{nome_municipio_assinatura}, {data_documento.day} de {meses[data_documento.month]} de {data_documento.year}"
    )
    run.font.name = "Arial"
    run.font.size = Pt(10)

    documento.add_paragraph("")
    documento.add_paragraph("")

    assinatura = documento.add_paragraph()
    assinatura.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = assinatura.add_run("___________________________________________________")
    run.font.name = "Arial"
    run.font.size = Pt(10)

    assinatura_nome = documento.add_paragraph()
    assinatura_nome.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = assinatura_nome.add_run("Câmara de Negócios da Alimentação Escolar")
    run.font.name = "Arial"
    run.font.size = Pt(10)

    return documento


def nome_arquivo_resultado_chamada_publica(pregao, extensao):
    nome_base = f"Resultado_Final_Chamada_Publica_{pregao.numero}_{pregao.ano}"
    return f"{limpar_nome_arquivo_chamada_publica(nome_base)}.{extensao}"



def _identificacao_fornecedor_relatorio_chamada(fornecedor):
    if not fornecedor:
        return ""

    nome = fornecedor.razao_social or ""
    documento = (
        getattr(fornecedor, "cnpj", "")
        or getattr(fornecedor, "cpf", "")
        or ""
    )

    return f"{nome} - {documento}" if documento else nome


def _ordinal_adjudicado(numero):
    return f"{numero}º Adjudicado"


def _dados_fornecedores_adjudicados_reserva_chamada(pregao):
    quantitativos = {
        q.item_id: q
        for q in QuantitativoPregao.objects.filter(pregao=pregao)
        .select_related("item")
    }

    itens_pregao = list(
        PregaoItem.objects.filter(
            pregao=pregao,
            item_id__in=quantitativos.keys(),
        )
        .select_related("item")
        .order_by("ordem", "item__nome_item")
    )

    resultados = (
        ResultadoChamadaPublicaItem.objects.filter(
            pregao=pregao,
            status=ResultadoChamadaPublicaItem.STATUS_REGISTRADO,
            pregao_item__in=itens_pregao,
        )
        .select_related(
            "fornecedor",
            "projeto_item",
            "pregao_item",
            "item",
        )
        .order_by("pregao_item__ordem", "criado_em", "id")
    )

    resultados_por_item = {}
    ordem_fornecedores = {}

    for resultado in resultados:
        item_id = resultado.pregao_item_id
        resultados_por_item.setdefault(item_id, {})
        ordem_fornecedores.setdefault(item_id, [])

        fornecedor_id = resultado.fornecedor_id

        if fornecedor_id not in resultados_por_item[item_id]:
            resultados_por_item[item_id][fornecedor_id] = {
                "fornecedor": _identificacao_fornecedor_relatorio_chamada(
                    resultado.fornecedor
                ),
                "marcas": [],
                "quantidade": Decimal("0.000"),
            }
            ordem_fornecedores[item_id].append(fornecedor_id)

        agregado = resultados_por_item[item_id][fornecedor_id]
        agregado["quantidade"] += (
            resultado.quantidade_adjudicada or Decimal("0.000")
        )

        marca = (resultado.projeto_item.marca or "").strip()
        if marca and marca not in agregado["marcas"]:
            agregado["marcas"].append(marca)

    reservas = {}

    reservas_queryset = (
        CadastroReservaChamadaPublica.objects.filter(
            pregao=pregao,
            status__in=[
                CadastroReservaChamadaPublica.STATUS_AGUARDANDO,
                CadastroReservaChamadaPublica.STATUS_AGUARDANDO_CONTRATO,
                CadastroReservaChamadaPublica.STATUS_CONTRATADO,
                CadastroReservaChamadaPublica.STATUS_ATIVO,
            ],
            pregao_item__in=itens_pregao,
        )
        .select_related("fornecedor", "pregao_item", "item")
        .order_by(
            "pregao_item__ordem",
            "ordem_classificacao",
            "id",
        )
    )

    for cadastro_reserva in reservas_queryset:
        reservas.setdefault(
            cadastro_reserva.pregao_item_id,
            cadastro_reserva,
        )

    linhas = []
    max_adjudicados = 1

    for item_pregao in itens_pregao:
        adjudicados = []

        for fornecedor_id in ordem_fornecedores.get(item_pregao.id, []):
            agregado = resultados_por_item[item_pregao.id][fornecedor_id]
            adjudicados.append(
                {
                    "fornecedor": agregado["fornecedor"],
                    "marca": " / ".join(agregado["marcas"]),
                    "quantidade": agregado["quantidade"],
                }
            )

        max_adjudicados = max(max_adjudicados, len(adjudicados))

        cadastro = reservas.get(item_pregao.id)
        reserva = {
            "fornecedor": "",
            "marca": "",
            "quantidade": None,
        }

        if cadastro:
            reserva = {
                "fornecedor": _identificacao_fornecedor_relatorio_chamada(
                    cadastro.fornecedor
                ),
                "marca": cadastro.marca or "",
                "quantidade": cadastro.quantidade_reserva,
            }

        q = quantitativos.get(item_pregao.item_id)

        linhas.append(
            {
                "ordem": item_pregao.ordem,
                "item": item_pregao.item,
                "unidade": item_pregao.item.get_unidade_medida_display(),
                "quantidade_certame": (
                    q.quantidade if q else item_pregao.quantidade_total
                ),
                "adjudicados": adjudicados,
                "reserva": reserva,
            }
        )

    return linhas, max_adjudicados


def montar_documento_fornecedores_adjudicados_reserva_chamada(pregao):
    linhas, max_adjudicados = (
        _dados_fornecedores_adjudicados_reserva_chamada(pregao)
    )

    documento = Document()
    secao = documento.sections[0]
    secao.orientation = WD_ORIENT.LANDSCAPE

    if max_adjudicados <= 3:
        secao.page_width = Cm(29.7)
        secao.page_height = Cm(21)
        largura_util = 28.1
    else:
        secao.page_width = Cm(42)
        secao.page_height = Cm(29.7)
        largura_util = 40.4

    secao.top_margin = Cm(0.8)
    secao.bottom_margin = Cm(0.8)
    secao.left_margin = Cm(0.8)
    secao.right_margin = Cm(0.8)

    documento.styles["Normal"].font.name = "Arial"
    documento.styles["Normal"].font.size = Pt(7)

    cabecalho = documento.add_table(rows=2, cols=1)
    _word_configurar_tabela(cabecalho)
    _word_bordas_tabela(cabecalho)

    _word_preencher_celula(
        cabecalho.cell(0, 0),
        "CÂMARA DE NEGÓCIOS DA ALIMENTAÇÃO ESCOLAR DA DIRETORIA REGIONAL DE EDUCAÇÃO",
        tamanho=9,
        negrito=True,
        alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
    )
    _word_preencher_celula(
        cabecalho.cell(1, 0),
        (
            "FORNECEDORES ADJUDICADOS E CADASTRO RESERVA - "
            f"CHAMADA PÚBLICA Nº {pregao.numero}/{pregao.ano}"
        ),
        tamanho=9,
        negrito=True,
        alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
    )

    documento.add_paragraph().paragraph_format.space_after = Pt(2)

    dados = documento.add_table(rows=2, cols=3)
    _word_configurar_tabela(dados)
    _word_bordas_tabela(dados)

    _word_preencher_celula(
        dados.cell(0, 0),
        f"Chamada Pública: {pregao.numero}/{pregao.ano}",
        tamanho=8,
    )
    _word_preencher_celula(
        dados.cell(0, 1),
        f"Data: {timezone.localdate().strftime('%d/%m/%Y')}",
        tamanho=8,
    )
    _word_preencher_celula(
        dados.cell(0, 2),
        f"Responsável: {pregao.nome_pregoeiro or ''}",
        tamanho=8,
    )

    municipios_texto = ", ".join(
        [
            (
                f"{m.nome}/{m.uf}"
                if getattr(m, "uf", "")
                else m.nome
            )
            for m in pregao.municipios.all().order_by("nome")
        ]
    )

    cel = dados.cell(1, 0).merge(dados.cell(1, 2))
    _word_preencher_celula(
        cel,
        f"Município(s): {municipios_texto or '-'}",
        tamanho=8,
    )

    documento.add_paragraph().paragraph_format.space_after = Pt(2)

    grupos = max_adjudicados + 1  # último é Cadastro Reserva
    total_colunas = 4 + grupos * 3
    tabela = documento.add_table(rows=2, cols=total_colunas)
    _word_configurar_tabela(tabela)
    _word_bordas_tabela(tabela)

    for c in range(4):
        tabela.cell(0, c).merge(tabela.cell(1, c))

    for c, texto in [
        (0, "Nº"),
        (1, "Gênero Alimentício"),
        (2, "Unid."),
        (3, "Quant. Certame"),
    ]:
        _word_preencher_celula(
            tabela.cell(0, c),
            texto,
            tamanho=6.5,
            negrito=True,
            alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
        )
        _word_sombrear_celula(tabela.cell(0, c), "D9D9D9")

    coluna = 4

    for indice in range(1, max_adjudicados + 1):
        tabela.cell(0, coluna).merge(tabela.cell(0, coluna + 2))
        _word_preencher_celula(
            tabela.cell(0, coluna),
            _ordinal_adjudicado(indice),
            tamanho=6.5,
            negrito=True,
            alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
        )
        _word_sombrear_celula(tabela.cell(0, coluna), "CFE2F3")

        for d, texto in enumerate(["Fornecedor", "Marca", "Quant."]):
            _word_preencher_celula(
                tabela.cell(1, coluna + d),
                texto,
                tamanho=6,
                negrito=True,
                alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
            )
            _word_sombrear_celula(
                tabela.cell(1, coluna + d),
                "D9D9D9",
            )

        coluna += 3

    tabela.cell(0, coluna).merge(tabela.cell(0, coluna + 2))
    _word_preencher_celula(
        tabela.cell(0, coluna),
        "Cadastro Reserva",
        tamanho=6.5,
        negrito=True,
        alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
    )
    _word_sombrear_celula(tabela.cell(0, coluna), "FFF2CC")

    for d, texto in enumerate(["Fornecedor", "Marca", "Quant."]):
        _word_preencher_celula(
            tabela.cell(1, coluna + d),
            texto,
            tamanho=6,
            negrito=True,
            alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
        )
        _word_sombrear_celula(
            tabela.cell(1, coluna + d),
            "FFF2CC",
        )

    fixas = [0.7, 3.0, 1.4, 1.5]
    disponivel = max(largura_util - sum(fixas), 8.0)
    largura_grupo = disponivel / grupos
    trio = [
        largura_grupo * 0.55,
        largura_grupo * 0.25,
        largura_grupo * 0.20,
    ]
    larguras = list(fixas)

    for _ in range(grupos):
        larguras.extend(trio)

    for row in tabela.rows:
        for idx, cell in enumerate(row.cells):
            if idx < len(larguras):
                cell.width = Cm(larguras[idx])

    fonte_linha = 6.2 if max_adjudicados <= 3 else 5.5

    for linha in linhas:
        row = tabela.add_row().cells

        valores = [
            linha["ordem"],
            linha["item"].nome_item,
            linha["unidade"],
            formatar_numero_br(linha["quantidade_certame"]),
        ]

        for i in range(max_adjudicados):
            if i < len(linha["adjudicados"]):
                a = linha["adjudicados"][i]
                valores.extend(
                    [
                        a["fornecedor"],
                        a["marca"],
                        formatar_numero_br(a["quantidade"]),
                    ]
                )
            else:
                valores.extend(["", "", ""])

        r = linha["reserva"]
        valores.extend(
            [
                r["fornecedor"],
                r["marca"],
                (
                    formatar_numero_br(r["quantidade"])
                    if r["quantidade"] is not None
                    else ""
                ),
            ]
        )

        for idx, valor in enumerate(valores):
            if idx >= 4:
                pos = (idx - 4) % 3
            else:
                pos = None

            alinhamento = (
                WD_ALIGN_PARAGRAPH.CENTER
                if idx in (0, 2, 3) or (idx >= 4 and pos in (1, 2))
                else WD_ALIGN_PARAGRAPH.LEFT
            )

            _word_preencher_celula(
                row[idx],
                valor,
                tamanho=fonte_linha,
                negrito=(idx == 1),
                alinhamento=alinhamento,
            )
            row[idx].width = Cm(larguras[idx])

    documento.add_paragraph()

    assinaturas = documento.add_table(rows=1, cols=2)
    assinaturas.alignment = WD_TABLE_ALIGNMENT.CENTER

    for idx, texto in enumerate(
        [
            (
                f"{pregao.nome_pregoeiro or ''}\n"
                "Responsável pela Chamada Pública"
            ),
            "Responsável / Comissão",
        ]
    ):
        p = assinaturas.cell(0, idx).paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(24)

        run = p.add_run("________________________________________\n")
        _word_definir_fonte(run, "Arial", 9)

        run2 = p.add_run(texto)
        _word_definir_fonte(run2, "Arial", 9)

    return documento


@login_required
def gerar_fornecedores_adjudicados_reserva_chamada_word(request, pregao_id):
    pregao = get_object_or_404(
        Pregao,
        id=pregao_id,
        tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA,
    )

    if not usuario_pode_acessar_pregao_documentos(request, pregao):
        return redirect("documentos:resultado_chamada_publica")

    documento = montar_documento_fornecedores_adjudicados_reserva_chamada(
        pregao
    )

    nome = (
        f"Fornecedores_Adjudicados_Cadastro_Reserva_"
        f"Chamada_Publica_{pregao.numero}_{pregao.ano}"
    )

    return resposta_download_docx(documento, nome)


@login_required
def gerar_fornecedores_adjudicados_reserva_chamada_pdf(request, pregao_id):
    pregao = get_object_or_404(
        Pregao,
        id=pregao_id,
        tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA,
    )

    if not usuario_pode_acessar_pregao_documentos(request, pregao):
        return redirect("documentos:resultado_chamada_publica")

    try:
        documento = montar_documento_fornecedores_adjudicados_reserva_chamada(
            pregao
        )
        nome = (
            f"Fornecedores_Adjudicados_Cadastro_Reserva_"
            f"Chamada_Publica_{pregao.numero}_{pregao.ano}"
        )
        return resposta_download_pdf(documento, nome)
    except (FileNotFoundError, ValueError) as erro:
        messages.error(request, str(erro))
        return redirect(
            f"{reverse('documentos:resultado_chamada_publica')}"
            f"?pregao={pregao.id}"
        )



# ============================================================
# CHAMADA PÚBLICA - ATAS DA SESSÃO
# ============================================================

def _fornecedor_cpf_cnpj_chamada(fornecedor):
    if not fornecedor:
        return ""

    if (
        getattr(fornecedor, "tipo_fornecedor_chamada", "")
        == getattr(Fornecedor, "TIPO_INDIVIDUAL", "individual")
    ):
        return (
            getattr(fornecedor, "cpf_fornecedor_individual", "")
            or getattr(fornecedor, "cpf", "")
            or ""
        )

    return (
        getattr(fornecedor, "cnpj", "")
        or getattr(fornecedor, "cpf_fornecedor_individual", "")
        or ""
    )


def _tipo_fornecedor_chamada_texto(fornecedor):
    if not fornecedor:
        return ""

    try:
        return fornecedor.get_tipo_fornecedor_chamada_display()
    except Exception:
        return str(getattr(fornecedor, "tipo_fornecedor_chamada", "") or "")


def _representante_participante_chamada(fornecedor):
    """
    Conforme o modelo da Ata de Fornecedores Participantes:
    - se houver procurador cadastrado, usa o procurador;
    - caso contrário, usa o representante legal.
    """
    procurador = (getattr(fornecedor, "procurador", "") or "").strip()

    if procurador:
        rg = (getattr(fornecedor, "rg_procurador", "") or "").strip()
        orgao = (
            getattr(fornecedor, "orgao_expedidor_procurador", "")
            or ""
        ).strip()
        cpf = (getattr(fornecedor, "cpf_procurador", "") or "").strip()

        documentos = []
        if rg:
            documentos.append(
                f"RG: {rg}{f' {orgao}' if orgao else ''}"
            )
        if cpf:
            documentos.append(f"CPF: {cpf}")

        return procurador, " - ".join(documentos)

    representante = (
        getattr(fornecedor, "representante_legal", "")
        or ""
    ).strip()

    rg = (getattr(fornecedor, "rg_representante", "") or "").strip()
    orgao = (
        getattr(fornecedor, "orgao_expedidor_representante", "")
        or ""
    ).strip()
    cpf = (getattr(fornecedor, "cpf_representante", "") or "").strip()

    documentos = []
    if rg:
        documentos.append(
            f"RG: {rg}{f' {orgao}' if orgao else ''}"
        )
    if cpf:
        documentos.append(f"CPF: {cpf}")

    return representante, " - ".join(documentos)


def _configurar_documento_ata_chamada(documento):
    secao = documento.sections[0]
    secao.top_margin = Cm(1.6)
    secao.bottom_margin = Cm(1.6)
    secao.left_margin = Cm(1.6)
    secao.right_margin = Cm(1.6)

    estilo = documento.styles["Normal"]
    estilo.font.name = "Times New Roman"
    estilo.font.size = Pt(10)

    return documento


def montar_ata_fornecedores_participantes_chamada_publica(pregao):
    """
    Gera a Ata da Sessão - Fornecedores Participantes conforme o modelo
    encaminhado pelo usuário.
    """
    documento = _configurar_documento_ata_chamada(Document())

    fornecedores = list(
        pregao.fornecedores.filter(
            tipo_fornecedor_chamada__in=[
                Fornecedor.TIPO_INDIVIDUAL,
                Fornecedor.TIPO_GRUPO_FORMAL,
            ],
        ).order_by("razao_social")
    )

    tabela = documento.add_table(rows=1, cols=5)
    _word_configurar_tabela(tabela)
    _word_bordas_tabela(tabela)

    cabecalhos = [
        "Fornecedor",
        "CPF/CNPJ",
        "Tipo (Grupo Formal / Informal / Individual)",
        "Representante",
        "Doc. Identificação (RG/CPF)",
    ]

    larguras = [3.5, 2.6, 3.6, 4.8, 4.1]

    for indice, texto in enumerate(cabecalhos):
        celula = tabela.rows[0].cells[indice]
        _word_preencher_celula(
            celula,
            texto,
            nome_fonte="Times New Roman",
            tamanho=9.5,
            negrito=False,
            alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
        )
        _word_sombrear_celula(celula, "D9E4F2")
        celula.width = Cm(larguras[indice])

    for fornecedor in fornecedores:
        representante, documento_representante = (
            _representante_participante_chamada(fornecedor)
        )

        valores = [
            fornecedor.razao_social or "",
            _fornecedor_cpf_cnpj_chamada(fornecedor),
            _tipo_fornecedor_chamada_texto(fornecedor),
            representante,
            documento_representante,
        ]

        celulas = tabela.add_row().cells

        for indice, valor in enumerate(valores):
            _word_preencher_celula(
                celulas[indice],
                valor,
                nome_fonte="Times New Roman",
                tamanho=9,
                alinhamento=WD_ALIGN_PARAGRAPH.LEFT,
            )
            celulas[indice].width = Cm(larguras[indice])

    if not fornecedores:
        celulas = tabela.add_row().cells
        celula = celulas[0].merge(celulas[4])
        _word_preencher_celula(
            celula,
            "Nenhum fornecedor participante cadastrado para esta Chamada Pública.",
            nome_fonte="Times New Roman",
            tamanho=9,
            alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
        )

    return documento


def _agrupar_adjudicacao_chamada_por_fornecedor(pregao):
    """
    Agrupa as adjudicações PRINCIPAIS da sessão por fornecedor.
    Não inclui adjudicações posteriores do Cadastro Reserva decorrentes
    de distratos, preservando o caráter histórico da Ata da Sessão.
    """
    resultados = (
        ResultadoChamadaPublicaItem.objects.filter(
            pregao=pregao,
            status=ResultadoChamadaPublicaItem.STATUS_REGISTRADO,
        )
        .select_related(
            "fornecedor",
            "item",
            "pregao_item",
            "projeto_item",
        )
        .order_by(
            "fornecedor__razao_social",
            "pregao_item__ordem",
            "item__nome_item",
            "id",
        )
    )

    grupos = []
    por_fornecedor = {}

    for resultado in resultados:
        fornecedor_id = resultado.fornecedor_id

        if fornecedor_id not in por_fornecedor:
            grupo = {
                "fornecedor": resultado.fornecedor,
                "itens": [],
                "valor_total": Decimal("0.00"),
            }
            por_fornecedor[fornecedor_id] = grupo
            grupos.append(grupo)

        grupo = por_fornecedor[fornecedor_id]

        valor_total = (
            resultado.valor_total
            if resultado.valor_total is not None
            else (
                resultado.quantidade_adjudicada
                * resultado.valor_unitario
            )
        )

        grupo["itens"].append(
            {
                "produto": resultado.item.nome_item,
                "marca": resultado.projeto_item.marca or "",
                "unidade": resultado.item.get_unidade_medida_display(),
                "preco": resultado.valor_unitario,
                "quantidade": resultado.quantidade_adjudicada,
                "valor_total": valor_total,
            }
        )

        grupo["valor_total"] += valor_total

    return grupos


def montar_ata_adjudicacao_chamada_publica(pregao):
    """
    Gera a Ata da Sessão - da Adjudicação conforme o modelo encaminhado:
    fornecedor + CPF/CNPJ, itens adjudicados e valor total geral por extenso.
    """
    documento = _configurar_documento_ata_chamada(Document())

    grupos = _agrupar_adjudicacao_chamada_por_fornecedor(pregao)

    tabela = documento.add_table(rows=0, cols=6)
    _word_configurar_tabela(tabela)
    _word_bordas_tabela(tabela)

    larguras = [4.2, 2.8, 2.6, 2.8, 2.4, 3.4]
    total_geral = Decimal("0.00")
    primeiro_fornecedor = True

    for grupo in grupos:
        fornecedor = grupo["fornecedor"]

        # Separação visual entre fornecedores, conforme o modelo.
        if not primeiro_fornecedor:
            celulas_espaco = tabela.add_row().cells
            celula_espaco = celulas_espaco[0].merge(celulas_espaco[5])
            _word_preencher_celula(
                celula_espaco,
                "",
                nome_fonte="Times New Roman",
                tamanho=3,
            )
        primeiro_fornecedor = False

        celulas_fornecedor = tabela.add_row().cells
        celula_fornecedor = celulas_fornecedor[0].merge(
            celulas_fornecedor[5]
        )

        texto_fornecedor = (
            f"Fornecedor: {fornecedor.razao_social or ''} - "
            f"CNPJ/CPF: {_fornecedor_cpf_cnpj_chamada(fornecedor)}"
        )

        _word_preencher_celula(
            celula_fornecedor,
            texto_fornecedor,
            nome_fonte="Times New Roman",
            tamanho=10,
            negrito=True,
            alinhamento=WD_ALIGN_PARAGRAPH.LEFT,
        )
        _word_sombrear_celula(celula_fornecedor, "D9E4F2")

        # O modelo mostra os títulos das colunas no início da tabela.
        # Repetimos para cada fornecedor para manter legibilidade quando
        # o documento ocupar mais de uma página.
        celulas_header = tabela.add_row().cells
        cabecalhos = [
            "PRODUTO",
            "MARCA",
            "UNID.",
            "PREÇO (R$)",
            "QUANT.",
            "VALOR TOTAL (R$)",
        ]

        for indice, texto in enumerate(cabecalhos):
            _word_preencher_celula(
                celulas_header[indice],
                texto,
                nome_fonte="Times New Roman",
                tamanho=9.5,
                negrito=True,
                alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
            )
            _word_sombrear_celula(
                celulas_header[indice],
                "D9E4F2",
            )
            celulas_header[indice].width = Cm(larguras[indice])

        for item in grupo["itens"]:
            celulas = tabela.add_row().cells

            valores = [
                item["produto"],
                item["marca"],
                item["unidade"],
                formatar_moeda_br(item["preco"]).replace("R$ ", ""),
                formatar_quantidade_chamada(item["quantidade"]),
                formatar_moeda_br(item["valor_total"]),
            ]

            alinhamentos = [
                WD_ALIGN_PARAGRAPH.LEFT,
                WD_ALIGN_PARAGRAPH.CENTER,
                WD_ALIGN_PARAGRAPH.CENTER,
                WD_ALIGN_PARAGRAPH.CENTER,
                WD_ALIGN_PARAGRAPH.CENTER,
                WD_ALIGN_PARAGRAPH.CENTER,
            ]

            for indice, valor in enumerate(valores):
                _word_preencher_celula(
                    celulas[indice],
                    valor,
                    nome_fonte="Times New Roman",
                    tamanho=9,
                    alinhamento=alinhamentos[indice],
                )
                celulas[indice].width = Cm(larguras[indice])

        total_geral += grupo["valor_total"]

    if not grupos:
        celulas = tabela.add_row().cells
        celula = celulas[0].merge(celulas[5])
        _word_preencher_celula(
            celula,
            "Nenhum produto adjudicado para esta Chamada Pública.",
            nome_fonte="Times New Roman",
            tamanho=9,
            alinhamento=WD_ALIGN_PARAGRAPH.CENTER,
        )

    paragrafo_total = documento.add_paragraph()
    paragrafo_total.paragraph_format.space_before = Pt(10)
    paragrafo_total.paragraph_format.space_after = Pt(0)

    run1 = paragrafo_total.add_run("VALOR TOTAL ADJUDICADO: ")
    _word_definir_fonte(
        run1,
        "Times New Roman",
        11,
        True,
    )

    run2 = paragrafo_total.add_run(formatar_moeda_br(total_geral))
    _word_definir_fonte(
        run2,
        "Times New Roman",
        11,
        True,
    )

    run3 = paragrafo_total.add_run(
        f" - {valor_por_extenso(total_geral)}"
    )
    _word_definir_fonte(
        run3,
        "Times New Roman",
        11,
        False,
    )

    return documento


@login_required
def gerar_ata_fornecedores_participantes_chamada_word(
    request,
    pregao_id,
):
    pregao = get_object_or_404(
        Pregao,
        id=pregao_id,
        tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA,
    )

    if not usuario_pode_acessar_pregao_documentos(request, pregao):
        return redirect("documentos:resultado_chamada_publica")

    documento = montar_ata_fornecedores_participantes_chamada_publica(
        pregao
    )

    nome = (
        f"Ata_Sessao_Fornecedores_Participantes_"
        f"Chamada_Publica_{pregao.numero}_{pregao.ano}"
    )

    return resposta_download_docx(documento, nome)


@login_required
def gerar_ata_fornecedores_participantes_chamada_pdf(
    request,
    pregao_id,
):
    pregao = get_object_or_404(
        Pregao,
        id=pregao_id,
        tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA,
    )

    if not usuario_pode_acessar_pregao_documentos(request, pregao):
        return redirect("documentos:resultado_chamada_publica")

    try:
        documento = montar_ata_fornecedores_participantes_chamada_publica(
            pregao
        )

        nome = (
            f"Ata_Sessao_Fornecedores_Participantes_"
            f"Chamada_Publica_{pregao.numero}_{pregao.ano}"
        )

        return resposta_download_pdf(documento, nome)
    except (FileNotFoundError, ValueError) as erro:
        messages.error(request, str(erro))
        return redirect(
            f"{reverse('documentos:resultado_chamada_publica')}"
            f"?pregao={pregao.id}"
        )


@login_required
def gerar_ata_adjudicacao_chamada_word(request, pregao_id):
    pregao = get_object_or_404(
        Pregao,
        id=pregao_id,
        tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA,
    )

    if not usuario_pode_acessar_pregao_documentos(request, pregao):
        return redirect("documentos:resultado_chamada_publica")

    documento = montar_ata_adjudicacao_chamada_publica(pregao)

    nome = (
        f"Ata_Sessao_da_Adjudicacao_"
        f"Chamada_Publica_{pregao.numero}_{pregao.ano}"
    )

    return resposta_download_docx(documento, nome)


@login_required
def gerar_ata_adjudicacao_chamada_pdf(request, pregao_id):
    pregao = get_object_or_404(
        Pregao,
        id=pregao_id,
        tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA,
    )

    if not usuario_pode_acessar_pregao_documentos(request, pregao):
        return redirect("documentos:resultado_chamada_publica")

    try:
        documento = montar_ata_adjudicacao_chamada_publica(pregao)

        nome = (
            f"Ata_Sessao_da_Adjudicacao_"
            f"Chamada_Publica_{pregao.numero}_{pregao.ano}"
        )

        return resposta_download_pdf(documento, nome)
    except (FileNotFoundError, ValueError) as erro:
        messages.error(request, str(erro))
        return redirect(
            f"{reverse('documentos:resultado_chamada_publica')}"
            f"?pregao={pregao.id}"
        )


@login_required
def gerar_resultado_chamada_publica_word(request, pregao_id):
    pregao = get_object_or_404(Pregao, id=pregao_id, tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA)

    documento = montar_documento_resultado_final_chamada_publica(pregao)

    arquivo_saida = BytesIO()
    documento.save(arquivo_saida)
    arquivo_saida.seek(0)

    response = HttpResponse(
        arquivo_saida.getvalue(),
        content_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )
    response["Content-Disposition"] = f'attachment; filename="{nome_arquivo_resultado_chamada_publica(pregao, "docx")}"'

    return response


@login_required
def gerar_resultado_chamada_publica_pdf(request, pregao_id):
    pregao = get_object_or_404(
        chamadas_permitidas_resultado(request, Pregao.objects.filter(tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA)),
        id=pregao_id,
    )

    libreoffice = encontrar_libreoffice()

    if not libreoffice:
        messages.error(
            request,
            "LibreOffice não encontrado. Instale o LibreOffice ou verifique se o comando libreoffice/soffice está disponível no PATH.",
        )
        return redirect(f"{reverse('documentos:resultado_chamada_publica')}?pregao={pregao.id}")

    documento = montar_documento_resultado_final_chamada_publica(pregao)

    nome_docx = nome_arquivo_resultado_chamada_publica(pregao, "docx")
    nome_pdf = nome_arquivo_resultado_chamada_publica(pregao, "pdf")
    nome_base = nome_docx.replace(".docx", "")

    with tempfile.TemporaryDirectory() as pasta_temp:
        pasta_temp_path = Path(pasta_temp)

        caminho_docx = pasta_temp_path / nome_docx
        caminho_pdf = pasta_temp_path / nome_pdf

        documento.save(caminho_docx)

        comando = [
            libreoffice,
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            str(pasta_temp_path),
            str(caminho_docx),
        ]

        try:
            resultado = subprocess.run(
                comando,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                timeout=60,
            )
        except subprocess.TimeoutExpired:
            messages.error(
                request,
                "O LibreOffice demorou muito para converter o Resultado Final em PDF.",
            )
            return redirect(f"{reverse('documentos:resultado_chamada_publica')}?pregao={pregao.id}")

        if resultado.returncode != 0:
            messages.error(
                request,
                f"Erro ao converter Resultado Final para PDF pelo LibreOffice: {resultado.stderr or resultado.stdout}",
            )
            return redirect(f"{reverse('documentos:resultado_chamada_publica')}?pregao={pregao.id}")

        if not caminho_pdf.exists():
            arquivos_pdf = list(pasta_temp_path.glob("*.pdf"))

            if arquivos_pdf:
                caminho_pdf = arquivos_pdf[0]
            else:
                messages.error(
                    request,
                    "O LibreOffice não gerou o arquivo PDF esperado.",
                )
                return redirect(f"{reverse('documentos:resultado_chamada_publica')}?pregao={pregao.id}")

        pdf_bytes = caminho_pdf.read_bytes()

    response = HttpResponse(
        pdf_bytes,
        content_type="application/pdf",
    )
    response["Content-Disposition"] = f'attachment; filename="{nome_base}.pdf"'

    return response



# ============================================================
# CHAMADA PÚBLICA - DOCUMENTOS COMPLEMENTARES DO RESULTADO
# Certidão de Regularidade, Despacho de Homologação,
# Extrato de Homologação e Extrato de Contrato consolidado por certame.
# ============================================================


def _chamada_caminho_modelo(nome_arquivo):
    return Path(settings.BASE_DIR) / "templates" / "documentos" / nome_arquivo


def _chamada_texto_municipios(pregao):
    municipios = list(pregao.municipios.all().order_by("nome"))

    if not municipios:
        raise ValueError("Esta Chamada Pública não possui municípios vinculados.")

    nomes = [
        f"{municipio.nome}/{municipio.uf}" if municipio.uf else municipio.nome
        for municipio in municipios
    ]

    if len(nomes) == 1:
        return nomes[0]

    if len(nomes) == 2:
        return f"{nomes[0]} e {nomes[1]}"

    return ", ".join(nomes[:-1]) + f" e {nomes[-1]}"


def _chamada_substituir_documento_preservando_runs(documento, substituicoes):
    """
    Substitui textos inclusive quando o Word dividiu o marcador entre vários
    runs, reaproveitando a função já usada nos documentos de homologação.
    """
    def processar_paragrafo(paragrafo):
        for chave, valor in substituicoes.items():
            valor_texto = str(valor or "")

            # Evita loop quando o valor final é exatamente igual ao texto-base
            # (por exemplo, SINOP/MT/2026 em uma Chamada do próprio ano 2026).
            if valor_texto == chave:
                continue

            while chave in paragrafo.text:
                if not _homologacao_substituir_preservando_runs(
                    paragrafo,
                    chave,
                    valor_texto,
                ):
                    break

    for paragrafo in documento.paragraphs:
        processar_paragrafo(paragrafo)

    for tabela in documento.tables:
        for linha in tabela.rows:
            for celula in linha.cells:
                for paragrafo in celula.paragraphs:
                    processar_paragrafo(paragrafo)

    for secao in documento.sections:
        for paragrafo in secao.header.paragraphs:
            processar_paragrafo(paragrafo)
        for paragrafo in secao.footer.paragraphs:
            processar_paragrafo(paragrafo)


def _chamada_definir_texto_paragrafo_preservando_primeiro_run(paragrafo, texto):
    texto = str(texto or "")

    if paragrafo.runs:
        paragrafo.runs[0].text = texto
        for run in paragrafo.runs[1:]:
            run.text = ""
    else:
        paragrafo.add_run(texto)


def _chamada_normalizar_cor_preta(documento):
    """Remove a cor vermelha usada nos marcadores dos modelos oficiais."""
    def normalizar_paragrafo(paragrafo):
        for run in paragrafo.runs:
            run.font.color.rgb = RGBColor(0, 0, 0)
            run.font.highlight_color = None

    for paragrafo in documento.paragraphs:
        normalizar_paragrafo(paragrafo)

    for tabela in documento.tables:
        for linha in tabela.rows:
            for celula in linha.cells:
                for paragrafo in celula.paragraphs:
                    normalizar_paragrafo(paragrafo)

    for secao in documento.sections:
        for paragrafo in secao.header.paragraphs:
            normalizar_paragrafo(paragrafo)
        for paragrafo in secao.footer.paragraphs:
            normalizar_paragrafo(paragrafo)


def _chamada_encontrar_campos_pendentes(documento):
    padroes = [
        re.compile(r"\[[^\[\]]+\]"),
        re.compile(r"\{\{[^{}]+\}\}"),
    ]
    pendentes = set()

    def verificar(texto):
        for padrao in padroes:
            for item in padrao.findall(texto or ""):
                pendentes.add(item)

    for paragrafo in documento.paragraphs:
        verificar(paragrafo.text)

    for tabela in documento.tables:
        for linha in tabela.rows:
            for celula in linha.cells:
                for paragrafo in celula.paragraphs:
                    verificar(paragrafo.text)

    for secao in documento.sections:
        for paragrafo in secao.header.paragraphs:
            verificar(paragrafo.text)
        for paragrafo in secao.footer.paragraphs:
            verificar(paragrafo.text)

    return sorted(pendentes)


def _chamada_validar_modelo_sem_campos(documento, nome_documento):
    pendentes = _chamada_encontrar_campos_pendentes(documento)

    if pendentes:
        raise ValueError(
            f"O {nome_documento} ainda possui campos não preenchidos: "
            + ", ".join(pendentes)
            + "."
        )


def _chamada_redirect_resultado(pregao):
    return f"{reverse('documentos:resultado_chamada_publica')}?pregao={pregao.id}"


def _chamada_get_certame_documento(request, pregao_id):
    pregao = get_object_or_404(
        Pregao,
        id=pregao_id,
        tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA,
    )

    if not usuario_pode_acessar_pregao_documentos(request, pregao):
        return None

    return pregao


# ------------------------------------------------------------
# CERTIDÃO DE REGULARIDADE DA CHAMADA PÚBLICA
# ------------------------------------------------------------


def montar_certidao_regularidade_chamada_publica_word(pregao):
    caminho_modelo = _chamada_caminho_modelo(
        "modelo_certidao_regularidade_chamada_publica.docx"
    )

    if not caminho_modelo.exists():
        raise FileNotFoundError(
            "Modelo da Certidão de Regularidade da Chamada Pública não encontrado. "
            f"Salve o arquivo em {caminho_modelo}."
        )

    nome_pregoeiro = (pregao.nome_pregoeiro or "").strip()
    cpf_pregoeiro = (pregao.cpf_pregoeiro or "").strip()

    if not nome_pregoeiro or not cpf_pregoeiro:
        raise ValueError(
            "Cadastre Nome e CPF do Pregoeiro neste certame antes de gerar "
            "a Certidão de Regularidade."
        )

    municipios = list(pregao.municipios.all().order_by("nome"))
    texto_municipios = _chamada_texto_municipios(pregao)
    documento = Document(caminho_modelo)

    for paragrafo in documento.paragraphs:
        if "[Nº DA CHAMADA]" in paragrafo.text:
            if len(municipios) == 1:
                texto_titulo = (
                    f"CERTIDÃO DE REGULARIDADE {pregao.numero}/{pregao.ano} "
                    f"DO MUNICÍPIO DE {texto_municipios}"
                )
            else:
                texto_titulo = (
                    f"CERTIDÃO DE REGULARIDADE {pregao.numero}/{pregao.ano} "
                    f"DOS MUNICÍPIOS DE {texto_municipios}"
                )

            _chamada_definir_texto_paragrafo_preservando_primeiro_run(
                paragrafo,
                texto_titulo,
            )
            break

    # A Certidão é emitida pela Câmara de Negócios de Sinop; por isso a linha
    # de local/data usa Sinop/MT, independentemente da quantidade de municípios.
    data_emissao = timezone.localdate()

    substituicoes = {
        "[MUNICÍPIO CHAMADA]/MT – [DATA POR EXTENSO].":
            f"Sinop/MT – {data_por_extenso(data_emissao)}.",
        "[MUNICÍPIO CHAMADA] /MT": texto_municipios,
        "[MUNICÍPIO CHAMADA]/MT": texto_municipios,
        "[MUNICÍPIO CHAMADA]": texto_municipios,
        "[NOME DO PREGOEIRO]": nome_pregoeiro,
        "[CPF DO PREGOEIRO]": cpf_pregoeiro,
    }

    _chamada_substituir_documento_preservando_runs(
        documento,
        substituicoes,
    )
    _chamada_normalizar_cor_preta(documento)
    _chamada_validar_modelo_sem_campos(
        documento,
        "Certidão de Regularidade da Chamada Pública",
    )
    return documento


def _chamada_nome_certidao_regularidade(pregao):
    return f"Certidao_Regularidade_Chamada_Publica_{pregao.numero}_{pregao.ano}"


@login_required
def gerar_certidao_regularidade_chamada_publica_word(request, pregao_id):
    pregao = _chamada_get_certame_documento(request, pregao_id)
    if pregao is None:
        return redirect("documentos:resultado_chamada_publica")

    try:
        documento = montar_certidao_regularidade_chamada_publica_word(pregao)
        return resposta_download_docx(
            documento,
            _chamada_nome_certidao_regularidade(pregao),
        )
    except Exception as erro:
        logger.exception(
            "Erro ao gerar Certidão de Regularidade da Chamada Pública - %s",
            pregao_id,
        )
        messages.error(request, f"Não foi possível gerar a Certidão de Regularidade: {erro}")
        return redirect(_chamada_redirect_resultado(pregao))


@login_required
def gerar_certidao_regularidade_chamada_publica_pdf(request, pregao_id):
    pregao = _chamada_get_certame_documento(request, pregao_id)
    if pregao is None:
        return redirect("documentos:resultado_chamada_publica")

    try:
        documento = montar_certidao_regularidade_chamada_publica_word(pregao)
        return resposta_download_pdf(
            documento,
            _chamada_nome_certidao_regularidade(pregao),
        )
    except Exception as erro:
        logger.exception(
            "Erro ao gerar Certidão de Regularidade PDF da Chamada Pública - %s",
            pregao_id,
        )
        messages.error(request, f"Não foi possível gerar a Certidão de Regularidade em PDF: {erro}")
        return redirect(_chamada_redirect_resultado(pregao))


# ------------------------------------------------------------
# DESPACHO DE HOMOLOGAÇÃO DA CHAMADA PÚBLICA
# ------------------------------------------------------------


def _chamada_inserir_fornecedores_despacho_homologacao(documento, fornecedores):
    """Replica a linha numerada do modelo uma vez para cada fornecedor."""
    if not fornecedores:
        raise ValueError(
            "Não existem fornecedores adjudicados registrados nesta Chamada Pública."
        )

    paragrafos_base = [
        paragrafo
        for paragrafo in documento.paragraphs
        if "[NOME DO FORNECEDOR]" in paragrafo.text
    ]
    if len(paragrafos_base) != 1:
        raise ValueError(
            "O modelo do Despacho de Homologação deve conter uma única "
            "linha-base de fornecedor."
        )

    paragrafo_base = paragrafos_base[0]
    # Copia a linha original antes de preencher: conserva os estilos, o
    # recuo e a numeração automática já configurada no Word.
    elemento_base = deepcopy(paragrafo_base._p)
    anterior = paragrafo_base

    for indice, item in enumerate(fornecedores):
        fornecedor = item["fornecedor"]
        nome = (fornecedor.razao_social or "").strip()
        cpf_cnpj = (_fornecedor_cpf_cnpj_chamada(fornecedor) or "").strip()
        if not nome or not cpf_cnpj:
            raise ValueError(
                f"Confira o nome e o CPF/CNPJ do fornecedor {nome or fornecedor.id} "
                "antes de gerar o Despacho de Homologação."
            )

        if indice == 0:
            paragrafo = paragrafo_base
        else:
            elemento = deepcopy(elemento_base)
            # O Word exige identificadores de parágrafo distintos.
            elemento.attrib.pop(qn("w14:paraId"), None)
            elemento.attrib.pop(qn("w14:textId"), None)
            anterior._p.addnext(elemento)
            paragrafo = Paragraph(elemento, paragrafo_base._parent)

        valor_total = item["valor_total"] or Decimal("0.00")
        substituicoes = {
            "[NOME DO FORNECEDOR]": nome,
            "[CNPJ/CPF DO FORNECEDOR]": cpf_cnpj,
            "R$[VALOR TORAL DO FORNECEDOR]": formatar_moeda_br(valor_total),
            "[Valor Por Extenso]": valor_por_extenso(valor_total),
        }
        for chave, valor in substituicoes.items():
            if not _homologacao_substituir_preservando_runs(paragrafo, chave, valor):
                raise ValueError(
                    f"O modelo do Despacho de Homologação não contém o campo {chave}."
                )

        paragrafo.paragraph_format.keep_together = True
        anterior = paragrafo


def montar_despacho_homologacao_chamada_publica_word(pregao):
    caminho_modelo = _chamada_caminho_modelo(
        "modelo_despacho_homologacao_chamada_publica.docx"
    )

    if not caminho_modelo.exists():
        raise FileNotFoundError(
            "Modelo do Despacho de Homologação da Chamada Pública não encontrado. "
            f"Salve o arquivo em {caminho_modelo}."
        )

    nome_ordenador = (pregao.nome_ordenador_despesas or "").strip()
    cpf_ordenador = (pregao.cpf_ordenador_despesas or "").strip()

    if not nome_ordenador or not cpf_ordenador:
        raise ValueError(
            "Cadastre Nome e CPF do Ordenador de Despesas neste certame antes "
            "de gerar o Despacho de Homologação."
        )

    if not pregao.data_pregao:
        raise ValueError(
            "Cadastre a data da Chamada Pública antes de gerar o Despacho de Homologação."
        )

    # A mesma base utilizada no Extrato de Homologação: somente adjudicações
    # registradas da própria Chamada Pública, agrupadas por fornecedor.
    dados = _chamada_dados_homologacao(pregao)

    municipios = list(pregao.municipios.all().order_by("nome"))
    texto_municipios = _chamada_texto_municipios(pregao)

    trecho_atendimento = (
        f"ao município de {texto_municipios}"
        if len(municipios) == 1
        else f"aos municípios de {texto_municipios}"
    )

    documento = Document(caminho_modelo)

    _chamada_inserir_fornecedores_despacho_homologacao(
        documento,
        dados["fornecedores"],
    )

    substituicoes = {
        "[N° DA CHAMADA]": str(pregao.numero or ""),
        "[N° da Chamada]": str(pregao.numero or ""),
        "[ANO DA CHAMADA]": str(pregao.ano or ""),
        "ao município de [Municípios da Chamada]/MT": trecho_atendimento,
        "[Municípios da Chamada]/MT": texto_municipios,
        "[Municípios da Chamada]": texto_municipios,
        "Fornecedores: nome dos fornecedores contendo CNPJ ou CPF;": "Fornecedores:",
        "R$[VALOR TORAL DA CHAMADA]": formatar_moeda_br(dados["valor_total"]),
        "[VALOR TORAL DA CHAMADA POR EXTENSO]": valor_por_extenso(dados["valor_total"]),
        "[Data do Certame por extenso]": data_por_extenso(pregao.data_pregao),
        "[Nome do Ordenador de Despesas]": nome_ordenador,
        "[CPF DO ORDENADOR DE DESPESAS]": cpf_ordenador,
    }

    # Mantém o cabeçalho da lista junto ao primeiro fornecedor e evita
    # separar a data do bloco de assinatura quando houver várias páginas.
    bloco_assinatura = False
    for paragrafo in documento.paragraphs:
        if paragrafo.text.startswith("Fornecedores:"):
            paragrafo.paragraph_format.keep_with_next = True
        if paragrafo.text.startswith("VALOR TOTAL:"):
            paragrafo.paragraph_format.keep_together = True
        if "[Data do Certame por extenso]" in paragrafo.text:
            bloco_assinatura = True
        if bloco_assinatura:
            paragrafo.paragraph_format.keep_together = True
            if paragrafo.text.strip().casefold() == "ordenador de despesas":
                bloco_assinatura = False
            else:
                paragrafo.paragraph_format.keep_with_next = True

    _chamada_substituir_documento_preservando_runs(
        documento,
        substituicoes,
    )
    _chamada_normalizar_cor_preta(documento)
    _chamada_validar_modelo_sem_campos(
        documento,
        "Despacho de Homologação da Chamada Pública",
    )
    return documento


def _chamada_nome_despacho_homologacao(pregao):
    return f"Despacho_Homologacao_Chamada_Publica_{pregao.numero}_{pregao.ano}"


@login_required
def gerar_despacho_homologacao_chamada_publica_word(request, pregao_id):
    pregao = _chamada_get_certame_documento(request, pregao_id)
    if pregao is None:
        return redirect("documentos:resultado_chamada_publica")

    try:
        documento = montar_despacho_homologacao_chamada_publica_word(pregao)
        return resposta_download_docx(
            documento,
            _chamada_nome_despacho_homologacao(pregao),
        )
    except Exception as erro:
        logger.exception(
            "Erro ao gerar Despacho de Homologação da Chamada Pública - %s",
            pregao_id,
        )
        messages.error(request, f"Não foi possível gerar o Despacho de Homologação: {erro}")
        return redirect(_chamada_redirect_resultado(pregao))


@login_required
def gerar_despacho_homologacao_chamada_publica_pdf(request, pregao_id):
    pregao = _chamada_get_certame_documento(request, pregao_id)
    if pregao is None:
        return redirect("documentos:resultado_chamada_publica")

    try:
        documento = montar_despacho_homologacao_chamada_publica_word(pregao)
        return resposta_download_pdf(
            documento,
            _chamada_nome_despacho_homologacao(pregao),
        )
    except Exception as erro:
        logger.exception(
            "Erro ao gerar Despacho de Homologação PDF da Chamada Pública - %s",
            pregao_id,
        )
        messages.error(request, f"Não foi possível gerar o Despacho de Homologação em PDF: {erro}")
        return redirect(_chamada_redirect_resultado(pregao))


# ------------------------------------------------------------
# EXTRATO DE HOMOLOGAÇÃO DA CHAMADA PÚBLICA
# ------------------------------------------------------------


def _chamada_dados_homologacao(pregao):
    resultados = (
        ResultadoChamadaPublicaItem.objects.filter(
            pregao=pregao,
            status=ResultadoChamadaPublicaItem.STATUS_REGISTRADO,
        )
        .select_related("fornecedor")
        .order_by("fornecedor__razao_social", "id")
    )

    fornecedores = {}
    valor_total = Decimal("0.00")

    for resultado in resultados:
        if not resultado.fornecedor:
            continue

        valor = resultado.valor_total or Decimal("0.00")
        fornecedor = resultado.fornecedor
        valor_total += valor

        if fornecedor.id not in fornecedores:
            fornecedores[fornecedor.id] = {
                "fornecedor": fornecedor,
                "valor_total": Decimal("0.00"),
            }

        fornecedores[fornecedor.id]["valor_total"] += valor

    lista = sorted(
        fornecedores.values(),
        key=lambda item: (item["fornecedor"].razao_social or "").casefold(),
    )

    if not lista:
        raise ValueError(
            "Não existem fornecedores adjudicados registrados nesta Chamada Pública."
        )

    return {
        "fornecedores": lista,
        "valor_total": valor_total,
    }


def _chamada_inserir_fornecedores_extrato_homologacao(documento, fornecedores):
    """Preenche separadamente as duas listas numeradas do modelo de extrato."""
    paragrafos_resumo = []
    paragrafos_detalhe = []
    for paragrafo in documento.paragraphs:
        if "[NOME DO FORNECEDOR]" not in paragrafo.text:
            continue
        if "[CNPJ DO FORNECEDOR]" in paragrafo.text:
            paragrafos_detalhe.append(paragrafo)
        else:
            paragrafos_resumo.append(paragrafo)

    if len(paragrafos_resumo) != 1 or len(paragrafos_detalhe) != 1:
        raise ValueError(
            "O modelo do Extrato de Homologação deve conter uma linha-base "
            "na lista de vencedores e uma na lista detalhada de fornecedores."
        )

    if not fornecedores:
        raise ValueError(
            "Não existem fornecedores adjudicados registrados nesta Chamada Pública."
        )

    # Cada lista conserva sua numeração nativa, estilos e recuos. A segunda
    # lista reinicia sua própria numeração, conforme o modelo oficial.
    for paragrafo_base, detalhado in (
        (paragrafos_resumo[0], False),
        (paragrafos_detalhe[0], True),
    ):
        elemento_base = deepcopy(paragrafo_base._p)
        anterior = paragrafo_base

        for indice, item in enumerate(fornecedores):
            fornecedor = item["fornecedor"]
            nome = (fornecedor.razao_social or "").strip()
            cpf_cnpj = (_fornecedor_cpf_cnpj_chamada(fornecedor) or "").strip()
            if not nome or not cpf_cnpj:
                raise ValueError(
                    f"Confira o nome e o CPF/CNPJ do fornecedor {nome or fornecedor.id} "
                    "antes de gerar o Extrato de Homologação."
                )

            if indice == 0:
                paragrafo = paragrafo_base
            else:
                elemento = deepcopy(elemento_base)
                elemento.attrib.pop(qn("w14:paraId"), None)
                elemento.attrib.pop(qn("w14:textId"), None)
                anterior._p.addnext(elemento)
                paragrafo = Paragraph(elemento, paragrafo_base._parent)

            valor_total = item["valor_total"] or Decimal("0.00")
            substituicoes = {
                "[NOME DO FORNECEDOR]": nome,
                "[VALOR TOTAL ADJUDICADO]": _extrato_valor_sem_cifrao(valor_total),
            }
            if detalhado:
                tipo_documento = (
                    "CPF"
                    if len(re.sub(r"\D", "", cpf_cnpj)) == 11
                    or getattr(fornecedor, "tipo_fornecedor_chamada", "")
                    == getattr(Fornecedor, "TIPO_INDIVIDUAL", "individual")
                    else "CNPJ"
                )
                substituicoes.update({
                    "CNPJ: [CNPJ DO FORNECEDOR]": f"{tipo_documento}: {cpf_cnpj}",
                    "[VALOR TOTAL POR EXTENDO]": valor_por_extenso(valor_total),
                })

            for chave, valor in substituicoes.items():
                if not _homologacao_substituir_preservando_runs(paragrafo, chave, valor):
                    raise ValueError(
                        f"O modelo do Extrato de Homologação não contém o campo {chave}."
                    )

            paragrafo.paragraph_format.keep_together = True
            anterior = paragrafo

    # O último item da lista detalhada é a âncora do bloco de fechamento.
    return anterior


def montar_extrato_homologacao_chamada_publica_word(pregao):
    caminho_modelo = _chamada_caminho_modelo(
        "modelo_extrato_homologacao_chamada_publica.docx"
    )

    if not caminho_modelo.exists():
        raise FileNotFoundError(
            "Modelo do Extrato de Homologação da Chamada Pública não encontrado. "
            f"Salve o arquivo em {caminho_modelo}."
        )

    nome_ordenador = (pregao.nome_ordenador_despesas or "").strip()
    cpf_ordenador = (pregao.cpf_ordenador_despesas or "").strip()

    # O novo modelo não utiliza o RG; a matrícula é o texto fixo do modelo.
    if not nome_ordenador or not cpf_ordenador:
        raise ValueError(
            "Cadastre Nome e CPF do Ordenador de Despesas neste certame "
            "antes de gerar o Extrato de Homologação."
        )

    if not pregao.data_pregao:
        raise ValueError(
            "Cadastre a data da Chamada Pública antes de gerar o Extrato de Homologação."
        )

    dados = _chamada_dados_homologacao(pregao)
    municipios = list(pregao.municipios.all().order_by("nome"))
    texto_municipios = _chamada_texto_municipios(pregao)

    documento = Document(caminho_modelo)

    ultimo_detalhe = _chamada_inserir_fornecedores_extrato_homologacao(
        documento,
        dados["fornecedores"],
    )

    substituicoes = {
        "[N° DA CHAMADA]": str(pregao.numero or ""),
        "[ANO DA CHAMADA]": str(pregao.ano or ""),
        "[Municípios da Chamada]/MT": texto_municipios,
        "[NOME ORDENADOR DESPESAS]": nome_ordenador,
        "[VALOR TOTAL FORNECEDORES]": _extrato_valor_sem_cifrao(dados["valor_total"]),
        "[VALOR TOTAL FORNECEDORES POR EXTENDO]": valor_por_extenso(dados["valor_total"]),
        "[CPF ORDENADOR DESPESAS]": cpf_ordenador,
        "[Data da Chamada por Extenso]": data_por_extenso(pregao.data_pregao),
    }
    if len(municipios) > 1:
        substituicoes["para atendimento ao município de"] = "para atendimento aos municípios de"

    # Mantém os títulos das listas junto aos primeiros registros e a data
    # e o total junto à assinatura e ao último item, sem limite de fornecedores.
    bloco_assinatura = False
    for paragrafo in documento.paragraphs:
        texto = paragrafo.text.strip()
        if texto == "Foram declarados vencedores os seguintes fornecedores:" or texto == "Fornecedores:":
            paragrafo.paragraph_format.keep_with_next = True
        if texto.startswith("Valor Total:"):
            paragrafo.paragraph_format.keep_together = True
        if paragrafo._p is ultimo_detalhe._p:
            bloco_assinatura = True
        if bloco_assinatura:
            paragrafo.paragraph_format.keep_together = True
            if texto.casefold() == "ordenador de despesas":
                bloco_assinatura = False
            else:
                paragrafo.paragraph_format.keep_with_next = True

    _chamada_substituir_documento_preservando_runs(documento, substituicoes)
    _chamada_normalizar_cor_preta(documento)
    _chamada_validar_modelo_sem_campos(
        documento,
        "Extrato de Homologação da Chamada Pública",
    )
    return documento


def _chamada_nome_extrato_homologacao(pregao):
    return f"Extrato_Homologacao_Chamada_Publica_{pregao.numero}_{pregao.ano}"


@login_required
def gerar_extrato_homologacao_chamada_publica_word(request, pregao_id):
    pregao = _chamada_get_certame_documento(request, pregao_id)
    if pregao is None:
        return redirect("documentos:resultado_chamada_publica")

    try:
        documento = montar_extrato_homologacao_chamada_publica_word(pregao)
        return resposta_download_docx(
            documento,
            _chamada_nome_extrato_homologacao(pregao),
        )
    except Exception as erro:
        logger.exception(
            "Erro ao gerar Extrato de Homologação da Chamada Pública - %s",
            pregao_id,
        )
        messages.error(request, f"Não foi possível gerar o Extrato de Homologação: {erro}")
        return redirect(_chamada_redirect_resultado(pregao))


@login_required
def gerar_extrato_homologacao_chamada_publica_pdf(request, pregao_id):
    pregao = _chamada_get_certame_documento(request, pregao_id)
    if pregao is None:
        return redirect("documentos:resultado_chamada_publica")

    try:
        documento = montar_extrato_homologacao_chamada_publica_word(pregao)
        return resposta_download_pdf(
            documento,
            _chamada_nome_extrato_homologacao(pregao),
        )
    except Exception as erro:
        logger.exception(
            "Erro ao gerar Extrato de Homologação PDF da Chamada Pública - %s",
            pregao_id,
        )
        messages.error(request, f"Não foi possível gerar o Extrato de Homologação em PDF: {erro}")
        return redirect(_chamada_redirect_resultado(pregao))


# ------------------------------------------------------------
# EXTRATO DE CONTRATO DA CHAMADA PÚBLICA - UM DOCUMENTO POR CERTAME
# ------------------------------------------------------------


def _chamada_fornecedor_documento_rotulo(fornecedor):
    cnpj = (getattr(fornecedor, "cnpj", "") or "").strip()
    cpf = (
        getattr(fornecedor, "cpf_fornecedor_individual", "")
        or getattr(fornecedor, "cpf", "")
        or ""
    ).strip()

    if cnpj:
        return "CNPJ", cnpj

    return "CPF", cpf


def _chamada_extrato_inserir_blocos_escolas(documento, escolas):
    paragrafo_contratante = _extrato_encontrar_paragrafo(
        documento,
        lambda texto: "[NOME DA ESCOLA]" in texto,
    )
    paragrafo_contratadas = _extrato_encontrar_paragrafo(
        documento,
        lambda texto: texto.strip().startswith("Contratadas"),
    )
    paragrafo_fornecedor = _extrato_encontrar_paragrafo(
        documento,
        lambda texto: (
            "[NOME DO FORNECEDOR]" in texto
            and "[VALOR TOTAL CONTRATOS]" in texto
        ),
    )

    if not paragrafo_contratante or not paragrafo_contratadas or not paragrafo_fornecedor:
        raise ValueError(
            "O modelo do Extrato de Contrato da Chamada Pública não possui "
            "o bloco Contratante/Contratadas esperado."
        )

    paragrafos = documento.paragraphs
    indice_fornecedor = next(
        indice
        for indice, paragrafo in enumerate(paragrafos)
        if paragrafo._p is paragrafo_fornecedor._p
    )
    paragrafo_espaco = (
        paragrafos[indice_fornecedor + 1]
        if indice_fornecedor + 1 < len(paragrafos)
        else None
    )

    modelo_contratante = deepcopy(paragrafo_contratante._p)
    modelo_contratadas = deepcopy(paragrafo_contratadas._p)
    modelo_fornecedor = deepcopy(paragrafo_fornecedor._p)
    modelo_espaco = deepcopy(paragrafo_espaco._p) if paragrafo_espaco else None
    ancora = paragrafo_contratante._p

    for grupo in escolas:
        escola = grupo["escola"]

        elemento = deepcopy(modelo_contratante)
        ancora.addprevious(elemento)
        paragrafo = Paragraph(elemento, paragrafo_contratante._parent)
        _homologacao_substituir_preservando_runs(
            paragrafo,
            "[NOME DA ESCOLA]",
            escola.nome_escola or "",
        )

        elemento = deepcopy(modelo_contratadas)
        ancora.addprevious(elemento)

        for indice, item_fornecedor in enumerate(grupo["fornecedores"]):
            fornecedor = item_fornecedor["fornecedor"]
            valor_total = item_fornecedor["valor_total"]

            elemento = deepcopy(modelo_fornecedor)
            ancora.addprevious(elemento)
            paragrafo = Paragraph(elemento, paragrafo_fornecedor._parent)
            _extrato_remover_numeracao_paragrafo(paragrafo)

            texto = (
                f"{_extrato_rotulo_lista(indice)}) "
                f"{fornecedor.razao_social}, {formatar_moeda_br(valor_total)};"
            )
            _chamada_definir_texto_paragrafo_preservando_primeiro_run(
                paragrafo,
                texto,
            )

        if modelo_espaco is not None:
            ancora.addprevious(deepcopy(modelo_espaco))

    _extrato_remover_paragrafo(paragrafo_contratante)
    _extrato_remover_paragrafo(paragrafo_contratadas)
    _extrato_remover_paragrafo(paragrafo_fornecedor)

    if paragrafo_espaco is not None:
        _extrato_remover_paragrafo(paragrafo_espaco)


def _chamada_extrato_inserir_fornecedores_consolidados(documento, fornecedores):
    paragrafo_modelo = _extrato_encontrar_paragrafo(
        documento,
        lambda texto: "[VALOR TOTAL DO FORNECEDOR]" in texto,
    )

    if not paragrafo_modelo:
        raise ValueError(
            "O modelo do Extrato de Contrato da Chamada Pública não possui "
            "a linha consolidada de fornecedores esperada."
        )

    modelo_xml = deepcopy(paragrafo_modelo._p)
    ancora = paragrafo_modelo._p

    for indice, item_fornecedor in enumerate(fornecedores):
        fornecedor = item_fornecedor["fornecedor"]
        valor_total = item_fornecedor["valor_total"]
        rotulo_documento, numero_documento = _chamada_fornecedor_documento_rotulo(
            fornecedor
        )

        elemento = deepcopy(modelo_xml)
        ancora.addprevious(elemento)
        paragrafo = Paragraph(elemento, paragrafo_modelo._parent)
        _extrato_remover_numeracao_paragrafo(paragrafo)

        # Mantém o mesmo padrão visual utilizado no Extrato do Pregão Presencial:
        # rótulo em negrito, dados do fornecedor normais e valor em negrito.
        for run in paragrafo.runs:
            run.text = ""

        if not paragrafo.runs:
            paragrafo.add_run()

        run = paragrafo.runs[0]
        run.text = f"{_extrato_rotulo_lista(indice)}) Fornecedor – "
        run.font.name = "Times New Roman"
        run.font.size = Pt(12)
        run.bold = True

        run = paragrafo.add_run(
            f"{fornecedor.razao_social}, {rotulo_documento}: {numero_documento}, "
            f"Valor Total "
        )
        run.font.name = "Times New Roman"
        run.font.size = Pt(12)

        run = paragrafo.add_run(formatar_moeda_br(valor_total))
        run.font.name = "Times New Roman"
        run.font.size = Pt(12)
        run.bold = True

        run = paragrafo.add_run(
            f" ({valor_por_extenso(valor_total)})."
        )
        run.font.name = "Times New Roman"
        run.font.size = Pt(12)

    _extrato_remover_paragrafo(paragrafo_modelo)


def montar_extrato_contrato_chamada_publica_word(pregao):
    caminho_modelo = _chamada_caminho_modelo(
        "modelo_extrato_contrato_chamada_publica.docx"
    )

    if not caminho_modelo.exists():
        raise FileNotFoundError(
            "Modelo do Extrato de Contrato da Chamada Pública não encontrado. "
            f"Salve o arquivo em {caminho_modelo}."
        )

    # Também valida a existência de pelo menos um município vinculado.
    _extrato_municipios_certame(pregao)

    nome_ordenador = (pregao.nome_ordenador_despesas or "").strip()
    cpf_ordenador = (pregao.cpf_ordenador_despesas or "").strip()

    if not nome_ordenador or not cpf_ordenador:
        raise ValueError(
            "Cadastre Nome e CPF do Ordenador de Despesas neste certame antes "
            "de gerar o Extrato de Contrato."
        )

    dados = _extrato_agrupar_dados(pregao)
    documento = Document(caminho_modelo)

    _chamada_extrato_inserir_blocos_escolas(
        documento,
        dados["escolas"],
    )
    _chamada_extrato_inserir_fornecedores_consolidados(
        documento,
        dados["fornecedores"],
    )

    numero_processo = (pregao.numero_processo or "").strip()
    texto_processo = (
        f"Processo administrativo nº {numero_processo}"
        if numero_processo
        else ""
    )

    substituicoes = {
        "[N° DA CHAMADA]": str(pregao.numero or ""),
        "[ANO DA CHAMADA]": str(pregao.ano or ""),
        "[ABRANGÊNCIA DA CHAMADA]": _extrato_abrangencia_municipios_certame(pregao),
        "[N° DO PROCESSO]": texto_processo,
        "[VALOR TOTAL CONTRATOS]": _extrato_valor_sem_cifrao(
            dados["valor_total_geral"]
        ),
        "[Nome do Ordenador de Despesas]": nome_ordenador,
        "[CPF DO ORDENADOR DE DESPESAS]": cpf_ordenador,
        "[Data do Certame por extenso]":
            data_por_extenso(pregao.data_pregao) if pregao.data_pregao else "",
    }

    _chamada_substituir_documento_preservando_runs(documento, substituicoes)
    _chamada_normalizar_cor_preta(documento)
    _chamada_validar_modelo_sem_campos(
        documento,
        "Extrato de Contrato da Chamada Pública",
    )
    return documento


def _chamada_nome_extrato_contrato(pregao):
    return f"Extrato_Contrato_Chamada_Publica_{pregao.numero}_{pregao.ano}"


@login_required
def gerar_extrato_contrato_chamada_publica_word(request, pregao_id, municipio_id=None):
    pregao = _chamada_get_certame_documento(request, pregao_id)
    if pregao is None:
        return redirect("documentos:resultado_chamada_publica")

    try:
        documento = montar_extrato_contrato_chamada_publica_word(pregao)
        return resposta_download_docx(
            documento,
            _chamada_nome_extrato_contrato(pregao),
        )
    except Exception as erro:
        logger.exception(
            "Erro ao gerar Extrato de Contrato da Chamada Pública - certame %s",
            pregao_id,
        )
        messages.error(request, f"Não foi possível gerar o Extrato de Contrato: {erro}")
        return redirect(_chamada_redirect_resultado(pregao))


@login_required
def gerar_extrato_contrato_chamada_publica_pdf(request, pregao_id, municipio_id=None):
    pregao = _chamada_get_certame_documento(request, pregao_id)
    if pregao is None:
        return redirect("documentos:resultado_chamada_publica")

    try:
        documento = montar_extrato_contrato_chamada_publica_word(pregao)
        return resposta_download_pdf(
            documento,
            _chamada_nome_extrato_contrato(pregao),
        )
    except Exception as erro:
        logger.exception(
            "Erro ao gerar Extrato de Contrato PDF da Chamada Pública - certame %s",
            pregao_id,
        )
        messages.error(request, f"Não foi possível gerar o Extrato de Contrato em PDF: {erro}")
        return redirect(_chamada_redirect_resultado(pregao))


# ============================================================
# RELATÓRIOS GERENCIAIS
# ============================================================

def relatorios_usuario_eh_consulta_escola(request):
    return usuario_eh_consulta_escola(request)


def relatorios_escola_vinculada_usuario(request):
    return escola_vinculada_usuario(request)


def relatorios_certames_permitidos(request):
    certames = Pregao.objects.all().prefetch_related("municipios").order_by("-ano", "-numero")

    if relatorios_usuario_eh_consulta_escola(request):
        escola = relatorios_escola_vinculada_usuario(request)

        if not escola:
            return certames.none()

        certames = certames.filter(
            models.Q(quantitativos_escola__escola=escola)
            | models.Q(contratos_gerados__escola=escola)
        ).distinct()

    return certames


def relatorios_certame_permitido_ou_404(request, pregao_id):
    return get_object_or_404(
        relatorios_certames_permitidos(request),
        id=pregao_id,
    )


def relatorios_escolas_permitidas_por_certame(request, pregao):
    if relatorios_usuario_eh_consulta_escola(request):
        escola = relatorios_escola_vinculada_usuario(request)

        if not escola:
            return Escola.objects.none()

        return Escola.objects.filter(id=escola.id)

    return (
        Escola.objects.filter(
            quantitativos__pregao=pregao,
            quantitativos__quantidade__gt=0,
        )
        .select_related("municipio")
        .distinct()
        .order_by("nome_escola")
    )


def relatorios_obter_descricao_item(item):
    return (
        getattr(item, "descricao", "")
        or getattr(item, "descricao_item", "")
        or getattr(item, "nome_item", "")
        or ""
    )


def relatorios_unidade_item(item):
    try:
        return item.get_unidade_medida_display()
    except Exception:
        return getattr(item, "unidade_medida", "") or getattr(item, "unidade", "") or ""


def relatorios_quantidade_contratada_item(pregao, item, escola=None):
    """
    Calcula a quantidade contratada do item dentro do certame.

    Ajuste importante para Chamada Pública:
    alguns contratos são gerados por escola/fornecedor usando o vínculo
    do quantitativo da escola. Por isso, além de contrato__pregao, também
    consideramos quantitativo_escola__pregao para garantir que os contratos
    da Chamada Pública sejam contabilizados corretamente no relatório de saldo.
    """
    status_validos = [
        ContratoGerado.STATUS_GERADO,
        ContratoGerado.STATUS_PARCIALMENTE_DISTRATADO,
    ]

    filtros_base = models.Q(
        item=item,
        contrato__status__in=status_validos,
    )

    filtros_certame = (
        models.Q(contrato__pregao=pregao)
        | models.Q(quantitativo_escola__pregao=pregao)
    )

    filtros = filtros_base & filtros_certame

    if escola:
        filtros = filtros & (
            models.Q(contrato__escola=escola)
        )

    return (
        ContratoItemGerado.objects.filter(filtros)
        .distinct()
        .aggregate(total=Sum("quantidade_contratada"))
        .get("total")
    ) or Decimal("0")


@login_required
def relatorios_calendario_certames(request):
    hoje = timezone.localdate()

    certames = (
        Pregao.objects.all()
        .prefetch_related("municipios")
        .order_by("data_pregao", "-ano", "-numero")
    )

    certames = relatorios_certames_permitidos(request).order_by("data_pregao", "-ano", "-numero")

    linhas = []

    for certame in certames:
        dias = (certame.data_pregao - hoje).days

        if dias < 0:
            tempo = f"há {abs(dias)} dia(s)"
            tempo_status = "passado"
        elif dias > 0:
            tempo = f"Falta(m) {dias} dia(s)"
            tempo_status = "futuro"
        else:
            tempo = "Hoje"
            tempo_status = "hoje"

        linhas.append(
            {
                "certame": certame,
                "dias": dias,
                "tempo": tempo,
                "tempo_status": tempo_status,
            }
        )

    return render(
        request,
        "documentos/relatorios_calendario_certames.html",
        {
            "linhas": linhas,
            "hoje": hoje,
        },
    )


@login_required
def relatorios_quantitativo_certame(request):
    certames = relatorios_certames_permitidos(request)
    pregao_id = request.GET.get("pregao")
    pregao = None
    linhas = []

    if pregao_id:
        pregao = relatorios_certame_permitido_ou_404(request, pregao_id)

        if relatorios_usuario_eh_consulta_escola(request):
            escola = relatorios_escola_vinculada_usuario(request)

            quantitativos = (
                QuantitativoEscola.objects.filter(
                    pregao=pregao,
                    escola=escola,
                    quantidade__gt=0,
                )
                .select_related("item")
                .order_by("item__nome_item")
            )

            for quantitativo in quantitativos:
                linhas.append(
                    {
                        "item": quantitativo.item,
                        "unidade": relatorios_unidade_item(quantitativo.item),
                        "descricao": relatorios_obter_descricao_item(quantitativo.item),
                        "quantidade": quantitativo.quantidade,
                    }
                )
        else:
            quantitativos = (
                QuantitativoPregao.objects.filter(
                    pregao=pregao,
                    quantidade__gt=0,
                )
                .select_related("item")
                .order_by("item__nome_item")
            )

            for quantitativo in quantitativos:
                linhas.append(
                    {
                        "item": quantitativo.item,
                        "unidade": relatorios_unidade_item(quantitativo.item),
                        "descricao": relatorios_obter_descricao_item(quantitativo.item),
                        "quantidade": quantitativo.quantidade,
                    }
                )

    return render(
        request,
        "documentos/relatorios_quantitativo_certame.html",
        {
            "certames": certames,
            "pregao": pregao,
            "linhas": linhas,
            "restrito_escola": relatorios_usuario_eh_consulta_escola(request),
            "escola_vinculada": relatorios_escola_vinculada_usuario(request),
        },
    )


# ============================================================
# RELATÓRIOS BÁSICOS - MÉDIA DE PREÇOS POR CERTAME
# ============================================================

def _relatorios_media_formatar_unitario(valor):
    # Preserva as quatro casas do preço cadastrado quando necessárias.
    if valor is None:
        return "Não cadastrada"
    texto = f"{valor:,.4f}"
    inteiro, decimal = texto.rsplit(".", 1)
    decimal = decimal.rstrip("0").ljust(2, "0")
    return "R$ " + inteiro.replace(",", ".") + "," + decimal


def _relatorios_media_dados(request, pregao):
    from decimal import ROUND_HALF_UP

    # A mesma base do relatório Quantitativo por Certame, sem sincronizar
    # ou criar PregaoItem durante uma consulta de leitura.
    restrito = relatorios_usuario_eh_consulta_escola(request)
    escola = relatorios_escola_vinculada_usuario(request) if restrito else None
    if restrito:
        quantitativos = QuantitativoEscola.objects.filter(
            pregao=pregao, escola=escola, quantidade__gt=0,
        ) if escola else QuantitativoEscola.objects.none()
    else:
        quantitativos = QuantitativoPregao.objects.filter(
            pregao=pregao, quantidade__gt=0,
        )
    quantitativos = list(quantitativos.select_related("item").order_by("item__nome_item", "item_id"))
    medias = dict(PregaoItem.objects.filter(
        pregao=pregao, item_id__in=[q.item_id for q in quantitativos],
    ).values_list("item_id", "media_preco"))

    linhas = []
    total = Decimal("0.00")
    sem_media = 0
    for numero, q in enumerate(quantitativos, 1):
        media = medias.get(q.item_id)
        if media is None or media <= 0:
            media = None
            valor_total = None
            sem_media += 1
        else:
            valor_total = (q.quantidade * media).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            total += valor_total
        linhas.append({
            "numero": numero,
            "item": q.item,
            "unidade": relatorios_unidade_item(q.item),
            "quantidade": q.quantidade,
            "media": media,
            "media_texto": _relatorios_media_formatar_unitario(media),
            "valor_total": valor_total,
            "valor_total_texto": formatar_moeda_br(valor_total) if valor_total is not None else "—",
            "sem_media": media is None,
        })
    return {
        "linhas": linhas, "total_itens": len(linhas),
        "sem_media": sem_media, "com_media": len(linhas) - sem_media,
        "valor_total": total, "valor_total_texto": formatar_moeda_br(total),
        "escola_vinculada": escola, "restrito_escola": restrito,
    }


def _relatorios_media_metadados(pregao, dados):
    return [
        f"Certame: {pregao.get_tipo_certame_display()} {pregao.numero}/{pregao.ano}",
        "Municípios: " + (", ".join(m.nome for m in pregao.municipios.all()) or "—"),
        f"Situação: {pregao.get_status_display()}",
        "Data da pesquisa de preços: " + (pregao.data_pesquisa_precos.strftime("%d/%m/%Y") if pregao.data_pesquisa_precos else "Não informada"),
    ] + ([f"Escola: {dados['escola_vinculada'].nome_escola}"] if dados["escola_vinculada"] else [])


def _relatorios_media_resumo(dados):
    rotulo = "Subtotal dos itens com média" if dados["sem_media"] else "Valor total estimado"
    return [
        f"Itens: {dados['total_itens']} | Com média: {dados['com_media']} | Sem média: {dados['sem_media']}",
        f"{rotulo}: {dados['valor_total_texto']}",
        "Valores totais calculados por item e arredondados a centavos. Itens sem média não compõem a soma.",
    ]


def _relatorios_media_exportar_excel(pregao, dados, nome_base):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "Média de Preços"
    ws.append(["MÉDIA DE PREÇOS POR CERTAME"])
    ws.merge_cells("A1:F1")
    ws["A1"].font = Font(bold=True, size=15, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="17365D")
    ws.row_dimensions[1].height = 25
    for texto in _relatorios_media_metadados(pregao, dados):
        ws.append([texto])
        n = ws.max_row
        ws.merge_cells(start_row=n, start_column=1, end_row=n, end_column=6)
        ws.cell(n, 1).data_type = "s"
    ws.append(["Nº", "Gênero Alimentício", "Unidade", "Quantidade", "Média de Preço", "Valor Total"])
    cabecalho = ws.max_row
    for cell in ws[cabecalho]:
        cell.fill = PatternFill("solid", fgColor="DCE8F5")
        cell.font = Font(bold=True, color="17365D")
    for linha in dados["linhas"]:
        ws.append([linha["numero"], str(linha["item"].nome_item), str(linha["unidade"]), linha["quantidade"], linha["media"] if not linha["sem_media"] else "Não cadastrada", linha["valor_total"]])
        n = ws.max_row
        # Texto cadastral é texto literal, nunca fórmula de planilha.
        ws.cell(n, 2).data_type = "s"
        ws.cell(n, 3).data_type = "s"
        ws.cell(n, 2).alignment = Alignment(wrap_text=True, vertical="center")
        ws.cell(n, 4).number_format = '#,##0.###'
        if linha["sem_media"]:
            ws.cell(n, 5).fill = PatternFill("solid", fgColor="FFF2CC")
            ws.cell(n, 5).font = Font(color="9C5700")
        else:
            ws.cell(n, 5).number_format = '"R$ "#,##0.00##'
        ws.cell(n, 6).number_format = '"R$ "#,##0.00'
    ultima_linha = ws.max_row
    ws.auto_filter.ref = f"A{cabecalho}:F{ultima_linha}"
    ws.freeze_panes = f"C{cabecalho + 1}"
    ws.append([None, "Subtotal dos itens com média" if dados["sem_media"] else "Valor total estimado", None, None, None, dados["valor_total"]])
    for cell in ws[ws.max_row]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="DCE8F5")
    ws.cell(ws.max_row, 6).number_format = '"R$ "#,##0.00'
    for texto in _relatorios_media_resumo(dados)[::2]:
        ws.append([texto])
        n = ws.max_row
        ws.merge_cells(start_row=n, start_column=1, end_row=n, end_column=6)
        ws.cell(n, 1).alignment = Alignment(wrap_text=True)
        ws.row_dimensions[n].height = 30
    for i, largura in enumerate([8, 58, 22, 18, 22, 22], 1):
        ws.column_dimensions[get_column_letter(i)].width = largura
    ws.sheet_view.showGridLines = False
    arquivo = BytesIO()
    wb.save(arquivo)
    response = HttpResponse(arquivo.getvalue(), content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    response["Content-Disposition"] = f'attachment; filename="{limpar_nome_download(nome_base)}.xlsx"'
    return response


def _relatorios_media_exportar_pdf(pregao, dados, nome_base):
    documento = Document()
    secao = documento.sections[0]
    secao.orientation = WD_ORIENT.LANDSCAPE
    secao.page_width, secao.page_height = Cm(29.7), Cm(21)
    secao.left_margin = secao.right_margin = Cm(1.5)
    secao.top_margin = secao.bottom_margin = Cm(1.5)
    normal = documento.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(10)
    titulo = documento.add_heading("Média de Preços por Certame", 0)
    titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for texto in _relatorios_media_metadados(pregao, dados):
        p = documento.add_paragraph(texto)
        p.paragraph_format.space_after = Pt(2)
    tabela = documento.add_table(rows=1, cols=6)
    tabela.style = "Table Grid"
    tabela.autofit = False
    larguras = [1.2, 10.5, 3.3, 3.4, 4.0, 4.3]
    for coluna, largura in zip(tabela.columns, larguras):
        coluna.width = Cm(largura)
    cabecalho = tabela.rows[0]
    cabecalho._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    for i, texto in enumerate(["Nº", "Gênero Alimentício", "Unidade", "Quantidade", "Média de Preço", "Valor Total"]):
        definir_texto_celula(cabecalho.cells[i], texto, negrito=True, tamanho=9)
        shading = OxmlElement("w:shd")
        shading.set(qn("w:fill"), "DCE8F5")
        cabecalho.cells[i]._tc.get_or_add_tcPr().append(shading)
    for linha in dados["linhas"]:
        row = tabela.add_row()
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        valores = [str(linha["numero"]), linha["item"].nome_item, linha["unidade"], formatar_decimal_br(linha["quantidade"]), linha["media_texto"], linha["valor_total_texto"]]
        for i, texto in enumerate(valores):
            definir_texto_celula(row.cells[i], texto, tamanho=9, alinhamento=WD_ALIGN_PARAGRAPH.LEFT if i == 1 else WD_ALIGN_PARAGRAPH.RIGHT if i >= 3 else WD_ALIGN_PARAGRAPH.CENTER)
    for row in tabela.rows:
        for celula, largura in zip(row.cells, larguras):
            celula.width = Cm(largura)
    if not dados["linhas"]:
        documento.add_paragraph("Nenhum quantitativo encontrado para este certame.")
    for i, texto in enumerate(_relatorios_media_resumo(dados)):
        p = documento.add_paragraph()
        p.add_run(texto).bold = i == 1
    return resposta_download_pdf(documento, nome_base)


@login_required
def relatorios_media_precos_certame(request):
    from django.contrib.auth.views import redirect_to_login

    if not request.user.is_authenticated:
        return redirect_to_login(request.get_full_path())
    certames = relatorios_certames_permitidos(request)
    tipo = request.GET.get("tipo", "")
    tipos_validos = (Pregao.TIPO_PREGAO_PRESENCIAL, Pregao.TIPO_CHAMADA_PUBLICA)
    if tipo not in tipos_validos:
        tipo = ""
    if tipo:
        certames = certames.filter(tipo_certame=tipo)
    pregao_id = request.GET.get("pregao")
    pregao = None
    dados = {
        "linhas": [], "total_itens": 0, "com_media": 0, "sem_media": 0,
        "valor_total_texto": formatar_moeda_br(Decimal("0")),
        "restrito_escola": relatorios_usuario_eh_consulta_escola(request),
        "escola_vinculada": relatorios_escola_vinculada_usuario(request),
    }
    if pregao_id:
        if not pregao_id.isdigit():
            from django.http import Http404
            raise Http404("Certame inválido.")
        pregao = get_object_or_404(certames, id=pregao_id)
        dados = _relatorios_media_dados(request, pregao)
        formato = request.GET.get("exportar")
        if formato in ("excel", "pdf"):
            nome_base = f"Media_Precos_{pregao.tipo_certame}_{pregao.numero}_{pregao.ano}"
            try:
                if formato == "excel":
                    return _relatorios_media_exportar_excel(pregao, dados, nome_base)
                return _relatorios_media_exportar_pdf(pregao, dados, nome_base)
            except Exception:
                logger.exception("Erro ao exportar médias de preços (%s) do certame %s", formato, pregao.id)
                messages.error(request, "Não foi possível exportar o relatório. Tente novamente ou utilize a opção Imprimir.")
                return redirect(f"{reverse('documentos:relatorios_media_precos_certame')}?pregao={pregao.id}&tipo={tipo}")
    return render(request, "documentos/relatorios_media_precos_certame.html", {
        "certames": certames, "pregao": pregao, "tipo": tipo, **dados,
    })


@login_required
def relatorios_quantitativo_escola(request):
    certames = relatorios_certames_permitidos(request)
    pregao_id = request.GET.get("pregao")
    escola_id = request.GET.get("escola")
    pregao = None
    escola = None
    escolas = Escola.objects.none()
    linhas = []

    if pregao_id:
        pregao = relatorios_certame_permitido_ou_404(request, pregao_id)
        escolas = relatorios_escolas_permitidas_por_certame(request, pregao)

        if relatorios_usuario_eh_consulta_escola(request):
            escola = relatorios_escola_vinculada_usuario(request)
        elif escola_id:
            escola = get_object_or_404(escolas, id=escola_id)

        if escola:
            quantitativos = (
                QuantitativoEscola.objects.filter(
                    pregao=pregao,
                    escola=escola,
                    quantidade__gt=0,
                )
                .select_related("item")
                .order_by("item__nome_item")
            )

            for quantitativo in quantitativos:
                linhas.append(
                    {
                        "item": quantitativo.item,
                        "unidade": relatorios_unidade_item(quantitativo.item),
                        "descricao": relatorios_obter_descricao_item(quantitativo.item),
                        "quantidade": quantitativo.quantidade,
                    }
                )

    return render(
        request,
        "documentos/relatorios_quantitativo_escola.html",
        {
            "certames": certames,
            "pregao": pregao,
            "escolas": escolas,
            "escola": escola,
            "linhas": linhas,
            "restrito_escola": relatorios_usuario_eh_consulta_escola(request),
            "escola_vinculada": relatorios_escola_vinculada_usuario(request),
        },
    )


@login_required
def relatorios_saldo_certame(request):
    certames = relatorios_certames_permitidos(request)
    pregao_id = request.GET.get("pregao")
    pregao = None
    linhas = []
    restrito_escola = relatorios_usuario_eh_consulta_escola(request)
    escola = relatorios_escola_vinculada_usuario(request) if restrito_escola else None

    if pregao_id:
        pregao = relatorios_certame_permitido_ou_404(request, pregao_id)

        if restrito_escola:
            quantitativos = (
                QuantitativoEscola.objects.filter(
                    pregao=pregao,
                    escola=escola,
                    quantidade__gt=0,
                )
                .select_related("item")
                .order_by("item__nome_item")
            )

            for quantitativo in quantitativos:
                contratado = relatorios_quantidade_contratada_item(
                    pregao,
                    quantitativo.item,
                    escola=escola,
                )
                saldo = quantitativo.quantidade - contratado

                if saldo > 0:
                    linhas.append(
                        {
                            "item": quantitativo.item,
                            "unidade": relatorios_unidade_item(quantitativo.item),
                            "quantitativo": quantitativo.quantidade,
                            "contratado": contratado,
                            "saldo": saldo,
                        }
                    )

        elif getattr(pregao, "tipo_certame", "") == getattr(Pregao, "TIPO_CHAMADA_PUBLICA", "chamada_publica"):
            resultados_adjudicados = (
                ResultadoChamadaPublicaItem.objects.filter(
                    pregao=pregao,
                    status=ResultadoChamadaPublicaItem.STATUS_REGISTRADO,
                )
                .values("item")
                .annotate(quantidade_adjudicada_total=Sum("quantidade_adjudicada"))
                .order_by("item__nome_item")
            )

            itens_ids = [linha["item"] for linha in resultados_adjudicados]

            itens = {
                item.id: item
                for item in Item.objects.filter(id__in=itens_ids)
            }

            for resultado in resultados_adjudicados:
                item = itens.get(resultado["item"])

                if not item:
                    continue

                quantidade_adjudicada = resultado["quantidade_adjudicada_total"] or Decimal("0")

                contratado = relatorios_quantidade_contratada_item(
                    pregao,
                    item,
                )
                saldo = quantidade_adjudicada - contratado

                if saldo > 0:
                    linhas.append(
                        {
                            "item": item,
                            "unidade": relatorios_unidade_item(item),
                            "quantitativo": quantidade_adjudicada,
                            "contratado": contratado,
                            "saldo": saldo,
                        }
                    )

        else:
            quantitativos = (
                QuantitativoPregao.objects.filter(
                    pregao=pregao,
                    quantidade__gt=0,
                )
                .select_related("item")
                .order_by("item__nome_item")
            )

            for quantitativo in quantitativos:
                contratado = relatorios_quantidade_contratada_item(
                    pregao,
                    quantitativo.item,
                )
                saldo = quantitativo.quantidade - contratado

                if saldo > 0:
                    linhas.append(
                        {
                            "item": quantitativo.item,
                            "unidade": relatorios_unidade_item(quantitativo.item),
                            "quantitativo": quantitativo.quantidade,
                            "contratado": contratado,
                            "saldo": saldo,
                        }
                    )

    return render(
        request,
        "documentos/relatorios_saldo_certame.html",
        {
            "certames": certames,
            "pregao": pregao,
            "linhas": linhas,
            "restrito_escola": restrito_escola,
            "escola_vinculada": escola,
        },
    )

@login_required
def relatorios_saldo_escola(request):
    certames = relatorios_certames_permitidos(request)
    pregao_id = request.GET.get("pregao")
    escola_id = request.GET.get("escola")
    pregao = None
    escola = None
    escolas = Escola.objects.none()
    linhas = []

    if pregao_id:
        pregao = relatorios_certame_permitido_ou_404(request, pregao_id)
        escolas = relatorios_escolas_permitidas_por_certame(request, pregao)

        if relatorios_usuario_eh_consulta_escola(request):
            escola = relatorios_escola_vinculada_usuario(request)
        elif escola_id:
            escola = get_object_or_404(escolas, id=escola_id)

        if escola:
            quantitativos = (
                QuantitativoEscola.objects.filter(
                    pregao=pregao,
                    escola=escola,
                    quantidade__gt=0,
                )
                .select_related("item")
                .order_by("item__nome_item")
            )

            for quantitativo in quantitativos:
                contratado = relatorios_quantidade_contratada_item(
                    pregao,
                    quantitativo.item,
                    escola=escola,
                )
                saldo = quantitativo.quantidade - contratado

                if saldo > 0:
                    linhas.append(
                        {
                            "item": quantitativo.item,
                            "unidade": relatorios_unidade_item(quantitativo.item),
                            "quantitativo": quantitativo.quantidade,
                            "contratado": contratado,
                            "saldo": saldo,
                        }
                    )

    return render(
        request,
        "documentos/relatorios_saldo_escola.html",
        {
            "certames": certames,
            "pregao": pregao,
            "escolas": escolas,
            "escola": escola,
            "linhas": linhas,
            "restrito_escola": relatorios_usuario_eh_consulta_escola(request),
            "escola_vinculada": relatorios_escola_vinculada_usuario(request),
        },
    )


@login_required
def relatorios_escolas_por_certame(request, pregao_id):
    pregao = relatorios_certame_permitido_ou_404(request, pregao_id)
    escolas = relatorios_escolas_permitidas_por_certame(request, pregao)

    dados = []

    for escola in escolas:
        dados.append(
            {
                "id": escola.id,
                "nome": escola.nome_escola,
                "municipio": escola.municipio.nome if escola.municipio else "",
                "uf": escola.municipio.uf if escola.municipio and escola.municipio.uf else "",
            }
        )

    return JsonResponse({"escolas": dados})



# ============================================================
# RELATÓRIOS GERENCIAIS - ETAPA 09.1
# ============================================================

def relatorios_status_contrato_choices():
    return ContratoGerado.STATUS_CHOICES


def relatorios_contratos_base_permitidos(request):
    contratos = (
        ContratoGerado.objects.select_related(
            "pregao",
            "escola",
            "escola__municipio",
            "fornecedor",
        )
        .all()
        .order_by(
            "escola__nome_escola",
            "fornecedor__razao_social",
            "-criado_em",
        )
    )

    return aplicar_restricao_escola_contratos(request, contratos)


def relatorios_escolas_com_contratos_permitidas(request):
    if relatorios_usuario_eh_consulta_escola(request):
        escola = relatorios_escola_vinculada_usuario(request)

        if not escola:
            return Escola.objects.none()

        return Escola.objects.filter(id=escola.id).select_related("municipio")

    return (
        Escola.objects.filter(contratos_gerados__isnull=False)
        .select_related("municipio")
        .distinct()
        .order_by("nome_escola")
    )


def relatorios_fornecedores_com_contratos_permitidos(request):
    fornecedores = Fornecedor.objects.filter(contratos_gerados__isnull=False)

    if relatorios_usuario_eh_consulta_escola(request):
        escola = relatorios_escola_vinculada_usuario(request)

        if not escola:
            return fornecedores.none()

        fornecedores = fornecedores.filter(contratos_gerados__escola=escola)

    return fornecedores.distinct().order_by("razao_social")


@login_required
def relatorios_contratos_por_escola(request):
    certames = relatorios_certames_permitidos(request)
    escolas = relatorios_escolas_com_contratos_permitidas(request)
    status_choices = relatorios_status_contrato_choices()

    filtros = {
        "pregao": request.GET.get("pregao") or "",
        "escola": request.GET.get("escola") or "",
        "status": request.GET.get("status") or "",
    }

    contratos = relatorios_contratos_base_permitidos(request)

    if filtros["pregao"]:
        contratos = contratos.filter(pregao_id=filtros["pregao"])
        escolas = escolas.filter(contratos_gerados__pregao_id=filtros["pregao"]).distinct()

    if filtros["escola"] and not relatorios_usuario_eh_consulta_escola(request):
        contratos = contratos.filter(escola_id=filtros["escola"])

    if filtros["status"]:
        contratos = contratos.filter(status=filtros["status"])

    total_contratos = contratos.count()
    valor_total = contratos.aggregate(total=Sum("valor_total")).get("total") or Decimal("0")

    return render(
        request,
        "documentos/relatorios_contratos_escola.html",
        {
            "certames": certames,
            "escolas": escolas,
            "status_choices": status_choices,
            "contratos": contratos,
            "filtros": filtros,
            "total_contratos": total_contratos,
            "valor_total": valor_total,
            "restrito_escola": relatorios_usuario_eh_consulta_escola(request),
            "escola_vinculada": relatorios_escola_vinculada_usuario(request),
        },
    )


@login_required
def relatorios_contratos_por_fornecedor(request):
    certames = relatorios_certames_permitidos(request)
    fornecedores = relatorios_fornecedores_com_contratos_permitidos(request)
    status_choices = relatorios_status_contrato_choices()

    filtros = {
        "pregao": request.GET.get("pregao") or "",
        "fornecedor": request.GET.get("fornecedor") or "",
        "status": request.GET.get("status") or "",
    }

    contratos = relatorios_contratos_base_permitidos(request)

    if filtros["pregao"]:
        contratos = contratos.filter(pregao_id=filtros["pregao"])
        fornecedores = fornecedores.filter(contratos_gerados__in=relatorios_contratos_base_permitidos(request).filter(pregao_id=filtros["pregao"])).distinct()

    if filtros["fornecedor"]:
        contratos = contratos.filter(fornecedor_id=filtros["fornecedor"])

    if filtros["status"]:
        contratos = contratos.filter(status=filtros["status"])

    total_contratos = contratos.count()
    valor_total = contratos.aggregate(total=Sum("valor_total")).get("total") or Decimal("0")

    return render(
        request,
        "documentos/relatorios_contratos_fornecedor.html",
        {
            "certames": certames,
            "fornecedores": fornecedores,
            "status_choices": status_choices,
            "contratos": contratos,
            "filtros": filtros,
            "total_contratos": total_contratos,
            "valor_total": valor_total,
            "restrito_escola": relatorios_usuario_eh_consulta_escola(request),
            "escola_vinculada": relatorios_escola_vinculada_usuario(request),
        },
    )


def relatorios_montar_itens_sem_contrato(pregao, escola=None):
    linhas = []

    if escola:
        quantitativos = (
            QuantitativoEscola.objects.filter(
                pregao=pregao,
                escola=escola,
                quantidade__gt=0,
            )
            .select_related("item")
            .order_by("item__nome_item")
        )

        itens_adjudicados_chamada = None

        if getattr(pregao, "tipo_certame", "") == getattr(Pregao, "TIPO_CHAMADA_PUBLICA", "chamada_publica"):
            itens_adjudicados_chamada = set(
                ResultadoChamadaPublicaItem.objects.filter(
                    pregao=pregao,
                    status=ResultadoChamadaPublicaItem.STATUS_REGISTRADO,
                ).values_list("item_id", flat=True)
            )

        for quantitativo in quantitativos:
            if itens_adjudicados_chamada is not None and quantitativo.item_id not in itens_adjudicados_chamada:
                continue

            contratado = relatorios_quantidade_contratada_item(
                pregao,
                quantitativo.item,
                escola=escola,
            )

            saldo = quantitativo.quantidade - contratado

            if saldo > 0:
                linhas.append(
                    {
                        "certame": pregao,
                        "item": quantitativo.item,
                        "unidade": relatorios_unidade_item(quantitativo.item),
                        "quantidade_base": quantitativo.quantidade,
                        "contratado": contratado,
                        "saldo": saldo,
                        "escola": escola,
                    }
                )

        return linhas

    if getattr(pregao, "tipo_certame", "") == getattr(Pregao, "TIPO_CHAMADA_PUBLICA", "chamada_publica"):
        resultados_adjudicados = (
            ResultadoChamadaPublicaItem.objects.filter(
                pregao=pregao,
                status=ResultadoChamadaPublicaItem.STATUS_REGISTRADO,
            )
            .values("item")
            .annotate(quantidade_adjudicada_total=Sum("quantidade_adjudicada"))
            .order_by("item__nome_item")
        )

        itens_ids = [linha["item"] for linha in resultados_adjudicados]

        itens = {
            item.id: item
            for item in Item.objects.filter(id__in=itens_ids)
        }

        for resultado in resultados_adjudicados:
            item = itens.get(resultado["item"])

            if not item:
                continue

            quantidade_base = resultado["quantidade_adjudicada_total"] or Decimal("0")
            contratado = relatorios_quantidade_contratada_item(pregao, item)
            saldo = quantidade_base - contratado

            if saldo > 0:
                linhas.append(
                    {
                        "certame": pregao,
                        "item": item,
                        "unidade": relatorios_unidade_item(item),
                        "quantidade_base": quantidade_base,
                        "contratado": contratado,
                        "saldo": saldo,
                        "escola": None,
                    }
                )

        return linhas

    quantitativos = (
        QuantitativoPregao.objects.filter(
            pregao=pregao,
            quantidade__gt=0,
        )
        .select_related("item")
        .order_by("item__nome_item")
    )

    for quantitativo in quantitativos:
        contratado = relatorios_quantidade_contratada_item(pregao, quantitativo.item)
        saldo = quantitativo.quantidade - contratado

        if saldo > 0:
            linhas.append(
                {
                    "certame": pregao,
                    "item": quantitativo.item,
                    "unidade": relatorios_unidade_item(quantitativo.item),
                    "quantidade_base": quantitativo.quantidade,
                    "contratado": contratado,
                    "saldo": saldo,
                    "escola": None,
                }
            )

    return linhas


@login_required
def relatorios_itens_sem_contrato(request):
    certames = relatorios_certames_permitidos(request)
    pregao_id = request.GET.get("pregao") or ""
    escola_id = request.GET.get("escola") or ""

    pregao = None
    escola = None
    escolas = Escola.objects.none()
    linhas = []

    if pregao_id:
        pregao = relatorios_certame_permitido_ou_404(request, pregao_id)
        escolas = relatorios_escolas_permitidas_por_certame(request, pregao)

        if relatorios_usuario_eh_consulta_escola(request):
            escola = relatorios_escola_vinculada_usuario(request)
        elif escola_id:
            escola = get_object_or_404(escolas, id=escola_id)

        linhas = relatorios_montar_itens_sem_contrato(pregao, escola=escola)

    total_itens = len(linhas)
    total_saldo = sum((linha["saldo"] for linha in linhas), Decimal("0"))

    return render(
        request,
        "documentos/relatorios_itens_sem_contrato.html",
        {
            "certames": certames,
            "pregao": pregao,
            "escolas": escolas,
            "escola": escola,
            "linhas": linhas,
            "total_itens": total_itens,
            "total_saldo": total_saldo,
            "filtros": {
                "pregao": pregao_id,
                "escola": escola_id,
            },
            "restrito_escola": relatorios_usuario_eh_consulta_escola(request),
            "escola_vinculada": relatorios_escola_vinculada_usuario(request),
        },
    )



@login_required
def relatorios_escolas_contratos_por_certame(request, pregao_id):
    pregao = relatorios_certame_permitido_ou_404(request, pregao_id)

    escolas = Escola.objects.filter(
        contratos_gerados__pregao=pregao,
    )

    if relatorios_usuario_eh_consulta_escola(request):
        escola = relatorios_escola_vinculada_usuario(request)

        if not escola:
            escolas = escolas.none()
        else:
            escolas = escolas.filter(id=escola.id)

    escolas = (
        escolas
        .select_related("municipio")
        .distinct()
        .order_by("nome_escola")
    )

    dados = []

    for escola in escolas:
        dados.append(
            {
                "id": escola.id,
                "nome": escola.nome_escola,
                "municipio": escola.municipio.nome if escola.municipio else "",
                "uf": escola.municipio.uf if escola.municipio and escola.municipio.uf else "",
            }
        )

    return JsonResponse({"escolas": dados})


@login_required
def relatorios_fornecedores_contratos_por_certame(request, pregao_id):
    pregao = relatorios_certame_permitido_ou_404(request, pregao_id)

    fornecedores = Fornecedor.objects.filter(
        contratos_gerados__pregao=pregao,
    )

    if relatorios_usuario_eh_consulta_escola(request):
        escola = relatorios_escola_vinculada_usuario(request)

        if not escola:
            fornecedores = fornecedores.none()
        else:
            fornecedores = Fornecedor.objects.filter(contratos_gerados__in=ContratoGerado.objects.filter(pregao=pregao, escola=escola))

    fornecedores = fornecedores.distinct().order_by("razao_social")

    dados = []

    for fornecedor in fornecedores:
        dados.append(
            {
                "id": fornecedor.id,
                "nome": fornecedor.razao_social,
                "cnpj": fornecedor.cnpj if getattr(fornecedor, "cnpj", None) else "",
            }
        )

    return JsonResponse({"fornecedores": dados})


# ============================================================
# RELATÓRIOS GERENCIAIS - BLOCO RESTAURADO
# ============================================================

def relatorios_status_registrado(modelo):
    return getattr(modelo, "STATUS_REGISTRADO", "registrado")

def relatorios_status_cancelado(modelo):
    return getattr(modelo, "STATUS_CANCELADO", "cancelado")

def relatorios_contratos_financeiros_permitidos(request):
    contratos = ContratoGerado.objects.select_related(
        "pregao",
        "escola",
        "escola__municipio",
        "fornecedor",
    ).all()

    return aplicar_restricao_escola_contratos(request, contratos)

def relatorios_aplicar_filtro_contrato_base(queryset, filtros):
    if filtros.get("pregao"):
        queryset = queryset.filter(pregao_id=filtros["pregao"])

    if filtros.get("escola"):
        queryset = queryset.filter(escola_id=filtros["escola"])

    if filtros.get("fornecedor"):
        queryset = queryset.filter(fornecedor_id=filtros["fornecedor"])

    return queryset

@login_required
def relatorios_resumo_financeiro_certame(request):
    certames = relatorios_certames_permitidos(request)
    pregao_id = request.GET.get("pregao") or ""
    tipo_certame = request.GET.get("tipo_certame") or ""

    contratos = relatorios_contratos_financeiros_permitidos(request)

    if pregao_id:
        contratos = contratos.filter(pregao_id=pregao_id)

    if tipo_certame:
        contratos = contratos.filter(pregao__tipo_certame=tipo_certame)
        certames = certames.filter(tipo_certame=tipo_certame)

    contratos_validos = contratos.exclude(status=ContratoGerado.STATUS_CANCELADO)

    contratos_por_certame = {}

    for contrato in contratos_validos:
        chave = contrato.pregao_id

        if chave not in contratos_por_certame:
            contratos_por_certame[chave] = {
                "certame": contrato.pregao,
                "total_contratos": 0,
                "valor_contratado": Decimal("0"),
                "valor_distratado": Decimal("0"),
                "valor_realinhado": Decimal("0"),
                "valor_atual_estimado": Decimal("0"),
            }

        contratos_por_certame[chave]["total_contratos"] += 1
        contratos_por_certame[chave]["valor_contratado"] += contrato.valor_total or Decimal("0")

    distratos = DistratoContrato.objects.select_related(
        "contrato",
        "contrato__pregao",
        "contrato__escola",
    ).filter(
        contrato__in=contratos_validos,
    )

    for distrato in distratos:
        chave = distrato.contrato.pregao_id

        if chave in contratos_por_certame:
            contratos_por_certame[chave]["valor_distratado"] += distrato.valor_total or Decimal("0")

    realinhamentos = RealinhamentoPreco.objects.select_related(
        "contrato",
        "contrato__pregao",
        "contrato__escola",
    ).filter(
        contrato__in=contratos_validos,
        status=relatorios_status_registrado(RealinhamentoPreco),
    )

    for realinhamento in realinhamentos:
        chave = realinhamento.contrato.pregao_id

        if chave in contratos_por_certame:
            contratos_por_certame[chave]["valor_realinhado"] += realinhamento.diferenca_total or Decimal("0")

    linhas = list(contratos_por_certame.values())

    for linha in linhas:
        linha["valor_atual_estimado"] = (
            linha["valor_contratado"]
            + linha["valor_realinhado"]
            - linha["valor_distratado"]
        )

    linhas.sort(
        key=lambda linha: (
            -linha["certame"].ano,
            str(linha["certame"].numero),
        )
    )

    totais = {
        "contratos": sum((linha["total_contratos"] for linha in linhas), 0),
        "contratado": sum((linha["valor_contratado"] for linha in linhas), Decimal("0")),
        "distratado": sum((linha["valor_distratado"] for linha in linhas), Decimal("0")),
        "realinhado": sum((linha["valor_realinhado"] for linha in linhas), Decimal("0")),
        "atual": sum((linha["valor_atual_estimado"] for linha in linhas), Decimal("0")),
    }

    return render(
        request,
        "documentos/relatorios_resumo_financeiro_certame.html",
        {
            "certames": certames,
            "linhas": linhas,
            "totais": totais,
            "filtros": {
                "pregao": pregao_id,
                "tipo_certame": tipo_certame,
            },
            "tipo_certame_choices": Pregao.TIPO_CERTAME_CHOICES,
            "restrito_escola": relatorios_usuario_eh_consulta_escola(request),
            "escola_vinculada": relatorios_escola_vinculada_usuario(request),
        },
    )

@login_required
def relatorios_resumo_financeiro_escola(request):
    certames = relatorios_certames_permitidos(request)
    escolas = relatorios_escolas_com_contratos_permitidas(request)

    filtros = {
        "pregao": request.GET.get("pregao") or "",
        "escola": request.GET.get("escola") or "",
    }

    contratos = relatorios_contratos_financeiros_permitidos(request).exclude(
        status=ContratoGerado.STATUS_CANCELADO
    )

    if filtros["pregao"]:
        contratos = contratos.filter(pregao_id=filtros["pregao"])
        escolas = escolas.filter(contratos_gerados__pregao_id=filtros["pregao"]).distinct()

    if filtros["escola"] and not relatorios_usuario_eh_consulta_escola(request):
        contratos = contratos.filter(escola_id=filtros["escola"])

    contratos_por_escola = {}

    for contrato in contratos:
        chave = contrato.escola_id

        if chave not in contratos_por_escola:
            contratos_por_escola[chave] = {
                "escola": contrato.escola,
                "total_contratos": 0,
                "valor_contratado": Decimal("0"),
                "valor_distratado": Decimal("0"),
                "valor_realinhado": Decimal("0"),
                "valor_atual_estimado": Decimal("0"),
            }

        contratos_por_escola[chave]["total_contratos"] += 1
        contratos_por_escola[chave]["valor_contratado"] += contrato.valor_total or Decimal("0")

    distratos = DistratoContrato.objects.select_related(
        "contrato",
        "contrato__escola",
    ).filter(
        contrato__in=contratos,
    )

    for distrato in distratos:
        chave = distrato.contrato.escola_id

        if chave in contratos_por_escola:
            contratos_por_escola[chave]["valor_distratado"] += distrato.valor_total or Decimal("0")

    realinhamentos = RealinhamentoPreco.objects.select_related(
        "contrato",
        "contrato__escola",
    ).filter(
        contrato__in=contratos,
        status=relatorios_status_registrado(RealinhamentoPreco),
    )

    for realinhamento in realinhamentos:
        chave = realinhamento.contrato.escola_id

        if chave in contratos_por_escola:
            contratos_por_escola[chave]["valor_realinhado"] += realinhamento.diferenca_total or Decimal("0")

    linhas = list(contratos_por_escola.values())

    for linha in linhas:
        linha["valor_atual_estimado"] = (
            linha["valor_contratado"]
            + linha["valor_realinhado"]
            - linha["valor_distratado"]
        )

    linhas.sort(key=lambda linha: linha["escola"].nome_escola)

    totais = {
        "contratos": sum((linha["total_contratos"] for linha in linhas), 0),
        "contratado": sum((linha["valor_contratado"] for linha in linhas), Decimal("0")),
        "distratado": sum((linha["valor_distratado"] for linha in linhas), Decimal("0")),
        "realinhado": sum((linha["valor_realinhado"] for linha in linhas), Decimal("0")),
        "atual": sum((linha["valor_atual_estimado"] for linha in linhas), Decimal("0")),
    }

    return render(
        request,
        "documentos/relatorios_resumo_financeiro_escola.html",
        {
            "certames": certames,
            "escolas": escolas,
            "linhas": linhas,
            "totais": totais,
            "filtros": filtros,
            "restrito_escola": relatorios_usuario_eh_consulta_escola(request),
            "escola_vinculada": relatorios_escola_vinculada_usuario(request),
        },
    )

@login_required
def relatorios_distratos(request):
    certames = relatorios_certames_permitidos(request)
    escolas = relatorios_escolas_com_contratos_permitidas(request)
    fornecedores = relatorios_fornecedores_com_contratos_permitidos(request)

    filtros = {
        "pregao": request.GET.get("pregao") or "",
        "escola": request.GET.get("escola") or "",
        "fornecedor": request.GET.get("fornecedor") or "",
        "tipo": request.GET.get("tipo") or "",
        "data_inicio": request.GET.get("data_inicio") or "",
        "data_fim": request.GET.get("data_fim") or "",
    }

    distratos = DistratoContrato.objects.select_related(
        "contrato",
        "contrato__pregao",
        "contrato__escola",
        "contrato__escola__municipio",
        "contrato__fornecedor",
    ).all()

    contratos_permitidos = relatorios_contratos_financeiros_permitidos(request)
    distratos = distratos.filter(contrato__in=contratos_permitidos)

    if filtros["pregao"]:
        distratos = distratos.filter(contrato__pregao_id=filtros["pregao"])
        escolas = escolas.filter(contratos_gerados__pregao_id=filtros["pregao"]).distinct()
        fornecedores = fornecedores.filter(contratos_gerados__in=relatorios_contratos_base_permitidos(request).filter(pregao_id=filtros["pregao"])).distinct()

    if filtros["escola"] and not relatorios_usuario_eh_consulta_escola(request):
        distratos = distratos.filter(contrato__escola_id=filtros["escola"])

    if filtros["fornecedor"]:
        distratos = distratos.filter(contrato__fornecedor_id=filtros["fornecedor"])

    if filtros["tipo"]:
        distratos = distratos.filter(tipo=filtros["tipo"])

    if filtros["data_inicio"]:
        distratos = distratos.filter(data_distrato__gte=filtros["data_inicio"])

    if filtros["data_fim"]:
        distratos = distratos.filter(data_distrato__lte=filtros["data_fim"])

    distratos = distratos.order_by("-data_distrato", "-criado_em")

    totais = {
        "distratos": distratos.count(),
        "valor": distratos.aggregate(total=Sum("valor_total")).get("total") or Decimal("0"),
    }

    return render(
        request,
        "documentos/relatorios_distratos.html",
        {
            "certames": certames,
            "escolas": escolas,
            "fornecedores": fornecedores,
            "distratos": distratos,
            "tipo_choices": DistratoContrato.TIPO_CHOICES,
            "filtros": filtros,
            "totais": totais,
            "restrito_escola": relatorios_usuario_eh_consulta_escola(request),
            "escola_vinculada": relatorios_escola_vinculada_usuario(request),
        },
    )

@login_required
def relatorios_realinhamentos(request):
    certames = relatorios_certames_permitidos(request)
    escolas = relatorios_escolas_com_contratos_permitidas(request)
    fornecedores = relatorios_fornecedores_com_contratos_permitidos(request)

    filtros = {
        "pregao": request.GET.get("pregao") or "",
        "escola": request.GET.get("escola") or "",
        "fornecedor": request.GET.get("fornecedor") or "",
        "status": request.GET.get("status") or "",
        "termo": request.GET.get("termo") or "",
        "data_inicio": request.GET.get("data_inicio") or "",
        "data_fim": request.GET.get("data_fim") or "",
    }

    realinhamentos = RealinhamentoPreco.objects.select_related(
        "contrato",
        "contrato__pregao",
        "contrato__escola",
        "contrato__escola__municipio",
        "contrato__fornecedor",
    ).all()

    contratos_permitidos = relatorios_contratos_financeiros_permitidos(request)
    realinhamentos = realinhamentos.filter(contrato__in=contratos_permitidos)

    if filtros["pregao"]:
        realinhamentos = realinhamentos.filter(contrato__pregao_id=filtros["pregao"])
        escolas = escolas.filter(contratos_gerados__pregao_id=filtros["pregao"]).distinct()
        fornecedores = fornecedores.filter(contratos_gerados__in=relatorios_contratos_base_permitidos(request).filter(pregao_id=filtros["pregao"])).distinct()

    if filtros["escola"] and not relatorios_usuario_eh_consulta_escola(request):
        realinhamentos = realinhamentos.filter(contrato__escola_id=filtros["escola"])

    if filtros["fornecedor"]:
        realinhamentos = realinhamentos.filter(contrato__fornecedor_id=filtros["fornecedor"])

    if filtros["status"]:
        realinhamentos = realinhamentos.filter(status=filtros["status"])

    if filtros["termo"] == "com_termo":
        realinhamentos = realinhamentos.exclude(numero_termo_aditivo="")
    elif filtros["termo"] == "sem_termo":
        realinhamentos = realinhamentos.filter(numero_termo_aditivo="")

    if filtros["data_inicio"]:
        realinhamentos = realinhamentos.filter(data_realinhamento__gte=filtros["data_inicio"])

    if filtros["data_fim"]:
        realinhamentos = realinhamentos.filter(data_realinhamento__lte=filtros["data_fim"])

    realinhamentos = realinhamentos.order_by("-data_realinhamento", "-criado_em")

    totais = {
        "realinhamentos": realinhamentos.count(),
        "diferenca": realinhamentos.aggregate(total=Sum("diferenca_total")).get("total") or Decimal("0"),
    }

    return render(
        request,
        "documentos/relatorios_realinhamentos.html",
        {
            "certames": certames,
            "escolas": escolas,
            "fornecedores": fornecedores,
            "realinhamentos": realinhamentos,
            "status_choices": RealinhamentoPreco.STATUS_CHOICES,
            "filtros": filtros,
            "totais": totais,
            "restrito_escola": relatorios_usuario_eh_consulta_escola(request),
            "escola_vinculada": relatorios_escola_vinculada_usuario(request),
        },
    )

@login_required
def relatorios_consolidado_chamada_publica(request):
    chamadas = relatorios_certames_permitidos(request).filter(
        tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA,
    )

    chamada_id = request.GET.get("pregao") or ""
    chamada = None
    linhas = []

    if chamada_id:
        chamada = get_object_or_404(chamadas, id=chamada_id)

        resultados = (
            ResultadoChamadaPublicaItem.objects.filter(
                pregao=chamada,
                status=ResultadoChamadaPublicaItem.STATUS_REGISTRADO,
            )
            .select_related("fornecedor", "item")
            .order_by("fornecedor__razao_social", "item__nome_item")
        )

        if relatorios_usuario_eh_consulta_escola(request):
            escola = relatorios_escola_vinculada_usuario(request)
            contratos_chamada = ContratoGerado.objects.filter(
                pregao=chamada,
                escola=escola,
            ).exclude(status=ContratoGerado.STATUS_CANCELADO)
        else:
            contratos_chamada = ContratoGerado.objects.filter(
                pregao=chamada,
            ).exclude(status=ContratoGerado.STATUS_CANCELADO)

        contratados_por_fornecedor_item = {}

        itens_contratados = ContratoItemGerado.objects.filter(
            contrato__in=contratos_chamada,
        ).select_related(
            "contrato",
            "contrato__fornecedor",
            "item",
        )

        for contrato_item in itens_contratados:
            chave = (contrato_item.contrato.fornecedor_id, contrato_item.item_id)

            if chave not in contratados_por_fornecedor_item:
                contratados_por_fornecedor_item[chave] = {
                    "quantidade": Decimal("0"),
                    "valor": Decimal("0"),
                }

            contratados_por_fornecedor_item[chave]["quantidade"] += contrato_item.quantidade_contratada or Decimal("0")
            contratados_por_fornecedor_item[chave]["valor"] += contrato_item.valor_total or Decimal("0")

        if relatorios_usuario_eh_consulta_escola(request):
            # A adjudicação é do certame, não da escola. Exibir só contratos
            # próprios; não atribuir valores/quantidades globais à escola.
            grupos = {}
            for contrato_item in itens_contratados:
                chave = (contrato_item.contrato.fornecedor_id, contrato_item.item_id)
                if chave not in grupos:
                    grupos[chave] = {
                        "fornecedor": contrato_item.contrato.fornecedor,
                        "item": contrato_item.item,
                        "unidade": relatorios_unidade_item(contrato_item.item),
                        "quantidade_adjudicada": None, "valor_adjudicado": None,
                        "quantidade_contratada": contratados_por_fornecedor_item[chave]["quantidade"],
                        "valor_contratado": contratados_por_fornecedor_item[chave]["valor"],
                        "saldo_quantidade": None, "saldo_valor": None,
                    }
            linhas = sorted(grupos.values(), key=lambda l: (l["fornecedor"].razao_social, l["item"].nome_item))
            resultados = ResultadoChamadaPublicaItem.objects.none()

        for resultado in resultados:
            chave = (resultado.fornecedor_id, resultado.item_id)
            contratado = contratados_por_fornecedor_item.get(
                chave,
                {
                    "quantidade": Decimal("0"),
                    "valor": Decimal("0"),
                },
            )

            saldo_quantidade = (resultado.quantidade_adjudicada or Decimal("0")) - contratado["quantidade"]
            saldo_valor = (resultado.valor_total or Decimal("0")) - contratado["valor"]

            linhas.append(
                {
                    "fornecedor": resultado.fornecedor,
                    "item": resultado.item,
                    "unidade": relatorios_unidade_item(resultado.item),
                    "quantidade_adjudicada": resultado.quantidade_adjudicada or Decimal("0"),
                    "valor_adjudicado": resultado.valor_total or Decimal("0"),
                    "quantidade_contratada": contratado["quantidade"],
                    "valor_contratado": contratado["valor"],
                    "saldo_quantidade": saldo_quantidade,
                    "saldo_valor": saldo_valor,
                }
            )

    totais = {
        "adjudicado": sum((linha["valor_adjudicado"] or Decimal("0") for linha in linhas), Decimal("0")),
        "contratado": sum((linha["valor_contratado"] for linha in linhas), Decimal("0")),
        "saldo": sum((linha["saldo_valor"] or Decimal("0") for linha in linhas), Decimal("0")),
    }

    return render(
        request,
        "documentos/relatorios_consolidado_chamada_publica.html",
        {
            "chamadas": chamadas,
            "chamada": chamada,
            "linhas": linhas,
            "totais": totais,
            "filtros": {
                "pregao": chamada_id,
            },
            "restrito_escola": relatorios_usuario_eh_consulta_escola(request),
            "escola_vinculada": relatorios_escola_vinculada_usuario(request),
        },
    )
