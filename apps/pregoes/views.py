from decimal import Decimal, InvalidOperation
from datetime import date
import base64
import binascii
import hashlib
import hmac
import json
import re
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.core import signing
from django.core.exceptions import ValidationError
from django.core.paginator import Paginator
from django.db import IntegrityError, transaction
from django.db.models.deletion import ProtectedError
from django.db.models import Q, Sum
from django.shortcuts import get_object_or_404, redirect, render
from django.urls import reverse
from django.utils import timezone
from django.views.decorators.cache import never_cache
from django.views.decorators.http import require_GET, require_POST

from django.http import HttpResponse, JsonResponse
from apps.cadastros.models import Escola, Item, validar_cnpj
from .forms import OrdenadorDespesasForm, PregaoForm
from .itens import (itens_com_quantitativo, itens_operacionais, quantitativos_validos,
                    remover_residuos_sem_vinculos)

from io import BytesIO
from copy import deepcopy
from pathlib import Path

from django.conf import settings
from docx import Document

def paginar_queryset(request, queryset, por_pagina=25):
    paginator = Paginator(queryset, por_pagina)
    numero_pagina = request.GET.get("page")
    return paginator.get_page(numero_pagina)


from .models import (
    Pregao,
    PregaoItem,
    PregaoFornecedor,
    PregaoMunicipio,
    QuantitativoEscola,
    QuantitativoPregao,
    PropostaInicialItem,
    PropostaDigitalLink,
    PropostaDigital,
)



def _substituir_texto_celula_preservando_rotulo(cell, valor, rotulo=None):
    """
    Preenche uma célula do modelo mantendo o rótulo em negrito quando existir.
    """
    valor = str(valor or "").strip() or "-"

    paragraph = cell.paragraphs[0]

    if rotulo:
        # Mantém o primeiro run (rótulo) do modelo e substitui apenas o conteúdo.
        if not paragraph.runs:
            run_rotulo = paragraph.add_run(rotulo)
            run_rotulo.bold = True
            paragraph.add_run(f" {valor}")
            return

        paragraph.runs[0].text = rotulo
        paragraph.runs[0].bold = True

        if len(paragraph.runs) >= 2:
            paragraph.runs[1].text = f" {valor}"
            for run in paragraph.runs[2:]:
                run.text = ""
        else:
            paragraph.add_run(f" {valor}")
    else:
        if paragraph.runs:
            paragraph.runs[0].text = valor
            for run in paragraph.runs[1:]:
                run.text = ""
        else:
            paragraph.add_run(valor)


def _preencher_tabela_fornecedor(table, fornecedor):
    _substituir_texto_celula_preservando_rotulo(
        table.cell(0, 1),
        fornecedor.razao_social,
    )
    _substituir_texto_celula_preservando_rotulo(
        table.cell(1, 1),
        fornecedor.cnpj,
    )
    _substituir_texto_celula_preservando_rotulo(
        table.cell(2, 1),
        fornecedor.endereco,
    )
    _substituir_texto_celula_preservando_rotulo(
        table.cell(3, 1),
        fornecedor.representante_legal,
        "NOME:",
    )
    _substituir_texto_celula_preservando_rotulo(
        table.cell(4, 1),
        fornecedor.cpf_representante,
        "CPF:",
    )
    identidade = fornecedor.rg_representante or ""
    orgao = fornecedor.orgao_expedidor_representante or ""

    if identidade and orgao:
        identidade_completa = f"{identidade} - {orgao}"
    else:
        identidade_completa = identidade or orgao

    _substituir_texto_celula_preservando_rotulo(
        table.cell(5, 1),
        identidade_completa,
        "IDENTIDADE:",
    )
    _substituir_texto_celula_preservando_rotulo(
        table.cell(6, 1),
        fornecedor.telefone,
    )


@login_required
def relacao_fornecedores_word(request, pregao_id):
    pregao = get_object_or_404(Pregao, id=pregao_id)

    # Este documento é exclusivo dos Pregões Presenciais.
    if not pregao.eh_pregao_presencial:
        messages.error(
            request,
            "A Relação de Fornecedores está disponível somente para Pregões Presenciais.",
        )
        return redirect("pregoes:pregoes")

    fornecedores_pregao = list(
        PregaoFornecedor.objects.filter(
            pregao=pregao,
            ativo_no_pregao=True,
        )
        .select_related("fornecedor")
        .order_by("ordem_inicial", "fornecedor__razao_social")
    )

    if not fornecedores_pregao:
        messages.warning(
            request,
            "Não há fornecedores cadastrados para este pregão.",
        )
        return redirect("pregoes:pregoes")

    caminho_modelo = (
        Path(settings.BASE_DIR)
        / "templates"
        / "documentos"
        / "modelo_relacao_fornecedores_pregao.docx"
    )

    if not caminho_modelo.exists():
        messages.error(
            request,
            "O modelo Word da Relação de Fornecedores não foi encontrado no servidor.",
        )
        return redirect("pregoes:pregoes")

    document = Document(caminho_modelo)

    if not document.tables:
        messages.error(
            request,
            "O modelo Word da Relação de Fornecedores não possui a tabela esperada.",
        )
        return redirect("pregoes:pregoes")

    tabela_modelo = document.tables[0]

    # Guarda uma cópia da tabela original antes do preenchimento.
    tabela_xml_modelo = deepcopy(tabela_modelo._tbl)

    # Primeiro fornecedor usa a própria tabela existente no modelo.
    _preencher_tabela_fornecedor(
        tabela_modelo,
        fornecedores_pregao[0].fornecedor,
    )

    # Os demais fornecedores recebem uma cópia idêntica da tabela do modelo.
    elemento_anterior = tabela_modelo._tbl

    for vinculo in fornecedores_pregao[1:]:
        # Espaço entre as tabelas.
        paragrafo_espaco = document.add_paragraph()
        elemento_anterior.addnext(paragrafo_espaco._p)
        elemento_anterior = paragrafo_espaco._p

        nova_tabela_xml = deepcopy(tabela_xml_modelo)
        elemento_anterior.addnext(nova_tabela_xml)
        elemento_anterior = nova_tabela_xml

        # Localiza a tabela recém-inserida para preencher seus dados.
        nova_tabela = document.tables[-1]
        _preencher_tabela_fornecedor(
            nova_tabela,
            vinculo.fornecedor,
        )

    arquivo = BytesIO()
    document.save(arquivo)
    arquivo.seek(0)

    nome_arquivo = (
        f"Relacao_Fornecedores_Pregao_{pregao.numero}_{pregao.ano}.docx"
        .replace("/", "-")
        .replace("\\", "-")
    )

    response = HttpResponse(
        arquivo.getvalue(),
        content_type=(
            "application/vnd.openxmlformats-officedocument."
            "wordprocessingml.document"
        ),
    )
    response["Content-Disposition"] = f'attachment; filename="{nome_arquivo}"'

    return response



def _filtro_tipo_certame(request):
    """Normaliza o filtro da listagem, sem alterar o formulário de cadastro."""
    tipo = request.GET.get("tipo_certame", "todos")
    if tipo in (Pregao.TIPO_PREGAO_PRESENCIAL, Pregao.TIPO_CHAMADA_PUBLICA):
        return tipo
    return "todos"


def _status_atual_certame(pregao):
    """Usa a mesma regra do Resultado da Chamada Pública, sem gravar status."""
    if pregao.tipo_certame != Pregao.TIPO_CHAMADA_PUBLICA:
        return pregao.status
    # Importação local evita dependência circular no carregamento dos apps.
    from apps.documentos.views import calcular_status_chamada_publica

    return calcular_status_chamada_publica(pregao)


def _certame_para_exibicao(pregao):
    """Cópia para o template: nunca modifica a instância usada para salvar."""
    if pregao is None or pregao.tipo_certame != Pregao.TIPO_CHAMADA_PUBLICA:
        return pregao
    from copy import copy

    exibicao = copy(pregao)
    exibicao.status = _status_atual_certame(pregao)
    return exibicao


def _certames_para_exibicao(certames):
    return [_certame_para_exibicao(certame) for certame in certames]


def _cadastro_certame_editavel(tipo_certame, status_gravado, status_atual):
    """Chamadas Públicas podem ser corrigidas inclusive após a finalização."""
    permitidos = (Pregao.STATUS_NAO_INICIADO, Pregao.STATUS_EM_ANDAMENTO)
    if tipo_certame == Pregao.TIPO_CHAMADA_PUBLICA:
        permitidos += (Pregao.STATUS_FINALIZADO,)
    return status_gravado in permitidos and status_atual in permitidos


def _form_edicao_certame(request, pregao, edicao_protegida):
    form = PregaoForm(request.POST if request.method == "POST" else None, instance=pregao)
    if edicao_protegida:
        # Não permite converter o tipo de um processo que já começou.
        form.fields["tipo_certame"].disabled = True
        # Fornecedores/municípios já vinculados devem continuar selecionáveis,
        # mesmo se foram inativados posteriormente no cadastro geral.
        for campo in ("municipios", "fornecedores"):
            campo_form = form.fields[campo]
            atuais = getattr(pregao, campo).all().values_list("pk", flat=True)
            consulta = campo_form.queryset
            campo_form.queryset = (consulta | consulta.model._default_manager.filter(pk__in=atuais)).distinct()
    return form


def _vinculos_cadastro_com_historico(pregao, fornecedores_ids, municipios_ids):
    """Detecta dependências do certame em outros registros antes de remover vínculos.

    Inclui propostas, lances, resultados, reserva, contratos e quantitativos
    escolares; também considera outras relações diretas existentes nos apps.
    Registros cancelados são preservados como histórico.
    """
    if not fornecedores_ids and not municipios_ids:
        return False, False
    modelo_fornecedor = PregaoFornecedor._meta.get_field("fornecedor").related_model
    modelo_municipio = PregaoMunicipio._meta.get_field("municipio").related_model
    fornecedor_com_historico = False
    municipio_com_historico = False
    for relacao in Pregao._meta.related_objects:
        if not (relacao.one_to_many or relacao.one_to_one):
            continue
        modelo = relacao.related_model
        if modelo in (PregaoFornecedor, PregaoMunicipio):
            continue
        condicoes_fornecedor = Q()
        condicoes_municipio = Q()
        for campo in modelo._meta.concrete_fields:
            if not campo.is_relation or not (campo.many_to_one or campo.one_to_one):
                continue
            if fornecedores_ids and campo.related_model is modelo_fornecedor:
                condicoes_fornecedor |= Q(**{f"{campo.attname}__in": fornecedores_ids})
            if municipios_ids and campo.related_model is Escola:
                condicoes_municipio |= Q(**{f"{campo.name}__municipio_id__in": municipios_ids})
            if municipios_ids and campo.related_model is modelo_municipio:
                condicoes_municipio |= Q(**{f"{campo.attname}__in": municipios_ids})
        consulta = modelo._base_manager.filter(**{relacao.field.attname: pregao.pk})
        if condicoes_fornecedor and not fornecedor_com_historico:
            fornecedor_com_historico = consulta.filter(condicoes_fornecedor).exists()
        if condicoes_municipio and not municipio_com_historico:
            municipio_com_historico = consulta.filter(condicoes_municipio).exists()
        if fornecedor_com_historico and municipio_com_historico:
            break
    # Propostas digitais ainda não importadas não têm FK para o fornecedor.
    if fornecedores_ids and not fornecedor_com_historico:
        hashes = [hashlib.sha256(_somente_digitos(cnpj).encode("utf-8")).hexdigest()
                  for cnpj in modelo_fornecedor._base_manager.filter(pk__in=fornecedores_ids)
                  .values_list("cnpj", flat=True) if _somente_digitos(cnpj)]
        fornecedor_com_historico = PropostaDigital.objects.filter(
            pregao=pregao, cnpj_hash__in=hashes,
        ).exists()
    return fornecedor_com_historico, municipio_com_historico


def _salvar_edicao_certame_protegida(form, pregao, user):
    """Atualiza por diferença, sem recriar os vínculos que permanecem."""
    municipios = set(form.cleaned_data["municipios"].values_list("pk", flat=True))
    fornecedores = list(form.cleaned_data["fornecedores"])
    fornecedores_ids = {fornecedor.pk for fornecedor in fornecedores}
    vinculos_municipios = list(PregaoMunicipio.objects.select_for_update().filter(pregao=pregao))
    vinculos_fornecedores = list(PregaoFornecedor.objects.select_for_update().filter(pregao=pregao))
    atuais_municipios = {v.municipio_id for v in vinculos_municipios}
    atuais_fornecedores = {v.fornecedor_id for v in vinculos_fornecedores}
    removidos_municipios = atuais_municipios - municipios
    removidos_fornecedores = atuais_fornecedores - fornecedores_ids
    fornecedor_com_historico, municipio_com_historico = _vinculos_cadastro_com_historico(
        pregao, removidos_fornecedores, removidos_municipios,
    )
    if fornecedor_com_historico:
        form.add_error("fornecedores", "Não é possível remover fornecedor com proposta, lance, adjudicação, reserva, contrato ou outro histórico neste certame.")
    if municipio_com_historico:
        form.add_error("municipios", "Não é possível remover município com quantitativo escolar, contrato ou outro histórico neste certame.")
    if fornecedor_com_historico or municipio_com_historico:
        return False

    # O formulário atual recria todos os vínculos em save(commit=True).
    # Salva somente os campos do certame e sincroniza os vínculos por diferença.
    pregao = form.save(commit=False, user=user)
    pregao.save()
    if removidos_municipios:
        PregaoMunicipio.objects.filter(pregao=pregao, municipio_id__in=removidos_municipios).delete()
    if removidos_fornecedores:
        PregaoFornecedor.objects.filter(pregao=pregao, fornecedor_id__in=removidos_fornecedores).delete()
    for municipio_id in sorted(municipios - atuais_municipios):
        PregaoMunicipio.objects.create(pregao=pregao, municipio_id=municipio_id)
    ordem = max((v.ordem_inicial or 0 for v in vinculos_fornecedores), default=0)
    for fornecedor in fornecedores:
        if fornecedor.pk not in atuais_fornecedores:
            ordem += 1
            PregaoFornecedor.objects.create(pregao=pregao, fornecedor=fornecedor,
                                            ordem_inicial=ordem, ativo_no_pregao=True)
    return True


def _pagina_certames_cadastrados(request, tipo):
    queryset = Pregao.objects.all()
    if tipo != "todos":
        queryset = queryset.filter(tipo_certame=tipo)
    queryset = queryset.prefetch_related("municipios", "fornecedores").order_by(
        "-ano", "-numero", "-pk"
    )
    pagina = paginar_queryset(request, queryset)
    # Calcula apenas os registros da página exibida, preservando a paginação
    # e o filtro dinâmico por tipo do cadastro.
    certames = []
    for original in pagina.object_list:
        exibicao = _certame_para_exibicao(original)
        exibicao.pode_editar_cadastro = _cadastro_certame_editavel(
            original.tipo_certame, original.status, exibicao.status,
        )
        certames.append(exibicao)
    pagina.object_list = certames
    return pagina


@login_required
def pregoes(request):
    filtro_tipo_certame = _filtro_tipo_certame(request)
    if request.method == "POST":
        form = PregaoForm(request.POST)

        if form.is_valid():
            form.save(user=request.user)
            messages.success(request, "Certame cadastrado com sucesso.")
            return redirect(f"{reverse('pregoes:pregoes')}?tipo_certame={filtro_tipo_certame}")

        messages.error(request, "Verifique os dados informados no formulário.")
    else:
        form = PregaoForm()

    pregoes_pagina = _pagina_certames_cadastrados(request, filtro_tipo_certame)

    return render(
        request,
        "pregoes/pregoes.html",
        {
            "form": form,
            "pregoes": pregoes_pagina,
            "modo_edicao": False,
            "pregao_edicao": None,
            "filtro_tipo_certame": filtro_tipo_certame,
        },
    )


@login_required
@transaction.atomic
def editar_pregao(request, pregao_id):
    filtro_tipo_certame = _filtro_tipo_certame(request)
    url_lista = f"{reverse('pregoes:pregoes')}?tipo_certame={filtro_tipo_certame}"
    consulta = Pregao.objects.select_for_update() if request.method == "POST" else Pregao.objects.all()
    pregao = get_object_or_404(consulta, id=pregao_id)
    status_atual = _status_atual_certame(pregao)

    if not _cadastro_certame_editavel(pregao.tipo_certame, pregao.status, status_atual):
        messages.error(request, "Este certame não pode ser editado porque já está finalizado.")
        return redirect(url_lista)

    # Considera tanto o status persistido quanto o calculado. Uma Chamada
    # Pública finalizada nunca deve passar pelo save que recria os vínculos.
    edicao_protegida = any(
        status != Pregao.STATUS_NAO_INICIADO
        for status in (pregao.status, status_atual)
    )
    edicao_chamada_finalizada = (
        pregao.tipo_certame == Pregao.TIPO_CHAMADA_PUBLICA
        and Pregao.STATUS_FINALIZADO in (pregao.status, status_atual)
    )
    form = _form_edicao_certame(request, pregao, edicao_protegida)
    if request.method == "POST":
        if form.is_valid():
            if edicao_protegida:
                salvo = _salvar_edicao_certame_protegida(form, pregao, request.user)
            else:
                form.save(user=request.user)
                salvo = True
            if salvo:
                messages.success(request, "Certame atualizado com sucesso.")
                return redirect(url_lista)
        messages.error(request, "Verifique os dados informados no formulário.")

    pregoes_pagina = _pagina_certames_cadastrados(request, filtro_tipo_certame)
    return render(
        request,
        "pregoes/pregoes.html",
        {
            "form": form,
            "pregoes": pregoes_pagina,
            "modo_edicao": True,
            "pregao_edicao": pregao,
            "edicao_protegida": edicao_protegida,
            "edicao_chamada_finalizada": edicao_chamada_finalizada,
            "filtro_tipo_certame": filtro_tipo_certame,
        },
    )


@login_required
def editar_ordenador_despesas(request, pregao_id):
    """
    Permite cadastrar/alterar somente Nome, RG e CPF do ordenador de despesas.

    Esta edição permanece disponível para certames em qualquer status porque
    não altera dados da disputa, quantitativos, fornecedores, municípios ou
    resultados do certame.
    """
    pregao = get_object_or_404(Pregao, id=pregao_id)

    if request.method == "POST":
        form = OrdenadorDespesasForm(request.POST, instance=pregao)

        if form.is_valid():
            form.save()
            messages.success(
                request,
                "Dados do ordenador de despesas atualizados com sucesso.",
            )
            return redirect("pregoes:pregoes")

        messages.error(
            request,
            "Verifique os dados informados para o ordenador de despesas.",
        )
    else:
        form = OrdenadorDespesasForm(instance=pregao)

    return render(
        request,
        "pregoes/ordenador_despesas.html",
        {
            "form": form,
            "pregao": _certame_para_exibicao(pregao),
        },
    )


def _converter_quantidade_digitada(valor, valor_atual=None):
    """
    Converte quantidades digitadas aceitando padrão brasileiro e o formato
    técnico usado pelo próprio SIGA.

    Exemplos:
    1442 -> 1442
    1.442 -> 1442
    1.442,500 -> 1442.500
    1442,500 -> 1442.500
    1,442 -> 1.442
    1442.500 -> 1442.500

    Se o valor já veio preenchido pelo próprio sistema e não foi alterado,
    preserva exatamente o Decimal existente.
    """
    texto = str(valor or "").strip()
    texto = texto.replace("\xa0", "").replace(" ", "")

    if not texto:
        return None

    if valor_atual is not None:
        try:
            atual = Decimal(str(valor_atual))
            if texto in {str(atual), format(atual, "f")}:
                return atual
        except (InvalidOperation, ValueError, TypeError):
            pass

    if not re.fullmatch(r"[+-]?[0-9][0-9.,]*", texto):
        raise InvalidOperation

    sinal = ""
    if texto[0] in "+-":
        sinal = texto[0]
        texto = texto[1:]

    if "," in texto:
        # Padrão brasileiro: ponto = milhar, vírgula = decimal.
        if texto.count(",") > 1:
            raise InvalidOperation

        parte_inteira, parte_decimal = texto.split(",", 1)

        if "." in parte_decimal:
            raise InvalidOperation

        parte_inteira = parte_inteira.replace(".", "") or "0"
        normalizado = parte_inteira

        if parte_decimal:
            normalizado += "." + parte_decimal

    elif "." in texto:
        partes = texto.split(".")

        if len(partes) > 2:
            # Ex.: 1.234.567
            if not partes[0] or not all(
                grupo.isdigit() and len(grupo) == 3
                for grupo in partes[1:]
            ):
                raise InvalidOperation
            normalizado = "".join(partes)

        else:
            esquerda, direita = partes

            if not esquerda or not direita:
                raise InvalidOperation

            # Ex.: 1.442 / 12.345 / 123.456 = separador de milhar.
            # Ex.: 1442.500 = representação decimal técnica.
            if len(esquerda) <= 3 and len(direita) == 3:
                normalizado = esquerda + direita
            else:
                normalizado = texto

    else:
        normalizado = texto

    return Decimal(sinal + normalizado)



def _certame_permite_alterar_quantitativos(pregao):
    """
    Pregão Presencial: quantitativos somente antes do início.
    Chamada Pública: quantitativos podem ser incluídos/alterados em qualquer status.
    """
    return bool(
        pregao
        and (
            pregao.tipo_certame == Pregao.TIPO_CHAMADA_PUBLICA
            or pregao.status == Pregao.STATUS_NAO_INICIADO
        )
    )


def _certame_permite_alterar_media_precos(pregao):
    """
    Mantém a regra atual do Pregão Presencial (não iniciado/em andamento)
    e libera a Chamada Pública em qualquer status, inclusive finalizada.
    """
    return bool(
        pregao
        and (
            pregao.tipo_certame == Pregao.TIPO_CHAMADA_PUBLICA
            or pregao.status in [
                Pregao.STATUS_NAO_INICIADO,
                Pregao.STATUS_EM_ANDAMENTO,
            ]
        )
    )

def _pode_substituir_item_certame(user):
    return _perfil_usuario_atual(user) == "administrador"


def _vinculo_impede_substituicao(modelo, ids, permitidos=()):
    """Bloqueia vínculos dependentes, inclusive os de outros aplicativos."""
    if not ids:
        return False
    for relacao in modelo._meta.related_objects:
        if not (relacao.one_to_many or relacao.one_to_one):
            continue
        if relacao.related_model in permitidos:
            continue
        if relacao.related_model._base_manager.filter(
            **{f"{relacao.field.attname}__in": ids}
        ).exists():
            return True
    return False


def _dados_substituicao_item(pregao, item_id, destino_id=None, bloquear=False):
    if pregao.tipo_certame != Pregao.TIPO_PREGAO_PRESENCIAL or pregao.status not in (
        Pregao.STATUS_NAO_INICIADO, Pregao.STATUS_EM_ANDAMENTO,
    ):
        raise ValidationError("Substituição disponível somente para Pregão Presencial não iniciado ou em andamento.")

    def consulta(modelo):
        qs = modelo.objects.all()
        return qs.select_for_update() if bloquear else qs

    origem = consulta(Item).filter(pk=item_id).first()
    if origem is None:
        raise ValidationError("Produto de origem não encontrado.")
    total = consulta(QuantitativoPregao).filter(pregao=pregao, item_id=item_id).first()
    if total is None or total.quantidade <= 0:
        raise ValidationError("O produto não possui quantitativo positivo neste certame.")
    escolas = list(consulta(QuantitativoEscola).filter(pregao=pregao, item_id=item_id).order_by("pk"))
    pi = consulta(PregaoItem).filter(pregao=pregao, item_id=item_id).first()
    propostas = []
    if pi is None:
        if pregao.status == Pregao.STATUS_EM_ANDAMENTO:
            raise ValidationError("Item da execução não encontrado. Nenhuma alteração foi realizada.")
    else:
        if pi.status not in (PregaoItem.STATUS_PENDENTE, PregaoItem.STATUS_EM_DISPUTA):
            raise ValidationError("O item já foi concluído e não pode ser substituído.")
        if pi.menor_lance is not None or pi.fornecedor_vencedor_id or pi.encerrado_em:
            raise ValidationError("O item possui histórico de disputa ou encerramento.")
        if _vinculo_impede_substituicao(PregaoItem, [pi.pk], (PropostaInicialItem,)):
            raise ValidationError("O item possui lances, desistências, resultados, benefícios ME/EPP ou outros vínculos que impedem a substituição.")
        propostas = list(consulta(PropostaInicialItem).filter(pregao_item=pi).order_by("pk"))
        if any(prop.pregao_id != pregao.pk for prop in propostas):
            raise ValidationError("Há propostas com vínculo inconsistente. Confira o certame.")
        if pi.quantidade_total != total.quantidade:
            raise ValidationError("O quantitativo da execução diverge do quantitativo do certame. Confira antes de substituir.")
    if _vinculo_impede_substituicao(QuantitativoPregao, [total.pk]) or _vinculo_impede_substituicao(QuantitativoEscola, [q.pk for q in escolas]):
        raise ValidationError("Há contratos ou outros registros vinculados aos quantitativos. A substituição foi bloqueada.")

    destino = None
    if destino_id is not None:
        destino = consulta(Item).filter(pk=destino_id, ativo=True).first()
        if destino is None or destino.pk == origem.pk:
            raise ValidationError("Selecione outro produto ativo do cadastro.")
        if origem.unidade_medida != destino.unidade_medida:
            raise ValidationError("Os produtos precisam ter a mesma unidade de medida para preservar os quantitativos.")
        if any(modelo.objects.filter(pregao=pregao, item_id=destino.pk).exists()
               for modelo in (QuantitativoPregao, QuantitativoEscola, PregaoItem)):
            raise ValidationError("O produto correto já possui vínculo com este certame. A operação não mescla itens.")
    return origem, total, escolas, pi, propostas, destino


def _assinatura_substituicao(pregao, dados):
    origem, total, escolas, pi, propostas, destino = dados
    def produto(item):
        return [item.pk, item.nome_item, str(item.unidade_medida), item.descricao, item.ativo] if item else None
    # Snapshot: uma conferência antiga não pode aprovar dados alterados posteriormente.
    estrutura = [pregao.pk, pregao.status, produto(origem), produto(destino),
        [total.pk, str(total.quantidade)],
        [[q.pk, q.escola_id, str(q.quantidade)] for q in escolas],
        [pi.pk, pi.ordem, pi.status, str(pi.media_preco), str(pi.quantidade_total)] if pi else None,
        [[prop.pk, prop.fornecedor_id, prop.participa, prop.marca, str(prop.preco_inicial)] for prop in propostas]]
    return hashlib.sha256(json.dumps(estrutura, ensure_ascii=False, default=str).encode("utf-8")).hexdigest()


def _substituir_item_certame(request, pregao_id, item_id):
    """Fluxo administrativo dentro da rota já existente de quantitativos."""
    if not _pode_substituir_item_certame(request.user):
        return HttpResponse("Acesso permitido somente a administradores.", status=403)
    url_voltar = f"{reverse('pregoes:quantitativo_pregao')}?pregao={pregao_id}"
    url_revisar = f"{url_voltar}&substituir={item_id}"
    pregao = get_object_or_404(Pregao, pk=pregao_id)
    try:
        if request.method == "POST" and request.POST.get("etapa") == "confirmar":
            justificativa = request.POST.get("justificativa", "").strip()
            if not justificativa or len(justificativa) > 2000 or request.POST.get("conferido") != "sim":
                raise ValidationError("Confirme a conferência com o edital e informe uma justificativa de até 2.000 caracteres.")
            try:
                token = signing.loads(request.POST.get("token_substituicao", ""), salt="siga.substituicao.item.v1", max_age=1800)
            except signing.BadSignature:
                raise ValidationError("A conferência expirou ou é inválida. Revise novamente.")
            if token.get("pregao") != pregao.pk or token.get("origem") != item_id or token.get("usuario") != request.user.pk:
                raise ValidationError("Confirmação incompatível com o item ou usuário.")
            with transaction.atomic():
                pregao = Pregao.objects.select_for_update().get(pk=pregao.pk)
                dados = _dados_substituicao_item(pregao, item_id, token["destino"], bloquear=True)
                if not hmac.compare_digest(token["assinatura"], _assinatura_substituicao(pregao, dados)):
                    raise ValidationError("Os dados mudaram após a conferência. Revise novamente.")
                origem, total, escolas, pi, propostas, destino = dados
                agora = timezone.now()
                # Altera somente as FKs do produto: IDs dos registros, ordem,
                # quantidade, média e propostas permanecem intactos.
                QuantitativoPregao.objects.filter(pk=total.pk).update(item_id=destino.pk, atualizado_em=agora)
                QuantitativoEscola.objects.filter(pk__in=[q.pk for q in escolas]).update(item_id=destino.pk, atualizado_em=agora)
                if pi:
                    PregaoItem.objects.filter(pk=pi.pk).update(item_id=destino.pk)
                # O registro de auditoria integra a mesma transação. Se falhar,
                # nenhuma substituição será gravada.
                from apps.auditoria.models import RegistroAuditoria
                RegistroAuditoria.objects.create(
                    usuario=request.user,
                    usuario_nome=(request.user.get_full_name() or request.user.get_username())[:255],
                    usuario_username=request.user.get_username()[:150],
                    acao=RegistroAuditoria.ACAO_EDICAO, modulo="pregoes",
                    descricao=f"Substituição de item do certame {pregao}: {origem.nome_item} → {destino.nome_item}. Justificativa: {justificativa}",
                    objeto_tipo="PregaoItem" if pi else "QuantitativoPregao",
                    objeto_id=str(pi.pk if pi else total.pk), objeto_repr=str(pregao)[:255],
                    metodo="POST", caminho=request.path[:500], view_name="pregoes:quantitativo_pregao",
                    dados={"operacao": "substituir_item_certame", "pregao_id": pregao.pk,
                           "item_anterior_id": origem.pk, "item_anterior_nome": origem.nome_item,
                           "item_novo_id": destino.pk, "item_novo_nome": destino.nome_item,
                           "pregao_item_id": pi.pk if pi else None, "ordem": pi.ordem if pi else None,
                           "quantitativo_id": total.pk, "quantidade": str(total.quantidade),
                           "media_preco": str(pi.media_preco) if pi and pi.media_preco is not None else None,
                           "escolas": [{"id": q.pk, "escola_id": q.escola_id, "quantidade": str(q.quantidade)} for q in escolas],
                           "propostas_ids": [prop.pk for prop in propostas], "justificativa": justificativa},
                )
            messages.success(request, f"Item substituído: {origem.nome_item} → {destino.nome_item}. Quantitativos, média, propostas e ordem preservados. Atualize as telas da execução antes de retomar a disputa.")
            return redirect(url_voltar)

        destino_id = None
        if request.method == "POST":
            if request.POST.get("etapa") != "revisar":
                raise ValidationError("Etapa de substituição inválida.")
            try:
                destino_id = int(request.POST.get("destino", ""))
            except (ValueError, TypeError):
                raise ValidationError("Selecione o produto correto.")
        dados = _dados_substituicao_item(pregao, item_id, destino_id)
        origem, total, escolas, pi, propostas, destino = dados
        ocupados = set()
        for modelo in (QuantitativoPregao, QuantitativoEscola, PregaoItem):
            ocupados.update(modelo.objects.filter(pregao=pregao).values_list("item_id", flat=True))
        opcoes = Item.objects.filter(ativo=True, unidade_medida=origem.unidade_medida).exclude(pk__in=ocupados).order_by("nome_item", "pk")
        token = signing.dumps({"pregao": pregao.pk, "origem": origem.pk, "destino": destino.pk,
            "usuario": request.user.pk, "assinatura": _assinatura_substituicao(pregao, dados)}, salt="siga.substituicao.item.v1", compress=True) if destino else ""
        return render(request, "pregoes/substituir_item_certame.html", {
            "pregao": pregao, "origem": origem, "total": total, "escolas": escolas,
            "pi": pi, "propostas": propostas, "destino": destino, "opcoes": opcoes,
            "token_substituicao": token, "url_voltar": url_voltar, "url_revisar": url_revisar,
            "digitais_pendentes": PropostaDigital.objects.filter(pregao=pregao, status=PropostaDigital.STATUS_FINALIZADA).count(),
        })
    except ValidationError as erro:
        messages.error(request, " ".join(erro.messages))
        return redirect(url_revisar if request.method == "POST" else url_voltar)
    except IntegrityError:
        messages.error(request, "Conflito de registros. Nenhuma substituição foi gravada. Confira os dados e tente novamente.")
        return redirect(url_voltar)


@login_required
@transaction.atomic
def quantitativo_pregao(request):
    pode_substituir = _pode_substituir_item_certame(request.user)
    if "substituir" in request.GET:
        try:
            pregao_id = int(request.GET.get("pregao", ""))
            item_id = int(request.GET.get("substituir", ""))
        except (ValueError, TypeError):
            return HttpResponse("Certame ou item inválido.", status=400)
        return _substituir_item_certame(request, pregao_id, item_id)
    filtro = (
        Q(tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA)
        | Q(status=Pregao.STATUS_NAO_INICIADO)
        | Q(tipo_certame=Pregao.TIPO_PREGAO_PRESENCIAL, status=Pregao.STATUS_FINALIZADO)
    )
    if pode_substituir:
        filtro |= Q(tipo_certame=Pregao.TIPO_PREGAO_PRESENCIAL, status=Pregao.STATUS_EM_ANDAMENTO)
    pregoes_lista = (
        Pregao.objects.filter(filtro)
        .prefetch_related("municipios")
        .distinct()
        .order_by("-ano", "-numero")
    )

    pregao_id = request.GET.get("pregao") or request.POST.get("pregao")
    pregao = None
    itens = Item.objects.filter(ativo=True).order_by("nome_item")
    quantitativos_salvos = {}
    somente_leitura = False
    itens_substituiveis = set()

    if pregao_id:
        consulta_pregao = Pregao.objects.select_for_update() if request.method == "POST" else Pregao.objects.all()
        pregao = get_object_or_404(consulta_pregao, id=pregao_id)
        somente_leitura = not _certame_permite_alterar_quantitativos(pregao)
        pregao_finalizado = (
            pregao.tipo_certame == Pregao.TIPO_PREGAO_PRESENCIAL
            and pregao.status == Pregao.STATUS_FINALIZADO
        )
        if somente_leitura and not pregao_finalizado and (not pode_substituir or pregao.tipo_certame != Pregao.TIPO_PREGAO_PRESENCIAL or pregao.status != Pregao.STATUS_EM_ANDAMENTO):
            messages.error(request, "Este certame não está disponível para edição de quantitativos.")
            return redirect("pregoes:quantitativo_pregao")

        quantitativos_salvos = {
            q.item_id: q.quantidade
            for q in QuantitativoPregao.objects.filter(pregao=pregao)
        }
        if somente_leitura:
            itens = Item.objects.filter(pk__in=quantitativos_salvos).order_by("nome_item")
        if pode_substituir and pregao.tipo_certame == Pregao.TIPO_PREGAO_PRESENCIAL and pregao.status in (Pregao.STATUS_NAO_INICIADO, Pregao.STATUS_EM_ANDAMENTO):
            itens_existentes = PregaoItem.objects.filter(pregao=pregao)
            itens_abertos = itens_existentes.filter(
                status__in=(PregaoItem.STATUS_PENDENTE, PregaoItem.STATUS_EM_DISPUTA),
                menor_lance__isnull=True, fornecedor_vencedor__isnull=True,
                encerrado_em__isnull=True, lances__isnull=True,
                desistencias__isnull=True, resultado__isnull=True,
                beneficios_me_epp__isnull=True,
            ).values_list("item_id", flat=True)
            itens_substituiveis = set(quantitativos_salvos).intersection(itens_abertos)
            if pregao.status == Pregao.STATUS_NAO_INICIADO:
                itens_substituiveis.update(set(quantitativos_salvos) - set(itens_existentes.values_list("item_id", flat=True)))

    if request.method == "POST":
        if not pregao:
            messages.error(request, "Selecione um pregão.")
            return redirect("pregoes:quantitativo_pregao")

        if not _certame_permite_alterar_quantitativos(pregao):
            messages.error(
                request,
                "Não é permitido alterar quantitativos de Pregão Presencial já iniciado ou finalizado.",
            )
            return redirect("pregoes:quantitativo_pregao")

        quantidades_digitadas = {}
        erros_validacao = []

        for item in itens:
            quantidade_texto = request.POST.get(
                f"quantidade_{item.id}",
                "",
            ).strip()

            if not quantidade_texto:
                continue

            try:
                quantidade = _converter_quantidade_digitada(
                    quantidade_texto,
                    valor_atual=quantitativos_salvos.get(item.id),
                )
            except (InvalidOperation, ValueError, TypeError):
                erros_validacao.append(
                    f"A quantidade informada para o item '{item.nome_item}' é inválida."
                )
                continue

            if quantidade is not None and quantidade > 0:
                quantidades_digitadas[item.id] = quantidade

        if erros_validacao:
            for erro in erros_validacao:
                messages.error(request, erro)

            quantitativos_salvos = {
                **quantitativos_salvos,
                **quantidades_digitadas,
            }

            return render(
                request,
                "pregoes/quantitativo_pregao.html",
                {
                    "pregoes": _certames_para_exibicao(pregoes_lista),
                    "pregao": _certame_para_exibicao(pregao),
                    "itens": itens,
                    "quantitativos_salvos": quantitativos_salvos,
                    "somente_leitura": somente_leitura,
                    "itens_substituiveis": itens_substituiveis,
                },
            )

        with transaction.atomic():
            QuantitativoPregao.objects.filter(pregao=pregao).delete()

            for item_id, quantidade in quantidades_digitadas.items():
                QuantitativoPregao.objects.create(
                    pregao=pregao,
                    item_id=item_id,
                    quantidade=quantidade,
                )

        if pregao.tipo_certame == Pregao.TIPO_PREGAO_PRESENCIAL:
            garantir_itens_pregao_para_propostas(pregao)

        total_salvos = len(quantidades_digitadas)

        messages.success(
            request,
            f"Quantitativos salvos com sucesso. Itens gravados: {total_salvos}.",
        )
        return redirect(f"{request.path}?pregao={pregao.id}")

    return render(
        request,
        "pregoes/quantitativo_pregao.html",
        {
            "pregoes": _certames_para_exibicao(pregoes_lista),
            "pregao": _certame_para_exibicao(pregao),
            "itens": itens,
            "quantitativos_salvos": quantitativos_salvos,
            "somente_leitura": somente_leitura,
            "itens_substituiveis": itens_substituiveis,
        },
    )


@login_required
@transaction.atomic
def quantitativo_escola(request):
    pregoes_lista = (
        Pregao.objects.filter(
            Q(tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA)
            | Q(status=Pregao.STATUS_NAO_INICIADO)
            | Q(tipo_certame=Pregao.TIPO_PREGAO_PRESENCIAL, status=Pregao.STATUS_FINALIZADO)
        )
        .prefetch_related("municipios")
        .distinct()
        .order_by("-ano", "-numero")
    )

    pregao_id = request.GET.get("pregao") or request.POST.get("pregao")
    escola_id = request.GET.get("escola") or request.POST.get("escola")

    pregao = None
    escola = None
    escolas = Escola.objects.none()
    itens_pregao = []
    quantitativos_salvos = {}
    resumo_itens = []
    somente_leitura = False

    if pregao_id:
        pregao = get_object_or_404(Pregao.objects.select_for_update() if request.method == "POST" else Pregao, id=pregao_id)

        somente_leitura = not _certame_permite_alterar_quantitativos(pregao)
        municipios_ids = pregao.municipios.values_list("id", flat=True)

        escolas = (
            Escola.objects.filter(
                ativo=True,
                municipio_id__in=municipios_ids,
            )
            .select_related("municipio")
            .order_by("nome_escola")
        )

    if escola_id:
        escola = get_object_or_404(Escola, id=escola_id)

    if pregao and escola:
        if not pregao.municipios.filter(id=escola.municipio_id).exists():
            messages.error(
                request,
                "A escola selecionada não pertence aos municípios vinculados a este pregão.",
            )
            return redirect("pregoes:quantitativo_escola")

    if pregao:
        itens_pregao = (
            QuantitativoPregao.objects.filter(pregao=pregao)
            .select_related("item")
            .order_by("item__nome_item")
        )

    if pregao and escola:
        quantitativos_salvos = {
            q.item_id: q.quantidade
            for q in QuantitativoEscola.objects.filter(
                pregao=pregao,
                escola=escola,
            )
        }

        for qp in itens_pregao:
            item = qp.item
            quantidade_total_pregao = qp.quantidade

            quantidade_escola_atual = quantitativos_salvos.get(
                item.id,
                Decimal("0"),
            )

            distribuido_todas_escolas = (
                QuantitativoEscola.objects.filter(
                    pregao=pregao,
                    item=item,
                )
                .aggregate(total=Sum("quantidade"))
                .get("total")
            )

            if distribuido_todas_escolas is None:
                distribuido_todas_escolas = Decimal("0")

            saldo_restante_real = quantidade_total_pregao - distribuido_todas_escolas

            resumo_itens.append(
                {
                    "item": item,
                    "quantidade_total_pregao": quantidade_total_pregao,
                    "quantidade_escola_atual": quantidade_escola_atual,
                    "distribuido_todas_escolas": distribuido_todas_escolas,
                    "saldo_restante_real": saldo_restante_real,
                }
            )

    if request.method == "POST":
        if not pregao or not escola:
            messages.error(request, "Selecione o pregão e a escola.")
            return redirect("pregoes:quantitativo_escola")

        if not _certame_permite_alterar_quantitativos(pregao):
            messages.error(
                request,
                "Não é permitido alterar quantitativos por escola de Pregão Presencial já iniciado ou finalizado.",
            )
            return redirect("pregoes:quantitativo_escola")

        if not pregao.municipios.filter(id=escola.municipio_id).exists():
            messages.error(
                request,
                "A escola selecionada não pertence aos municípios vinculados a este pregão.",
            )
            return redirect("pregoes:quantitativo_escola")

        quantidades_digitadas = {}
        erros_validacao = []

        for qp in itens_pregao:
            item = qp.item
            quantidade_texto = request.POST.get(
                f"quantidade_{item.id}",
                "",
            ).strip()

            if not quantidade_texto:
                continue

            try:
                quantidade_nova = _converter_quantidade_digitada(
                    quantidade_texto,
                    valor_atual=quantitativos_salvos.get(item.id),
                )
            except (InvalidOperation, ValueError, TypeError):
                erros_validacao.append(
                    f"A quantidade informada para o item '{item.nome_item}' é inválida."
                )
                continue

            if quantidade_nova is None or quantidade_nova <= 0:
                continue

            quantidade_total_pregao = qp.quantidade

            soma_outras_escolas = (
                QuantitativoEscola.objects.filter(
                    pregao=pregao,
                    item=item,
                )
                .exclude(escola=escola)
                .aggregate(total=Sum("quantidade"))
                .get("total")
            )

            if soma_outras_escolas is None:
                soma_outras_escolas = Decimal("0")

            soma_final = soma_outras_escolas + quantidade_nova

            if soma_final > quantidade_total_pregao:
                saldo_permitido_para_esta_escola = (
                    quantidade_total_pregao - soma_outras_escolas
                )

                erros_validacao.append(
                    f"O item '{item.nome_item}' ultrapassou o total do pregão. "
                    f"Total do pregão: {quantidade_total_pregao}. "
                    f"Quantidade máxima permitida para esta escola: "
                    f"{saldo_permitido_para_esta_escola}."
                )
            else:
                quantidades_digitadas[item.id] = quantidade_nova

        if erros_validacao:
            for erro in erros_validacao:
                messages.error(request, erro)

            resumo_itens = []

            for qp in itens_pregao:
                item = qp.item
                quantidade_total_pregao = qp.quantidade

                quantidade_escola_atual = quantidades_digitadas.get(
                    item.id,
                    quantitativos_salvos.get(item.id, Decimal("0")),
                )

                distribuido_todas_escolas = (
                    QuantitativoEscola.objects.filter(
                        pregao=pregao,
                        item=item,
                    )
                    .exclude(escola=escola)
                    .aggregate(total=Sum("quantidade"))
                    .get("total")
                )

                if distribuido_todas_escolas is None:
                    distribuido_todas_escolas = Decimal("0")

                distribuido_todas_escolas = (
                    distribuido_todas_escolas + quantidade_escola_atual
                )
                saldo_restante_real = (
                    quantidade_total_pregao - distribuido_todas_escolas
                )

                resumo_itens.append(
                    {
                        "item": item,
                        "quantidade_total_pregao": quantidade_total_pregao,
                        "quantidade_escola_atual": quantidade_escola_atual,
                        "distribuido_todas_escolas": distribuido_todas_escolas,
                        "saldo_restante_real": saldo_restante_real,
                    }
                )

            return render(
                request,
                "pregoes/quantitativo_escola.html",
                {
                    "pregoes": _certames_para_exibicao(pregoes_lista),
                    "escolas": escolas,
                    "pregao": _certame_para_exibicao(pregao),
                    "escola": escola,
                    "itens_pregao": itens_pregao,
                    "quantitativos_salvos": quantidades_digitadas,
                    "resumo_itens": resumo_itens,
                    "somente_leitura": somente_leitura,
                },
            )

        itens_preservados_por_vinculo = []

        with transaction.atomic():
            # Preserva os IDs dos QuantitativoEscola já existentes.
            # Eles podem estar vinculados a contratos por FK PROTECT.
            quantitativos_existentes = {
                quantitativo.item_id: quantitativo
                for quantitativo in (
                    QuantitativoEscola.objects.select_for_update()
                    .filter(
                        pregao=pregao,
                        escola=escola,
                    )
                    .select_related("item")
                )
            }

            # Atualiza os registros existentes e cria somente os novos.
            for item_id, quantidade in quantidades_digitadas.items():
                quantitativo_existente = quantitativos_existentes.get(item_id)

                if quantitativo_existente:
                    if quantitativo_existente.quantidade != quantidade:
                        quantitativo_existente.quantidade = quantidade
                        quantitativo_existente.save(
                            update_fields=["quantidade", "atualizado_em"]
                        )
                else:
                    QuantitativoEscola.objects.create(
                        pregao=pregao,
                        escola=escola,
                        item_id=item_id,
                        quantidade=quantidade,
                    )

            # Campo vazio significa remover o item desta escola.
            # Se houver contrato/histórico protegido, preserva o registro
            # em vez de gerar erro 500.
            itens_para_remover = set(quantitativos_existentes) - set(
                quantidades_digitadas
            )

            for item_id in itens_para_remover:
                quantitativo = quantitativos_existentes[item_id]

                try:
                    # Savepoint individual para que um PROTECT não invalide
                    # as demais inclusões/alterações do salvamento.
                    with transaction.atomic():
                        quantitativo.delete()
                except ProtectedError:
                    itens_preservados_por_vinculo.append(
                        quantitativo.item.nome_item
                    )

        total_salvos = len(quantidades_digitadas)

        messages.success(
            request,
            f"Quantitativos da escola salvos com sucesso. Itens gravados/atualizados: {total_salvos}.",
        )

        if itens_preservados_por_vinculo:
            nomes_itens = ", ".join(
                sorted(set(itens_preservados_por_vinculo))
            )
            messages.warning(
                request,
                "Os seguintes itens não foram removidos porque seus quantitativos "
                "já estão vinculados a contratos ou a outros registros protegidos: "
                f"{nomes_itens}. As demais alterações foram salvas normalmente.",
            )

        return redirect(
            f"{request.path}?pregao={pregao.id}&escola={escola.id}"
        )

    return render(
        request,
        "pregoes/quantitativo_escola.html",
        {
            "pregoes": _certames_para_exibicao(pregoes_lista),
            "escolas": escolas,
            "pregao": _certame_para_exibicao(pregao),
            "escola": escola,
            "itens_pregao": itens_pregao,
            "quantitativos_salvos": quantitativos_salvos,
            "resumo_itens": resumo_itens,
            "somente_leitura": somente_leitura,
        },
    )


def usuario_eh_consulta_escola(request):
    perfil = getattr(request.user, "perfil_acesso", None)

    return bool(
        request.user.is_authenticated
        and perfil
        and perfil.perfil == "consulta_escola"
    )


def obter_escola_consulta_usuario(request):
    perfil = getattr(request.user, "perfil_acesso", None)

    if not perfil:
        return None

    return perfil.escola


@login_required
def relatorio_distribuicao(request):
    consulta_escola = usuario_eh_consulta_escola(request)
    escola_consulta = obter_escola_consulta_usuario(request) if consulta_escola else None

    if consulta_escola:
        if escola_consulta:
            pregoes_ids = (
                QuantitativoEscola.objects.filter(
                    escola=escola_consulta,
                    quantidade__gt=0,
                )
                .values_list("pregao_id", flat=True)
                .distinct()
            )

            pregoes_lista = Pregao.objects.filter(
                id__in=pregoes_ids,
            ).order_by("-ano", "-numero")
        else:
            pregoes_lista = Pregao.objects.none()

            messages.warning(
                request,
                "Seu usuário está com o perfil Consulta/Escola, mas não possui escola vinculada. "
                "Solicite ao administrador que vincule seu usuário a uma escola.",
            )
    else:
        pregoes_lista = Pregao.objects.all().order_by("-ano", "-numero")

    pregao_id = request.GET.get("pregao")
    pregao = None
    relatorio = []

    total_itens = 0
    itens_fechados = 0
    itens_com_saldo = 0
    itens_excedidos = 0

    if pregao_id:
        # Segurança: usuário Consulta/Escola só pode abrir relatório de pregões
        # que possuam quantitativo vinculado à sua própria escola.
        if consulta_escola:
            if not escola_consulta:
                messages.error(
                    request,
                    "Seu usuário não possui escola vinculada para consultar relatórios.",
                )
                return redirect("pregoes:relatorio_distribuicao")

            pregao_permitido = QuantitativoEscola.objects.filter(
                pregao_id=pregao_id,
                escola=escola_consulta,
                quantidade__gt=0,
            ).exists()

            if not pregao_permitido:
                messages.error(
                    request,
                    "Você não tem permissão para consultar relatórios deste pregão.",
                )
                return redirect("pregoes:relatorio_distribuicao")

        pregao = get_object_or_404(Pregao, id=pregao_id)

        itens_pregao = (
            QuantitativoPregao.objects.filter(pregao=pregao)
            .select_related("item")
            .order_by("item__nome_item")
        )

        for qp in itens_pregao:
            item = qp.item
            total_pregao = qp.quantidade

            distribuicoes_todas = (
                QuantitativoEscola.objects.filter(
                    pregao=pregao,
                    item=item,
                )
                .select_related("escola", "escola__municipio")
                .order_by("escola__nome_escola")
            )

            total_distribuido = distribuicoes_todas.aggregate(
                total=Sum("quantidade")
            ).get("total")

            if total_distribuido is None:
                total_distribuido = Decimal("0")

            # Para Consulta/Escola, exibe somente a linha da escola vinculada.
            # Totais e detalhes da escola vinculada.
            if consulta_escola and escola_consulta:
                distribuicoes = distribuicoes_todas.filter(escola=escola_consulta)

                # Se a escola não possui este item, não mostra o item no relatório dela.
                if not distribuicoes.exists():
                    continue
                # Não expor o total geral nem o saldo de outras escolas.
                total_distribuido = distribuicoes.aggregate(total=Sum("quantidade")).get("total") or Decimal("0")
                total_pregao = total_distribuido
            else:
                distribuicoes = distribuicoes_todas

            saldo = total_pregao - total_distribuido

            total_itens += 1

            if saldo == 0:
                status = "Fechado"
                status_classe = "badge-success"
                status_linha = "status-fechado"
                itens_fechados += 1
            elif saldo > 0:
                status = "Com saldo"
                status_classe = "badge-warning"
                status_linha = "status-saldo"
                itens_com_saldo += 1
            else:
                status = "Excedido"
                status_classe = "badge-danger"
                status_linha = "status-excedido"
                itens_excedidos += 1

            relatorio.append(
                {
                    "item": item,
                    "total_pregao": total_pregao,
                    "distribuicoes": distribuicoes,
                    "total_distribuido": total_distribuido,
                    "saldo": saldo,
                    "status": status,
                    "status_classe": status_classe,
                    "status_linha": status_linha,
                }
            )

    return render(
        request,
        "pregoes/relatorio_distribuicao_escola.html" if consulta_escola else "pregoes/relatorio_distribuicao.html",
        {
            "pregoes": _certames_para_exibicao(pregoes_lista),
            "pregao": _certame_para_exibicao(pregao),
            "relatorio": relatorio,
            "total_itens": total_itens,
            "itens_fechados": itens_fechados,
            "itens_com_saldo": itens_com_saldo,
            "itens_excedidos": itens_excedidos,
            "consulta_escola": consulta_escola,
            "escola_consulta": escola_consulta,
        },
    )

@login_required
def escolas_por_pregao(request, pregao_id):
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
def itens_por_pregao(request, pregao_id):
    pregao = get_object_or_404(
        Pregao,
        id=pregao_id,
        tipo_certame=Pregao.TIPO_PREGAO_PRESENCIAL,
    )

    # Mantém a relação de itens sincronizada apenas enquanto o pregão ainda
    # pode receber alterações operacionais. Em pregão finalizado, esta tela
    # pode ser usada para ajuste pós-pregão de MARCA, sem tocar na estrutura
    # dos itens, quantitativos ou resultado do certame.
    if pregao.status != Pregao.STATUS_FINALIZADO:
        garantir_itens_pregao_para_propostas(pregao)

    itens = (
        itens_operacionais(pregao)
        .select_related("item")
        .order_by("ordem", "item__nome_item")
    )

    dados = []

    for item_pregao in itens:
        dados.append(
            {
                "id": item_pregao.id,
                "ordem": item_pregao.ordem,
                "nome": item_pregao.item.nome_item,
            }
        )

    return JsonResponse({"itens": dados})

def garantir_itens_pregao_para_propostas(pregao):
    """
    Sincroniza PregaoItem com o QuantitativoPregao atual.

    Enquanto o pregão estiver "Não iniciado":
    - itens com quantitativo atual recebem ordem 1..N em ordem alfabética;
    - itens novos são criados automaticamente;
    - quantidade_total dos itens existentes é atualizada;
    - resíduos sem vínculo ou histórico podem ser removidos; os demais são
      preservados internamente, fora das consultas operacionais.

    Depois que o pregão inicia, a ordem deixa de ser reorganizada.
    """
    with transaction.atomic():
        # Serializa a sincronização com a abertura da execução e consulta
        # o status atualizado, sem confiar em uma instância anterior.
        pregao = Pregao.objects.select_for_update().get(pk=pregao.pk)
        quantitativos_pregao = list(
            quantitativos_validos(pregao)
            .select_related("item")
            .order_by("item__nome_item", "item_id")
        )

        itens_existentes = list(
            PregaoItem.objects.select_for_update()
            .filter(pregao=pregao)
            .select_related("item")
            .order_by("ordem", "id")
        )

        if pregao.status == Pregao.STATUS_FINALIZADO:
            return len(quantitativos_pregao)

        removidos = remover_residuos_sem_vinculos(pregao, itens_existentes)
        itens_existentes = [registro for registro in itens_existentes if registro.pk not in removidos and registro.pk is not None]

        existentes_por_item = {
            item_pregao.item_id: item_pregao
            for item_pregao in itens_existentes
        }

        ultima_ordem = max(
            (item_pregao.ordem for item_pregao in itens_existentes),
            default=0,
        )

        # Primeiro sincroniza existência e quantidade.
        for quantitativo in quantitativos_pregao:
            item_pregao = existentes_por_item.get(quantitativo.item_id)

            if item_pregao:
                if item_pregao.quantidade_total != quantitativo.quantidade:
                    item_pregao.quantidade_total = quantitativo.quantidade
                    item_pregao.save(update_fields=["quantidade_total"])
                continue

            ultima_ordem += 1
            novo_item = PregaoItem.objects.create(
                pregao=pregao,
                item=quantitativo.item,
                ordem=ultima_ordem,
                quantidade_total=quantitativo.quantidade,
            )
            existentes_por_item[quantitativo.item_id] = novo_item
            itens_existentes.append(novo_item)

        # A ordem somente pode ser reorganizada antes do início do pregão.
        if (
            pregao.tipo_certame == Pregao.TIPO_PREGAO_PRESENCIAL
            and pregao.status == Pregao.STATUS_NAO_INICIADO
            and all(item.status == PregaoItem.STATUS_PENDENTE for item in itens_existentes)
        ):
            ids_com_quantitativo = {
                quantitativo.item_id
                for quantitativo in quantitativos_pregao
            }

            # Os itens ativos seguem exatamente a ordem alfabética do
            # QuantitativoPregao atual.
            itens_ativos = [
                existentes_por_item[quantitativo.item_id]
                for quantitativo in quantitativos_pregao
            ]

            # Itens que já existiram no PregaoItem, mas perderam o quantitativo,
            # são mantidos para preservar possíveis vínculos históricos.
            # Eles ficam depois dos itens válidos e não interferem na sequência
            # 1..N usada pelos itens atuais do certame.
            itens_sem_quantitativo = sorted(
                [
                    item_pregao
                    for item_pregao in itens_existentes
                    if item_pregao.item_id not in ids_com_quantitativo
                ],
                key=lambda item_pregao: (
                    str(item_pregao.item.nome_item or "").casefold(),
                    item_pregao.id,
                ),
            )

            itens_ordenados = itens_ativos + itens_sem_quantitativo

            if any(
                item_pregao.ordem != nova_ordem
                for nova_ordem, item_pregao in enumerate(itens_ordenados, start=1)
            ):
                maior_ordem_atual = max(
                    item_pregao.ordem
                    for item_pregao in itens_ordenados
                )

                # Primeira etapa: move todos para uma faixa temporária.
                # Isso evita violar a restrição única (pregao, ordem) durante
                # trocas como 10->11 e 11->10.
                ordem_temporaria_base = (
                    maior_ordem_atual
                    + len(itens_ordenados)
                    + 1000
                )

                for indice, item_pregao in enumerate(itens_ordenados, start=1):
                    ordem_temporaria = ordem_temporaria_base + indice
                    PregaoItem.objects.filter(pk=item_pregao.pk).update(
                        ordem=ordem_temporaria
                    )
                    item_pregao.ordem = ordem_temporaria

                # Segunda etapa: grava a sequência definitiva 1..N.
                for nova_ordem, item_pregao in enumerate(itens_ordenados, start=1):
                    PregaoItem.objects.filter(pk=item_pregao.pk).update(
                        ordem=nova_ordem
                    )
                    item_pregao.ordem = nova_ordem

    return len(quantitativos_pregao)


@login_required
@transaction.atomic
def media_precos(request):
    pregoes_lista = (
        Pregao.objects.filter(
            Q(tipo_certame=Pregao.TIPO_CHAMADA_PUBLICA)
            | Q(
                status__in=[
                    Pregao.STATUS_NAO_INICIADO,
                    Pregao.STATUS_EM_ANDAMENTO,
                    Pregao.STATUS_FINALIZADO,
                ]
            )
        )
        .prefetch_related("municipios")
        .distinct()
        .order_by("-ano", "-numero")
    )

    pregao_id = request.GET.get("pregao") or request.POST.get("pregao")
    pregao = None
    itens_pregao = []
    somente_leitura = False

    if pregao_id:
        pregao = get_object_or_404(Pregao.objects.select_for_update() if request.method == "POST" else Pregao, id=pregao_id)

        # A gravação exclusiva da data não passa pela sincronização de itens
        # nem pela edição de preços. Vale para os dois tipos de certame,
        # inclusive o Pregão Presencial finalizado, que segue em leitura
        # para médias de preços e percentual de alerta.
        if (
            request.method == "POST"
            and request.POST.get("acao") == "salvar_data_pesquisa"
        ):
            url_certame = f"{request.path}?pregao={pregao.id}"
            if (
                pregao.tipo_certame not in (
                    Pregao.TIPO_PREGAO_PRESENCIAL,
                    Pregao.TIPO_CHAMADA_PUBLICA,
                )
                or pregao.status not in (
                    Pregao.STATUS_NAO_INICIADO,
                    Pregao.STATUS_EM_ANDAMENTO,
                    Pregao.STATUS_FINALIZADO,
                )
            ):
                messages.error(request, "Não é possível alterar a data da pesquisa neste certame.")
                return redirect(url_certame)

            data_texto = request.POST.get("data_pesquisa_precos", "").strip()
            if not data_texto:
                messages.error(request, "Informe a data da pesquisa de preços do certame.")
                return redirect(url_certame)

            try:
                nova_data = date.fromisoformat(data_texto)
            except ValueError:
                messages.error(request, "A data da pesquisa de preços é inválida.")
                return redirect(url_certame)

            if pregao.data_pesquisa_precos != nova_data:
                pregao.data_pesquisa_precos = nova_data
                pregao.save(update_fields=["data_pesquisa_precos", "atualizado_em"])

            messages.success(
                request,
                f"Data da pesquisa de preços salva com sucesso: {nova_data:%d/%m/%Y}. "
                "As médias de preços e o percentual de alerta não foram alterados.",
            )
            return redirect(url_certame)

        somente_leitura = not _certame_permite_alterar_media_precos(pregao)
        # Consulta de pregão finalizado não sincroniza nem altera itens históricos.
        if not somente_leitura:
            garantir_itens_pregao_para_propostas(pregao)

        # A tela de Média de Preços deve refletir exatamente o quantitativo
        # atual do certame. PregaoItem antigos podem ser preservados internamente
        # por segurança/histórico, mas não devem aparecer se o item deixou de
        # possuir QuantitativoPregao.
        itens_pregao = (
            itens_com_quantitativo(pregao)
            .select_related("item")
            # Ordenação da tela independente da numeração histórica do item.
            # Também contempla Chamada Pública e itens incluídos posteriormente.
            .order_by("item__nome_item", "item_id")
        )

    if request.method == "POST":
        if not pregao:
            messages.error(request, "Selecione um certame.")
            return redirect("pregoes:media_precos")

        if not _certame_permite_alterar_media_precos(pregao):
            messages.error(
                request,
                "Só é possível alterar médias de preços em Pregão Presencial não iniciado ou em andamento.",
            )
            return redirect("pregoes:media_precos")

        erros = []
        atualizados = 0

        # Data da pesquisa/orçamento estimado do certame.
        data_pesquisa_texto = request.POST.get(
            "data_pesquisa_precos",
            "",
        ).strip()

        data_pesquisa_precos = None

        if not data_pesquisa_texto:
            erros.append("Informe a data da pesquisa de preços do certame.")
        else:
            try:
                data_pesquisa_precos = date.fromisoformat(
                    data_pesquisa_texto
                )
            except ValueError:
                erros.append("A data da pesquisa de preços é inválida.")

        # Percentual único do certame
        percentual_texto = request.POST.get("percentual_alerta_media", "").strip()

        if percentual_texto:
            percentual_texto = percentual_texto.replace(",", ".")

            try:
                percentual_alerta = Decimal(percentual_texto)
            except InvalidOperation:
                erros.append("O percentual de alerta do certame é inválido.")
                percentual_alerta = None

            if percentual_alerta is not None:
                if percentual_alerta < 0:
                    erros.append("O percentual de alerta do certame não pode ser negativo.")
                elif percentual_alerta > 100:
                    erros.append("O percentual de alerta do certame não pode ser maior que 100%.")
        else:
            percentual_alerta = Decimal("50")

        if erros:
            for erro in erros:
                messages.error(request, erro)

            return redirect(f"{request.path}?pregao={pregao.id}")

        # Médias continuam sendo individuais por item
        for item_pregao in itens_pregao:
            media_texto = request.POST.get(f"media_preco_{item_pregao.id}", "").strip()
            media_preco = None

            if media_texto:
                media_texto = media_texto.replace(".", "").replace(",", ".")

                try:
                    media_preco = Decimal(media_texto)
                except InvalidOperation:
                    erros.append(
                        f"A média de preço do item '{item_pregao.item.nome_item}' é inválida."
                    )
                    continue

                if media_preco <= 0:
                    erros.append(
                        f"A média de preço do item '{item_pregao.item.nome_item}' deve ser maior que zero."
                    )
                    continue

            item_pregao.media_preco = media_preco
            item_pregao.save(update_fields=["media_preco"])
            atualizados += 1

        if erros:
            for erro in erros:
                messages.error(request, erro)

            return redirect(f"{request.path}?pregao={pregao.id}")

        pregao.percentual_alerta_media = percentual_alerta
        pregao.data_pesquisa_precos = data_pesquisa_precos
        pregao.save(
            update_fields=[
                "percentual_alerta_media",
                "data_pesquisa_precos",
                "atualizado_em",
            ]
        )

        messages.success(
            request,
            f"Médias de preços salvas com sucesso. Itens atualizados: {atualizados}. "
            f"Data da pesquisa de preços: "
            f"{data_pesquisa_precos.strftime('%d/%m/%Y')}. "
            f"Percentual de alerta do certame: {percentual_alerta:.2f}%.",
        )

        return redirect(f"{request.path}?pregao={pregao.id}")

    return render(
        request,
        "pregoes/media_precos.html",
        {
            "pregoes": _certames_para_exibicao(pregoes_lista),
            "pregao": _certame_para_exibicao(pregao),
            "itens_pregao": itens_pregao,
            "somente_leitura": somente_leitura,
        },
    )



# ============================================================
# PROPOSTA DIGITAL - ETAPA 1
# ============================================================

PROPOSTA_DIGITAL_SIGNING_SALT = "siga-proposta-digital-cnpj-v1"
PROPOSTA_DIGITAL_CONSULTA_MAX_AGE = 12 * 60 * 60
PROPOSTA_DIGITAL_MAX_PACOTE_B64 = 2_000_000
PROPOSTA_DIGITAL_IMPORTACAO_SALT = "siga-proposta-digital-importacao-v1"
PROPOSTA_DIGITAL_IMPORTACAO_MAX_AGE = 2 * 60 * 60
PROPOSTA_DIGITAL_ALGORITMO_V1 = "AES-256-GCM/PBKDF2-SHA256/200000"
PROPOSTA_DIGITAL_ALFABETO_CODIGO = set("ABCDEFGHJKLMNPQRSTUVWXYZ23456789")


def _normalizar_codigo_abertura_proposta_digital(valor):
    texto = str(valor or "").strip().upper()

    # Permite também colar o conteúdo integral do QR Code:
    # SIGA-PROPOSTA|1|PX7K-....
    if "|" in texto:
        texto = texto.split("|")[-1]

    codigo = re.sub(r"[^A-Z0-9]", "", texto)
    if (
        len(codigo) != 20
        or any(caractere not in PROPOSTA_DIGITAL_ALFABETO_CODIGO for caractere in codigo)
    ):
        return ""

    return codigo


def _perfil_usuario_atual(user):
    if not user.is_authenticated:
        return None
    if user.is_superuser:
        return "administrador"
    perfil_acesso = getattr(user, "perfil_acesso", None)
    return getattr(perfil_acesso, "perfil", None)


def _somente_digitos(valor):
    return re.sub(r"\D", "", str(valor or ""))


def _formatar_cnpj_publico(valor):
    cnpj = _somente_digitos(valor)
    if len(cnpj) != 14:
        return str(valor or "")
    return (
        f"{cnpj[0:2]}.{cnpj[2:5]}.{cnpj[5:8]}/"
        f"{cnpj[8:12]}-{cnpj[12:14]}"
    )


def _json_no_store(payload, status=200):
    response = JsonResponse(payload, status=status)
    response["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    response["Pragma"] = "no-cache"
    return response


def _link_proposta_digital_aberto(link):
    return (
        link.ativo
        and link.pregao.tipo_certame == Pregao.TIPO_PREGAO_PRESENCIAL
        and link.pregao.status == Pregao.STATUS_NAO_INICIADO
    )


def _hash_estrutura_itens_proposta_digital(pregao):
    # Novos quantitativos cadastrados depois da criação do link
    # também passam a fazer parte da estrutura vigente.
    garantir_itens_pregao_para_propostas(pregao)

    partes = []
    for item in (
        itens_com_quantitativo(pregao)
        .values_list("id", "item_id", "ordem", "quantidade_total")
        .order_by("ordem", "id")
    ):
        partes.append("|".join(str(valor) for valor in item))
    texto = ";".join(partes)
    return hashlib.sha256(texto.encode("utf-8")).hexdigest()


def _estrutura_atual_para_importacao_digital(pregao):
    """Estrutura vigente, distinta da estrutura histórica da proposta."""
    estrutura = _hash_estrutura_itens_proposta_digital(pregao)
    itens = [
        {"pregao_item_id": pk, "item_id": item_id, "ativo": True}
        for pk, item_id in itens_com_quantitativo(pregao)
        .order_by("id").values_list("id", "item_id")
    ]
    # Inclui a presença do quantitativo: a sincronização preserva registros antigos.
    assinatura = hashlib.sha256(
        json.dumps([estrutura, itens], sort_keys=True, separators=(",", ":")).encode("utf-8")
    ).hexdigest()
    return estrutura, assinatura, itens


@login_required
@require_POST
def gerar_link_proposta_digital(request):
    """
    Cria (ou reutiliza) um único link público por Pregão Presencial.
    O mesmo link pode ser enviado a todos os fornecedores.
    """
    perfil = _perfil_usuario_atual(request.user)
    if perfil not in {"administrador", "pregoeiro"}:
        return _json_no_store(
            {"ok": False, "mensagem": "Você não tem permissão para gerar este link."},
            status=403,
        )

    pregao_id = request.POST.get("pregao_id")
    if not pregao_id:
        return _json_no_store(
            {"ok": False, "mensagem": "Selecione o pregão."},
            status=400,
        )

    pregao = get_object_or_404(
        Pregao,
        id=pregao_id,
        tipo_certame=Pregao.TIPO_PREGAO_PRESENCIAL,
    )

    if pregao.status != Pregao.STATUS_NAO_INICIADO:
        return _json_no_store(
            {
                "ok": False,
                "mensagem": (
                    "O link de proposta digital só pode ser gerado enquanto "
                    "o pregão estiver com status Não iniciado."
                ),
            },
            status=400,
        )

    # O link pode ser criado antes do cadastro dos quantitativos.
    garantir_itens_pregao_para_propostas(pregao)
    quantidade_itens = itens_com_quantitativo(pregao).count()

    link, criado = PropostaDigitalLink.objects.get_or_create(
        pregao=pregao,
        defaults={
            "criado_por": request.user,
            "ativo": True,
        },
    )

    if not link.ativo:
        link.ativo = True
        link.save(update_fields=["ativo", "atualizado_em"])

    # O UUID continua existindo internamente, mas o endereço apresentado
    # ao usuário é amigável e baseado no número/ano do pregão.
    url_publica = request.build_absolute_uri(
        reverse(
            "pregoes:proposta_digital_publica_amigavel",
            kwargs={
                "numero": pregao.numero,
                "ano": pregao.ano,
            },
        )
    )

    return _json_no_store(
        {
            "ok": True,
            "criado": criado,
            "url": url_publica,
            "pregao": f"{pregao.numero}/{pregao.ano}",
            "quantidade_itens": quantidade_itens,
        }
    )


@never_cache
@transaction.atomic
def proposta_digital_publica(request, token):
    link = get_object_or_404(
        PropostaDigitalLink.objects.select_related("pregao"),
        token=token,
        ativo=True,
    )
    pregao = Pregao.objects.select_for_update().get(pk=link.pregao_id)
    link.pregao = pregao
    link_aberto = _link_proposta_digital_aberto(link)

    itens_pregao = []
    if link_aberto:
        garantir_itens_pregao_para_propostas(pregao)
        itens_pregao = list(
            itens_com_quantitativo(pregao)
            .select_related("item")
            .order_by("ordem", "item__nome_item")
        )

    tem_itens = bool(itens_pregao)
    disponivel = link_aberto and tem_itens

    response = render(
        request,
        "pregoes/proposta_digital_publica.html",
        {
            "link_proposta": link,
            "pregao": pregao,
            "itens_pregao": itens_pregao,
            "disponivel": disponivel,
            "aguardando_itens": link_aberto and not tem_itens,
            "estrutura_hash": (
                _hash_estrutura_itens_proposta_digital(pregao)
                if disponivel
                else ""
            ),
        },
    )
    response["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    response["Pragma"] = "no-cache"
    return response


@never_cache
def proposta_digital_publica_amigavel(request, numero, ano):
    """
    Endereço público amigável, por exemplo:
    /pregoes/proposta-digital/15-2027/

    O link só funciona se já existir um PropostaDigitalLink ativo para
    o Pregão Presencial informado. O UUID permanece sendo usado
    internamente nas operações sensíveis da proposta.
    """
    pregao = get_object_or_404(
        Pregao,
        tipo_certame=Pregao.TIPO_PREGAO_PRESENCIAL,
        numero=numero,
        ano=ano,
    )

    link = get_object_or_404(
        PropostaDigitalLink,
        pregao=pregao,
        ativo=True,
    )

    # Reutiliza exatamente a mesma renderização e validações do link UUID.
    # Não há redirect: o navegador permanece exibindo o endereço amigável.
    return proposta_digital_publica(request, link.token)


@never_cache
@require_GET
def consultar_cnpj_proposta_digital(request, token):
    """
    Consulta apenas CNPJ + Razão Social na BrasilAPI para conferência do fornecedor.
    Não consulta cadastro de fornecedores nem vínculo com o pregão.
    """
    link = get_object_or_404(
        PropostaDigitalLink.objects.select_related("pregao"),
        token=token,
        ativo=True,
    )

    if not _link_proposta_digital_aberto(link):
        return _json_no_store(
            {
                "ok": False,
                "mensagem": "Este link não está mais aberto para recebimento de propostas.",
            },
            status=410,
        )

    cnpj = _somente_digitos(request.GET.get("cnpj"))
    if len(cnpj) != 14:
        return _json_no_store(
            {"ok": False, "mensagem": "Informe um CNPJ com 14 dígitos."},
            status=400,
        )

    try:
        validar_cnpj(cnpj)
    except ValidationError:
        return _json_no_store(
            {
                "ok": False,
                "mensagem": "CNPJ inválido. Confira os números informados.",
            },
            status=400,
        )

    # Antes de consultar qualquer serviço externo, verifica se este CNPJ
    # já possui uma proposta digital registrada para o mesmo pregão.
    # O CNPJ continua sem ser armazenado em texto puro: a comparação é feita
    # somente pelo SHA-256, exatamente como na finalização da proposta.
    cnpj_hash_consulta = hashlib.sha256(cnpj.encode("utf-8")).hexdigest()

    if PropostaDigital.objects.filter(
        pregao=link.pregao,
        cnpj_hash=cnpj_hash_consulta,
        status__in=[
            PropostaDigital.STATUS_FINALIZADA,
            PropostaDigital.STATUS_IMPORTADA,
        ],
    ).exists():
        return _json_no_store(
            {
                "ok": False,
                "proposta_existente": True,
                "permitir_razao_manual": False,
                "mensagem": (
                    "Já existe uma proposta finalizada para este CNPJ neste pregão. "
                    "Não é necessário preencher uma nova proposta."
                ),
            },
            status=409,
        )

    razao_social_manual = " ".join(
        str(request.GET.get("razao_social_manual") or "").strip().split()
    )

    # Consulta com redundância:
    # 1) BrasilAPI
    # 2) Minha Receita
    # 3) CNPJ.ws (API pública), como fallback adicional.
    #
    # Não há qualquer consulta ao cadastro de fornecedores do SIGA aqui.
    provedores = [
        (
            "BrasilAPI",
            f"https://brasilapi.com.br/api/cnpj/v1/{cnpj}",
        ),
        (
            "Minha Receita",
            f"https://minhareceita.org/{cnpj}",
        ),
        (
            "CNPJ.ws",
            f"https://publica.cnpj.ws/cnpj/{cnpj}",
        ),
    ]

    dados = None
    erros_provedores = []

    for nome_provedor, url in provedores:
        requisicao = Request(
            url,
            headers={
                "Accept": "application/json",
                "User-Agent": (
                    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                    "AppleWebKit/537.36 (KHTML, like Gecko) "
                    "Chrome/154.0 Safari/537.36 SIGA-Escolar/1.0"
                ),
            },
        )

        try:
            with urlopen(requisicao, timeout=12) as resposta:
                candidato = json.loads(resposta.read().decode("utf-8"))

            # Os provedores utilizados devolvem "razao_social" no nível
            # principal. Se houver resposta 200 sem esse campo, o SIGA tenta
            # automaticamente o próximo serviço.
            if isinstance(candidato, dict) and str(
                candidato.get("razao_social") or ""
            ).strip():
                dados = candidato
                break

            erros_provedores.append(f"{nome_provedor}: resposta incompleta")

        except HTTPError as erro:
            erros_provedores.append(f"{nome_provedor}: HTTP {erro.code}")
            continue

        except (URLError, TimeoutError, json.JSONDecodeError) as erro:
            erros_provedores.append(
                f"{nome_provedor}: falha de conexão/resposta"
            )
            continue

    if dados is None:
        # Se todos os serviços responderam 404, não tratamos isso como
        # indisponibilidade técnica: o CNPJ simplesmente não foi localizado.
        if erros_provedores and all("HTTP 404" in erro for erro in erros_provedores):
            return _json_no_store(
                {
                    "ok": False,
                    "mensagem": "CNPJ não encontrado nas bases públicas de consulta.",
                    "permitir_razao_manual": False,
                },
                status=404,
            )

        # A digitação manual só é aceita neste ponto: isto é, depois de as
        # três fontes externas terem sido tentadas sem retornar Razão Social.
        if razao_social_manual:
            if len(razao_social_manual) < 3:
                return _json_no_store(
                    {
                        "ok": False,
                        "mensagem": "Informe uma Razão Social válida.",
                        "permitir_razao_manual": True,
                        "cnpj": _formatar_cnpj_publico(cnpj),
                    },
                    status=400,
                )

            if len(razao_social_manual) > 255:
                return _json_no_store(
                    {
                        "ok": False,
                        "mensagem": "A Razão Social deve possuir no máximo 255 caracteres.",
                        "permitir_razao_manual": True,
                        "cnpj": _formatar_cnpj_publico(cnpj),
                    },
                    status=400,
                )

            consulta_token = signing.dumps(
                {
                    "pregao_id": link.pregao_id,
                    "cnpj": cnpj,
                    "razao_social": razao_social_manual,
                    "origem_razao_social": "manual",
                },
                salt=PROPOSTA_DIGITAL_SIGNING_SALT,
                compress=True,
            )

            return _json_no_store(
                {
                    "ok": True,
                    "dados": {
                        "cnpj": _formatar_cnpj_publico(cnpj),
                        "razao_social": razao_social_manual,
                    },
                    "consulta_token": consulta_token,
                    "origem_razao_social": "manual",
                    "aviso": (
                        "Razão Social informada manualmente porque os serviços "
                        "públicos de consulta estavam indisponíveis."
                    ),
                }
            )

        return _json_no_store(
            {
                "ok": False,
                "mensagem": (
                    "Os serviços públicos de consulta de CNPJ estão indisponíveis "
                    "no momento. Informe a Razão Social manualmente para continuar."
                ),
                "permitir_razao_manual": True,
                "cnpj": _formatar_cnpj_publico(cnpj),
            },
            status=502,
        )

    razao_social = str(dados.get("razao_social") or "").strip()
    if not razao_social:
        return _json_no_store(
            {
                "ok": False,
                "mensagem": "A consulta não retornou a Razão Social deste CNPJ.",
            },
            status=502,
        )

    # Token assinado e temporário: comprova no POST final que este CNPJ foi
    # efetivamente consultado em fonte pública, sem exigir cadastro prévio no SIGA.
    consulta_token = signing.dumps(
        {
            "pregao_id": link.pregao_id,
            "cnpj": cnpj,
            "razao_social": razao_social,
            "origem_razao_social": "consulta_publica",
        },
        salt=PROPOSTA_DIGITAL_SIGNING_SALT,
        compress=True,
    )

    return _json_no_store(
        {
            "ok": True,
            "dados": {
                "cnpj": _formatar_cnpj_publico(cnpj),
                "razao_social": razao_social,
            },
            "consulta_token": consulta_token,
            "origem_razao_social": "consulta_publica",
        }
    )


@never_cache
@require_POST
@transaction.atomic
def finalizar_proposta_digital(request, token):
    link = get_object_or_404(
        PropostaDigitalLink.objects.select_related("pregao"),
        token=token,
        ativo=True,
    )
    pregao = Pregao.objects.select_for_update().get(pk=link.pregao_id)
    link.pregao = pregao

    if not _link_proposta_digital_aberto(link):
        return _json_no_store(
            {
                "ok": False,
                "mensagem": "Este link não está mais aberto para recebimento de propostas.",
            },
            status=410,
        )

    try:
        dados = json.loads(request.body.decode("utf-8"))
    except (UnicodeDecodeError, json.JSONDecodeError):
        return _json_no_store(
            {"ok": False, "mensagem": "Dados da proposta inválidos."},
            status=400,
        )

    consulta_token = str(dados.get("consulta_token") or "")
    try:
        consulta = signing.loads(
            consulta_token,
            salt=PROPOSTA_DIGITAL_SIGNING_SALT,
            max_age=PROPOSTA_DIGITAL_CONSULTA_MAX_AGE,
        )
    except signing.SignatureExpired:
        return _json_no_store(
            {
                "ok": False,
                "mensagem": (
                    "A consulta do CNPJ expirou. Consulte o CNPJ novamente "
                    "antes de finalizar a proposta."
                ),
            },
            status=400,
        )
    except signing.BadSignature:
        return _json_no_store(
            {
                "ok": False,
                "mensagem": "A validação do CNPJ não pôde ser confirmada.",
            },
            status=400,
        )

    if str(consulta.get("pregao_id")) != str(pregao.id):
        return _json_no_store(
            {"ok": False, "mensagem": "A consulta do CNPJ pertence a outro pregão."},
            status=400,
        )

    cnpj = _somente_digitos(consulta.get("cnpj"))
    cnpj_hash_esperado = hashlib.sha256(cnpj.encode("utf-8")).hexdigest()
    cnpj_hash = str(dados.get("cnpj_hash") or "").lower()

    if not hmac.compare_digest(cnpj_hash, cnpj_hash_esperado):
        return _json_no_store(
            {
                "ok": False,
                "mensagem": "O CNPJ da proposta não corresponde ao CNPJ consultado.",
            },
            status=400,
        )

    codigo_hash = str(dados.get("codigo_hash") or "").lower()
    conteudo_hash = str(dados.get("conteudo_hash") or "").lower()
    padrao_hash = re.compile(r"^[0-9a-f]{64}$")

    if not padrao_hash.fullmatch(codigo_hash):
        return _json_no_store(
            {"ok": False, "mensagem": "Código de abertura inválido."},
            status=400,
        )
    if not padrao_hash.fullmatch(conteudo_hash):
        return _json_no_store(
            {"ok": False, "mensagem": "Hash de integridade inválido."},
            status=400,
        )

    pacote_b64 = str(dados.get("pacote_criptografado") or "")
    iv_b64 = str(dados.get("iv_b64") or "")
    salt_b64 = str(dados.get("salt_b64") or "")

    if not pacote_b64 or len(pacote_b64) > PROPOSTA_DIGITAL_MAX_PACOTE_B64:
        return _json_no_store(
            {"ok": False, "mensagem": "Tamanho do pacote da proposta inválido."},
            status=400,
        )

    try:
        pacote_bytes = base64.b64decode(pacote_b64, validate=True)
        iv_bytes = base64.b64decode(iv_b64, validate=True)
        salt_bytes = base64.b64decode(salt_b64, validate=True)
    except (ValueError, TypeError, binascii.Error):
        return _json_no_store(
            {"ok": False, "mensagem": "Pacote criptografado inválido."},
            status=400,
        )

    if len(iv_bytes) != 12 or len(salt_bytes) != 16 or len(pacote_bytes) <= 16:
        return _json_no_store(
            {"ok": False, "mensagem": "Parâmetros criptográficos inválidos."},
            status=400,
        )

    hash_real = hashlib.sha256(pacote_bytes).hexdigest()
    if not hmac.compare_digest(hash_real, conteudo_hash):
        return _json_no_store(
            {
                "ok": False,
                "mensagem": "Falha na verificação de integridade do pacote criptografado.",
            },
            status=400,
        )

    try:
        quantidade_itens = int(dados.get("quantidade_itens"))
    except (TypeError, ValueError):
        quantidade_itens = -1

    estrutura_hash = str(dados.get("estrutura_hash") or "").lower()
    # Finalização idempotente:
    # se o navegador não recebeu a resposta anterior (queda de conexão,
    # proxy retornando HTML, etc.), ele pode reenviar exatamente a mesma
    # tentativa. Como o servidor só possui o hash do código, o mesmo
    # codigo_hash identifica com segurança a mesma abertura.
    proposta_mesmo_codigo = PropostaDigital.objects.filter(
        codigo_hash=codigo_hash,
    ).first()

    if proposta_mesmo_codigo:
        if (
            proposta_mesmo_codigo.pregao_id == pregao.id
            and hmac.compare_digest(
                proposta_mesmo_codigo.cnpj_hash,
                cnpj_hash,
            )
            and hmac.compare_digest(proposta_mesmo_codigo.conteudo_hash, conteudo_hash)
            and hmac.compare_digest(proposta_mesmo_codigo.estrutura_hash, estrutura_hash)
            and proposta_mesmo_codigo.quantidade_itens == quantidade_itens
        ):
            return _json_no_store(
                {
                    "ok": True,
                    "protocolo": str(proposta_mesmo_codigo.protocolo),
                    "mensagem": "Proposta registrada com sucesso.",
                    "ja_registrada": True,
                },
                status=200,
            )

        return _json_no_store(
            {
                "ok": False,
                "mensagem": "O código de abertura informado não pode ser utilizado.",
            },
            status=409,
        )

    estrutura_atual = _hash_estrutura_itens_proposta_digital(pregao)
    quantidade_esperada = itens_com_quantitativo(pregao).count()
    if (
        quantidade_itens != quantidade_esperada
        or quantidade_esperada <= 0
        or not padrao_hash.fullmatch(estrutura_hash)
        or not hmac.compare_digest(estrutura_hash, estrutura_atual)
    ):
        return _json_no_store(
            {
                "ok": False,
                "mensagem": (
                    "A relação de itens do pregão foi alterada. Atualize a página "
                    "e confira a proposta antes de finalizar."
                ),
            },
            status=409,
        )

    proposta_mesmo_cnpj = PropostaDigital.objects.filter(
        pregao=pregao,
        cnpj_hash=cnpj_hash,
        status__in=[
            PropostaDigital.STATUS_FINALIZADA,
            PropostaDigital.STATUS_IMPORTADA,
        ],
    ).first()

    if proposta_mesmo_cnpj:
        return _json_no_store(
            {
                "ok": False,
                "mensagem": (
                    "Já existe uma proposta finalizada para este CNPJ neste pregão. "
                    "Após a finalização, uma nova proposta não pode ser enviada pelo mesmo CNPJ."
                ),
            },
            status=409,
        )

    try:
        with transaction.atomic():
            proposta = PropostaDigital.objects.create(
                pregao=pregao,
                link=link,
                codigo_hash=codigo_hash,
                cnpj_hash=cnpj_hash,
                pacote_criptografado=pacote_b64,
                iv_b64=iv_b64,
                salt_b64=salt_b64,
                conteudo_hash=conteudo_hash,
                estrutura_hash=estrutura_hash,
                quantidade_itens=quantidade_itens,
            )
    except IntegrityError:
        # Proteção contra concorrência: outra requisição pode ter concluído
        # entre as verificações acima e o INSERT.
        proposta_mesmo_codigo = PropostaDigital.objects.filter(
            codigo_hash=codigo_hash,
        ).first()

        if (
            proposta_mesmo_codigo
            and proposta_mesmo_codigo.pregao_id == pregao.id
            and hmac.compare_digest(proposta_mesmo_codigo.cnpj_hash, cnpj_hash)
            and hmac.compare_digest(proposta_mesmo_codigo.conteudo_hash, conteudo_hash)
            and hmac.compare_digest(proposta_mesmo_codigo.estrutura_hash, estrutura_hash)
            and proposta_mesmo_codigo.quantidade_itens == quantidade_itens
        ):
            return _json_no_store(
                {
                    "ok": True,
                    "protocolo": str(proposta_mesmo_codigo.protocolo),
                    "mensagem": "Proposta registrada com sucesso.",
                    "ja_registrada": True,
                },
                status=200,
            )

        if PropostaDigital.objects.filter(
            pregao=pregao,
            cnpj_hash=cnpj_hash,
            status__in=[
                PropostaDigital.STATUS_FINALIZADA,
                PropostaDigital.STATUS_IMPORTADA,
            ],
        ).exists():
            mensagem = (
                "Já existe uma proposta finalizada para este CNPJ neste pregão. "
                "Após a finalização, uma nova proposta não pode ser enviada pelo mesmo CNPJ."
            )
        else:
            mensagem = "Não foi possível registrar a proposta. Tente novamente sem fechar esta página."

        return _json_no_store(
            {"ok": False, "mensagem": mensagem},
            status=409,
        )

    return _json_no_store(
        {
            "ok": True,
            "protocolo": str(proposta.protocolo),
            "mensagem": "Proposta registrada com sucesso.",
            "ja_registrada": False,
        },
        status=201,
    )


@login_required
@require_POST
@transaction.atomic
def localizar_proposta_digital(request):
    """
    Localiza uma Proposta Digital pelo código entregue pelo fornecedor.

    O servidor:
    - usa somente o hash do código para localizar a proposta;
    - confere Pregão + CNPJ do fornecedor selecionado;
    - não descriptografa marca ou preços;
    - devolve o pacote criptografado para abertura no navegador.

    A proposta somente é marcada como importada quando o usuário confirmar
    o salvamento das Propostas Iniciais.
    """
    perfil = _perfil_usuario_atual(request.user)
    if perfil not in {"administrador", "pregoeiro"}:
        return _json_no_store(
            {"ok": False, "mensagem": "Você não tem permissão para importar propostas digitais."},
            status=403,
        )

    pregao_id = request.POST.get("pregao_id")
    fornecedor_id = request.POST.get("fornecedor_id")
    codigo = _normalizar_codigo_abertura_proposta_digital(
        request.POST.get("codigo")
    )

    if not pregao_id or not fornecedor_id:
        return _json_no_store(
            {
                "ok": False,
                "mensagem": "Selecione o pregão e o fornecedor antes de informar o código.",
            },
            status=400,
        )

    if not codigo:
        return _json_no_store(
            {
                "ok": False,
                "mensagem": "Código inválido. Confira o código fornecido pelo fornecedor.",
            },
            status=400,
        )

    pregao = get_object_or_404(
        Pregao.objects.select_for_update(),
        id=pregao_id,
        tipo_certame=Pregao.TIPO_PREGAO_PRESENCIAL,
    )

    if pregao.status not in [
        Pregao.STATUS_NAO_INICIADO,
        Pregao.STATUS_EM_ANDAMENTO,
    ]:
        return _json_no_store(
            {
                "ok": False,
                "mensagem": "Este pregão não está disponível para importação de propostas.",
            },
            status=409,
        )

    vinculo_fornecedor = (
        PregaoFornecedor.objects.filter(
            pregao=pregao,
            fornecedor_id=fornecedor_id,
            ativo_no_pregao=True,
        )
        .select_related("fornecedor")
        .first()
    )

    if not vinculo_fornecedor:
        return _json_no_store(
            {
                "ok": False,
                "mensagem": "O fornecedor selecionado não está ativo neste pregão.",
            },
            status=400,
        )

    fornecedor = vinculo_fornecedor.fornecedor
    cnpj_fornecedor = _somente_digitos(fornecedor.cnpj)

    if len(cnpj_fornecedor) != 14:
        return _json_no_store(
            {
                "ok": False,
                "mensagem": (
                    "O fornecedor selecionado não possui um CNPJ válido cadastrado. "
                    "Confira o cadastro antes de importar a proposta."
                ),
            },
            status=400,
        )

    codigo_hash = hashlib.sha256(codigo.encode("utf-8")).hexdigest()

    proposta = (
        PropostaDigital.objects.select_related("pregao")
        .filter(codigo_hash=codigo_hash)
        .first()
    )

    # Não revelamos a qual pregão ou fornecedor pertence um código que não confere.
    mensagem_nao_confere = (
        "O código informado não corresponde ao fornecedor selecionado "
        "ou ao pregão atual. Nenhuma informação foi importada."
    )

    if not proposta or proposta.pregao_id != pregao.id:
        return _json_no_store(
            {"ok": False, "mensagem": mensagem_nao_confere},
            status=404,
        )

    cnpj_hash_fornecedor = hashlib.sha256(
        cnpj_fornecedor.encode("utf-8")
    ).hexdigest()

    if not hmac.compare_digest(
        proposta.cnpj_hash,
        cnpj_hash_fornecedor,
    ):
        return _json_no_store(
            {"ok": False, "mensagem": mensagem_nao_confere},
            status=409,
        )

    if proposta.status == PropostaDigital.STATUS_IMPORTADA:
        return _json_no_store(
            {
                "ok": False,
                "mensagem": "Esta Proposta Digital já foi importada anteriormente.",
            },
            status=409,
        )

    if proposta.status != PropostaDigital.STATUS_FINALIZADA:
        return _json_no_store(
            {
                "ok": False,
                "mensagem": "Esta Proposta Digital não está disponível para importação.",
            },
            status=409,
        )

    if proposta.algoritmo != PROPOSTA_DIGITAL_ALGORITMO_V1:
        return _json_no_store(
            {
                "ok": False,
                "mensagem": (
                    "Esta proposta utiliza uma versão de criptografia não suportada "
                    "por esta versão do SIGA."
                ),
            },
            status=409,
        )

    estrutura_atual, assinatura_atual, itens_atuais = _estrutura_atual_para_importacao_digital(pregao)
    estrutura_alterada = (
        proposta.quantidade_itens != len(itens_atuais)
        or not hmac.compare_digest(proposta.estrutura_hash, estrutura_atual)
    )
    # Divergência histórica é informativa: a abertura continua pelo código e
    # a correspondência dos produtos será conferida por ID no navegador.

    try:
        pacote_bytes = base64.b64decode(
            proposta.pacote_criptografado,
            validate=True,
        )
        iv_bytes = base64.b64decode(proposta.iv_b64, validate=True)
        salt_bytes = base64.b64decode(proposta.salt_b64, validate=True)
    except (ValueError, TypeError, binascii.Error):
        return _json_no_store(
            {
                "ok": False,
                "mensagem": "O pacote criptografado desta proposta está inválido.",
            },
            status=409,
        )

    if (
        len(iv_bytes) != 12
        or len(salt_bytes) != 16
        or len(pacote_bytes) <= 16
        or len(proposta.pacote_criptografado) > PROPOSTA_DIGITAL_MAX_PACOTE_B64
    ):
        return _json_no_store(
            {
                "ok": False,
                "mensagem": "Os parâmetros criptográficos desta proposta estão inválidos.",
            },
            status=409,
        )

    conteudo_hash_real = hashlib.sha256(pacote_bytes).hexdigest()
    if not hmac.compare_digest(
        conteudo_hash_real,
        proposta.conteudo_hash,
    ):
        return _json_no_store(
            {
                "ok": False,
                "mensagem": (
                    "A verificação de integridade da Proposta Digital falhou. "
                    "Nenhuma informação foi importada."
                ),
            },
            status=409,
        )

    token_importacao = signing.dumps(
        {
            "proposta_digital_id": proposta.id,
            "pregao_id": pregao.id,
            "fornecedor_id": fornecedor.id,
            "codigo_hash": proposta.codigo_hash,
            "estrutura_hash": proposta.estrutura_hash,
            "assinatura_estrutura_atual": assinatura_atual,
        },
        salt=PROPOSTA_DIGITAL_IMPORTACAO_SALT,
        compress=True,
    )

    return _json_no_store(
        {
            "ok": True,
            "protocolo": str(proposta.protocolo),
            "pacote_criptografado": proposta.pacote_criptografado,
            "iv_b64": proposta.iv_b64,
            "salt_b64": proposta.salt_b64,
            "conteudo_hash": proposta.conteudo_hash,
            "estrutura_hash": proposta.estrutura_hash,
            "quantidade_itens": proposta.quantidade_itens,
            "estrutura_alterada": estrutura_alterada,
            "itens_atuais": itens_atuais,
            "algoritmo": proposta.algoritmo,
            "token_importacao": token_importacao,
        }
    )



@login_required
def controle_propostas_digitais(request):
    """Acompanha Propostas Digitais sem quebrar o sigilo antes da importação."""
    perfil = _perfil_usuario_atual(request.user)
    if perfil not in {"administrador", "pregoeiro"}:
        messages.error(
            request,
            "Você não tem permissão para acessar o Controle de Propostas Digitais.",
        )
        return redirect("pregoes:propostas_iniciais")

    pregoes_lista = (
        Pregao.objects.filter(tipo_certame=Pregao.TIPO_PREGAO_PRESENCIAL)
        .prefetch_related("municipios")
        .order_by("-ano", "-numero")
    )

    pregao_id = request.GET.get("pregao")
    pregao = None
    propostas = PropostaDigital.objects.none()
    resumo = {"total": 0, "finalizadas": 0, "importadas": 0, "invalidadas": 0}

    if pregao_id:
        pregao = get_object_or_404(
            Pregao,
            id=pregao_id,
            tipo_certame=Pregao.TIPO_PREGAO_PRESENCIAL,
        )
        propostas = (
            PropostaDigital.objects.filter(pregao=pregao)
            .select_related(
                "fornecedor_importado",
                "importado_por",
                "invalidada_por",
            )
            .order_by("-finalizada_em", "-id")
        )
        resumo = {
            "total": propostas.count(),
            "finalizadas": propostas.filter(
                status=PropostaDigital.STATUS_FINALIZADA
            ).count(),
            "importadas": propostas.filter(
                status=PropostaDigital.STATUS_IMPORTADA
            ).count(),
            "invalidadas": propostas.filter(
                status=PropostaDigital.STATUS_INVALIDADA
            ).count(),
        }

    return render(
        request,
        "pregoes/controle_propostas_digitais.html",
        {
            "pregoes": pregoes_lista,
            "pregao": pregao,
            "propostas": propostas,
            "resumo": resumo,
        },
    )


@login_required
@require_POST
def invalidar_proposta_digital(request, proposta_id):
    """Invalida uma proposta ainda lacrada, preservando o histórico."""
    perfil = _perfil_usuario_atual(request.user)
    if perfil not in {"administrador", "pregoeiro"}:
        messages.error(
            request,
            "Você não tem permissão para invalidar Propostas Digitais.",
        )
        return redirect("pregoes:controle_propostas_digitais")

    motivo = " ".join(str(request.POST.get("motivo") or "").strip().split())
    pregao_retorno = request.POST.get("pregao_id")

    if len(motivo) < 10:
        messages.error(
            request,
            "Informe um motivo para a invalidação com pelo menos 10 caracteres.",
        )
        if pregao_retorno:
            return redirect(
                f"{reverse('pregoes:controle_propostas_digitais')}?pregao={pregao_retorno}"
            )
        return redirect("pregoes:controle_propostas_digitais")

    if len(motivo) > 1000:
        messages.error(
            request,
            "O motivo da invalidação deve possuir no máximo 1000 caracteres.",
        )
        if pregao_retorno:
            return redirect(
                f"{reverse('pregoes:controle_propostas_digitais')}?pregao={pregao_retorno}"
            )
        return redirect("pregoes:controle_propostas_digitais")

    try:
        with transaction.atomic():
            proposta = (
                PropostaDigital.objects.select_for_update()
                .select_related("pregao")
                .filter(id=proposta_id)
                .first()
            )

            if not proposta:
                raise ValidationError("A Proposta Digital não foi encontrada.")

            pregao = proposta.pregao
            pregao_retorno = pregao.id

            if pregao.status != Pregao.STATUS_NAO_INICIADO:
                raise ValidationError(
                    "A proposta só pode ser invalidada enquanto o pregão estiver "
                    "com situação Não iniciado."
                )

            if proposta.status == PropostaDigital.STATUS_IMPORTADA:
                raise ValidationError(
                    "Esta Proposta Digital já foi importada. Esta ação não desfaz "
                    "propostas iniciais já gravadas."
                )

            if proposta.status == PropostaDigital.STATUS_INVALIDADA:
                raise ValidationError("Esta Proposta Digital já está invalidada.")

            if proposta.status != PropostaDigital.STATUS_FINALIZADA:
                raise ValidationError(
                    "Esta Proposta Digital não está disponível para invalidação."
                )

            proposta.status = PropostaDigital.STATUS_INVALIDADA
            proposta.motivo_invalidacao = motivo
            proposta.invalidada_por = request.user
            proposta.invalidada_em = timezone.now()
            proposta.save(
                update_fields=[
                    "status",
                    "motivo_invalidacao",
                    "invalidada_por",
                    "invalidada_em",
                ]
            )

    except ValidationError as erro:
        messages.error(request, str(erro))
    else:
        messages.success(
            request,
            "Proposta Digital invalidada com sucesso. "
            "O fornecedor poderá enviar uma nova proposta para este pregão.",
        )

    if pregao_retorno:
        return redirect(
            f"{reverse('pregoes:controle_propostas_digitais')}?pregao={pregao_retorno}"
        )
    return redirect("pregoes:controle_propostas_digitais")

@login_required
@transaction.atomic
def propostas_iniciais(request):
    pregoes_lista = (
        Pregao.objects.filter(
            tipo_certame=Pregao.TIPO_PREGAO_PRESENCIAL,
            status__in=[
                Pregao.STATUS_NAO_INICIADO,
                Pregao.STATUS_EM_ANDAMENTO,
                Pregao.STATUS_FINALIZADO,
            ],
        )
        .prefetch_related("municipios")
        .order_by("-ano", "-numero")
    )

    modo = request.GET.get("modo") or request.POST.get("modo") or "item"
    if modo not in ["item", "fornecedor"]:
        modo = "item"

    pregao_id = request.GET.get("pregao") or request.POST.get("pregao")
    item_id = request.GET.get("item") or request.POST.get("item")
    fornecedor_id = request.GET.get("fornecedor") or request.POST.get("fornecedor")

    pregao = None
    item_pregao = None
    fornecedor_selecionado = None
    itens_pregao = []
    fornecedores = []
    propostas_salvas = {}
    pode_controlar_propostas_digitais = (
        _perfil_usuario_atual(request.user) in {"administrador", "pregoeiro"}
    )
    proposta_digital_import_token = (
        request.POST.get("proposta_digital_import_token", "").strip()
        if request.method == "POST"
        else ""
    )

    if pregao_id:
        pregao = get_object_or_404(
            Pregao.objects.select_for_update() if request.method == "POST" else Pregao,
            id=pregao_id,
            tipo_certame=Pregao.TIPO_PREGAO_PRESENCIAL,
        )

        # Pregões finalizados podem ser abertos somente para ajuste posterior
        # de MARCA. Não sincronizamos/criamos PregaoItem nesse estado, pois a
        # estrutura do certame e seus quantitativos devem permanecer imutáveis.
        if pregao.status != Pregao.STATUS_FINALIZADO:
            garantir_itens_pregao_para_propostas(pregao)

        itens_pregao = list(
            itens_operacionais(pregao)
            .select_related("item")
            .order_by("ordem", "item__nome_item")
        )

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

    # ============================================================
    # MODO 1: CADASTRO POR ITEM
    # ============================================================
    if modo == "item" and pregao and item_id:
        item_pregao = itens_operacionais(pregao).select_related("item").filter(id=item_id).first()
        if item_pregao is None:
            messages.warning(request, "Este item não pertence mais à lista de produtos válidos do certame.")
            return redirect(f"{request.path}?modo=item&pregao={pregao.id}")

        propostas_salvas = {
            proposta.fornecedor_id: proposta
            for proposta in PropostaInicialItem.objects.filter(
                pregao=pregao,
                pregao_item=item_pregao,
            )
        }

    # ============================================================
    # MODO 2: CADASTRO POR FORNECEDOR
    # ============================================================
    if modo == "fornecedor" and pregao and fornecedor_id:
        fornecedor_selecionado = next(
            (
                fornecedor
                for fornecedor in fornecedores
                if str(fornecedor.id) == str(fornecedor_id)
            ),
            None,
        )

        if not fornecedor_selecionado:
            messages.error(
                request,
                "O fornecedor selecionado não está ativo neste pregão.",
            )
            return redirect(
                f"{request.path}?modo=fornecedor&pregao={pregao.id}"
            )

        propostas_salvas = {
            proposta.pregao_item_id: proposta
            for proposta in PropostaInicialItem.objects.filter(
                pregao=pregao,
                fornecedor=fornecedor_selecionado,
            )
        }

    if request.method == "POST":
        if not pregao:
            messages.error(request, "Selecione o pregão.")
            return redirect("pregoes:propostas_iniciais")

        # ========================================================
        # AJUSTE DE MARCA APÓS FINALIZAÇÃO DO PREGÃO
        # ========================================================
        # Após a finalização, somente a marca de propostas JÁ EXISTENTES e
        # participantes pode ser alterada. Preço inicial, participação,
        # fornecedor, itens, lances e resultado permanecem intocados.
        if pregao.status == Pregao.STATUS_FINALIZADO:
            # ----------------------------------------------------
            # AJUSTE POR ITEM
            # ----------------------------------------------------
            if modo == "item":
                if not item_pregao:
                    messages.error(request, "Selecione o pregão e o item.")
                    return redirect(
                        f"{request.path}?modo=item&pregao={pregao.id}"
                    )

                propostas_existentes = list(
                    PropostaInicialItem.objects.filter(
                        pregao=pregao,
                        pregao_item=item_pregao,
                        participa=True,
                    ).select_related("fornecedor")
                )

                erros = []
                alteradas = []

                for proposta in propostas_existentes:
                    nome_campo = f"marca_{proposta.fornecedor_id}"

                    # Só processa propostas exibidas no formulário. Isso
                    # impede qualquer criação/alteração por POST forjado.
                    if nome_campo not in request.POST:
                        continue

                    marca = (request.POST.get(nome_campo) or "").strip()

                    if not marca:
                        erros.append(
                            f"Informe a marca para o fornecedor "
                            f"{proposta.fornecedor.razao_social}."
                        )
                        continue

                    if marca != (proposta.marca or "").strip():
                        alteradas.append((proposta, marca))

                if erros:
                    for erro in erros:
                        messages.error(request, erro)
                    return redirect(
                        f"{request.path}?modo=item&pregao={pregao.id}"
                        f"&item={item_pregao.id}"
                    )

                with transaction.atomic():
                    for proposta, marca in alteradas:
                        proposta.marca = marca
                        proposta.save(update_fields=["marca", "atualizado_em"])

                messages.success(
                    request,
                    f"Alteração de marca pós-pregão salva com sucesso. "
                    f"Marcas alteradas: {len(alteradas)}.",
                )

                if request.POST.get("acao") == "salvar_avancar":
                    proximo_item = (
                        itens_operacionais(pregao).filter(
                            ordem__gt=item_pregao.ordem,
                        )
                        .select_related("item")
                        .order_by("ordem", "item__nome_item")
                        .first()
                    )
                    if proximo_item:
                        return redirect(
                            f"{request.path}?modo=item&pregao={pregao.id}"
                            f"&item={proximo_item.id}"
                        )

                return redirect(
                    f"{request.path}?modo=item&pregao={pregao.id}"
                    f"&item={item_pregao.id}"
                )

            # ----------------------------------------------------
            # AJUSTE POR FORNECEDOR
            # ----------------------------------------------------
            if modo == "fornecedor":
                if not fornecedor_selecionado:
                    messages.error(
                        request,
                        "Selecione o pregão e o fornecedor.",
                    )
                    return redirect(
                        f"{request.path}?modo=fornecedor&pregao={pregao.id}"
                    )

                propostas_existentes = list(
                    PropostaInicialItem.objects.filter(
                        pregao=pregao,
                        fornecedor=fornecedor_selecionado,
                        participa=True,
                        pregao_item_id__in=itens_operacionais(pregao).values_list("pk", flat=True),
                    ).select_related("pregao_item", "pregao_item__item")
                )

                erros = []
                alteradas = []

                for proposta in propostas_existentes:
                    nome_campo = f"marca_item_{proposta.pregao_item_id}"

                    if nome_campo not in request.POST:
                        continue

                    marca = (request.POST.get(nome_campo) or "").strip()

                    if not marca:
                        erros.append(
                            f"Informe a marca do item "
                            f"{proposta.pregao_item.ordem} - "
                            f"{proposta.pregao_item.item.nome_item}."
                        )
                        continue

                    if marca != (proposta.marca or "").strip():
                        alteradas.append((proposta, marca))

                if erros:
                    for erro in erros:
                        messages.error(request, erro)
                    return redirect(
                        f"{request.path}?modo=fornecedor&pregao={pregao.id}"
                        f"&fornecedor={fornecedor_selecionado.id}"
                    )

                with transaction.atomic():
                    for proposta, marca in alteradas:
                        proposta.marca = marca
                        proposta.save(update_fields=["marca", "atualizado_em"])

                messages.success(
                    request,
                    f"Alteração de marca pós-pregão salva com sucesso para "
                    f"{fornecedor_selecionado.razao_social}. "
                    f"Marcas alteradas: {len(alteradas)}.",
                )
                return redirect(
                    f"{request.path}?modo=fornecedor&pregao={pregao.id}"
                    f"&fornecedor={fornecedor_selecionado.id}"
                )

        if pregao.status not in [
            Pregao.STATUS_NAO_INICIADO,
            Pregao.STATUS_EM_ANDAMENTO,
        ]:
            messages.error(
                request,
                "Este pregão não permite alteração de propostas iniciais.",
            )
            return redirect("pregoes:propostas_iniciais")

        # --------------------------------------------------------
        # SALVAR POR ITEM
        # --------------------------------------------------------
        if modo == "item":
            if not item_pregao:
                messages.error(request, "Selecione o pregão e o item.")
                return redirect(
                    f"{request.path}?modo=item&pregao={pregao.id}"
                )

            erros = []
            salvos = 0

            for fornecedor in fornecedores:
                participa = request.POST.get(
                    f"participa_{fornecedor.id}"
                ) == "on"
                marca = request.POST.get(
                    f"marca_{fornecedor.id}",
                    "",
                ).strip()
                preco_texto = request.POST.get(
                    f"preco_inicial_{fornecedor.id}",
                    "",
                ).strip()

                if not participa:
                    PropostaInicialItem.objects.update_or_create(
                        pregao=pregao,
                        pregao_item=item_pregao,
                        fornecedor=fornecedor,
                        defaults={
                            "participa": False,
                            "marca": "",
                            "preco_inicial": None,
                        },
                    )
                    salvos += 1
                    continue

                if not marca:
                    erros.append(
                        f"Informe a marca para o fornecedor "
                        f"{fornecedor.razao_social}, ou desmarque a opção Participa."
                    )
                    continue

                if not preco_texto:
                    erros.append(
                        f"Informe o preço inicial para o fornecedor "
                        f"{fornecedor.razao_social}, ou desmarque a opção Participa."
                    )
                    continue

                preco_texto = preco_texto.replace(",", ".")

                try:
                    preco_inicial = Decimal(preco_texto)
                except InvalidOperation:
                    erros.append(
                        f"Preço inicial inválido para o fornecedor "
                        f"{fornecedor.razao_social}."
                    )
                    continue

                if preco_inicial <= 0:
                    erros.append(
                        f"O preço inicial do fornecedor "
                        f"{fornecedor.razao_social} deve ser maior que zero."
                    )
                    continue

                PropostaInicialItem.objects.update_or_create(
                    pregao=pregao,
                    pregao_item=item_pregao,
                    fornecedor=fornecedor,
                    defaults={
                        "participa": True,
                        "marca": marca,
                        "preco_inicial": preco_inicial,
                    },
                )
                salvos += 1

            if erros:
                for erro in erros:
                    messages.error(request, erro)

                propostas_salvas = {
                    proposta.fornecedor_id: proposta
                    for proposta in PropostaInicialItem.objects.filter(
                        pregao=pregao,
                        pregao_item=item_pregao,
                    )
                }

                return render(
                    request,
                    "pregoes/propostas_iniciais.html",
                    {
                        "pregoes": pregoes_lista,
                        "modo": modo,
                        "pregao": pregao,
                        "itens_pregao": itens_pregao,
                        "item_pregao": item_pregao,
                        "fornecedores": fornecedores,
                        "fornecedor_selecionado": None,
                        "propostas_salvas": propostas_salvas,
                        "proposta_digital_import_token": proposta_digital_import_token,
            "pode_controlar_propostas_digitais": pode_controlar_propostas_digitais,
                    },
                )

            messages.success(
                request,
                f"Propostas iniciais salvas com sucesso. Registros salvos: {salvos}.",
            )

            acao = request.POST.get("acao")

            if acao == "salvar_avancar":
                proximo_item = (
                    itens_operacionais(pregao).filter(
                        ordem__gt=item_pregao.ordem,
                    )
                    .select_related("item")
                    .order_by("ordem", "item__nome_item")
                    .first()
                )

                if proximo_item:
                    return redirect(
                        f"{request.path}?modo=item&pregao={pregao.id}"
                        f"&item={proximo_item.id}"
                    )

                messages.success(
                    request,
                    "Este era o último item do pregão. Não há próximo item para avançar.",
                )

            return redirect(
                f"{request.path}?modo=item&pregao={pregao.id}"
                f"&item={item_pregao.id}"
            )

        # --------------------------------------------------------
        # SALVAR POR FORNECEDOR
        # --------------------------------------------------------
        if modo == "fornecedor":
            if not fornecedor_selecionado:
                messages.error(
                    request,
                    "Selecione o pregão e o fornecedor.",
                )
                return redirect(
                    f"{request.path}?modo=fornecedor&pregao={pregao.id}"
                )

            erros = []
            dados_validados = []
            proposta_digital_para_importar_id = None

            # Se a tela foi preenchida por uma Proposta Digital, o token assinado
            # confirma que o código foi validado para este Pregão + Fornecedor.
            if proposta_digital_import_token:
                try:
                    dados_importacao = signing.loads(
                        proposta_digital_import_token,
                        salt=PROPOSTA_DIGITAL_IMPORTACAO_SALT,
                        max_age=PROPOSTA_DIGITAL_IMPORTACAO_MAX_AGE,
                    )
                except signing.SignatureExpired:
                    erros.append(
                        "A autorização da Proposta Digital expirou. "
                        "Informe o código novamente antes de salvar."
                    )
                except signing.BadSignature:
                    erros.append(
                        "Não foi possível validar a Proposta Digital importada. "
                        "Informe o código novamente."
                    )
                else:
                    if (
                        not pode_controlar_propostas_digitais
                        or str(dados_importacao.get("pregao_id")) != str(pregao.id)
                        or str(dados_importacao.get("fornecedor_id"))
                        != str(fornecedor_selecionado.id)
                    ):
                        erros.append(
                            "A Proposta Digital importada não corresponde ao "
                            "pregão/fornecedor selecionado."
                        )
                    else:
                        proposta_digital_para_importar_id = (
                            dados_importacao.get("proposta_digital_id")
                        )
                        proposta_digital_validacao = (
                            PropostaDigital.objects.filter(
                                id=proposta_digital_para_importar_id,
                                pregao=pregao,
                                status=PropostaDigital.STATUS_FINALIZADA,
                            )
                            .first()
                        )

                        if not proposta_digital_validacao:
                            erros.append(
                                "Esta Proposta Digital não está mais disponível "
                                "para importação."
                            )
                        else:
                            cnpj_fornecedor = _somente_digitos(
                                fornecedor_selecionado.cnpj
                            )
                            cnpj_hash_fornecedor = hashlib.sha256(
                                cnpj_fornecedor.encode("utf-8")
                            ).hexdigest()

                            if (
                                len(cnpj_fornecedor) != 14
                                or not hmac.compare_digest(
                                    proposta_digital_validacao.cnpj_hash,
                                    cnpj_hash_fornecedor,
                                )
                                or not hmac.compare_digest(
                                    proposta_digital_validacao.codigo_hash,
                                    str(dados_importacao.get("codigo_hash") or ""),
                                )
                                or not hmac.compare_digest(
                                    proposta_digital_validacao.estrutura_hash,
                                    str(dados_importacao.get("estrutura_hash") or ""),
                                )
                                or not hmac.compare_digest(
                                    str(dados_importacao.get("assinatura_estrutura_atual") or ""),
                                    _estrutura_atual_para_importacao_digital(pregao)[1],
                                )
                            ):
                                erros.append(
                                    "A validação da Proposta Digital não confere ou a estrutura mudou "
                                    "durante a importação. Atualize a página e informe o código novamente."
                                )

            # Primeiro valida tudo. Só grava depois que todas as linhas
            # selecionadas estiverem corretas.
            for pi in itens_pregao:
                participa = request.POST.get(
                    f"participa_item_{pi.id}"
                ) == "on"
                marca = request.POST.get(
                    f"marca_item_{pi.id}",
                    "",
                ).strip()
                preco_texto = request.POST.get(
                    f"preco_item_{pi.id}",
                    "",
                ).strip()

                if not participa:
                    dados_validados.append(
                        {
                            "pregao_item": pi,
                            "participa": False,
                            "marca": "",
                            "preco_inicial": None,
                        }
                    )
                    continue

                if not marca:
                    erros.append(
                        f"Informe a marca do item {pi.ordem} - "
                        f"{pi.item.nome_item}, ou desmarque a participação."
                    )
                    continue

                if not preco_texto:
                    erros.append(
                        f"Informe o preço inicial do item {pi.ordem} - "
                        f"{pi.item.nome_item}, ou desmarque a participação."
                    )
                    continue

                preco_normalizado = preco_texto.replace(",", ".")

                try:
                    preco_inicial = Decimal(preco_normalizado)
                except InvalidOperation:
                    erros.append(
                        f"Preço inicial inválido para o item {pi.ordem} - "
                        f"{pi.item.nome_item}."
                    )
                    continue

                if preco_inicial <= 0:
                    erros.append(
                        f"O preço inicial do item {pi.ordem} - "
                        f"{pi.item.nome_item} deve ser maior que zero."
                    )
                    continue

                dados_validados.append(
                    {
                        "pregao_item": pi,
                        "participa": True,
                        "marca": marca,
                        "preco_inicial": preco_inicial,
                    }
                )

            if erros:
                for erro in erros:
                    messages.error(request, erro)

                # Mantém na tela exatamente o que o usuário acabou de digitar.
                propostas_digitadas = {}
                for pi in itens_pregao:
                    participa = request.POST.get(
                        f"participa_item_{pi.id}"
                    ) == "on"

                    propostas_digitadas[pi.id] = {
                        "participa": participa,
                        "marca": request.POST.get(
                            f"marca_item_{pi.id}",
                            "",
                        ).strip(),
                        "preco_inicial": request.POST.get(
                            f"preco_item_{pi.id}",
                            "",
                        ).strip(),
                    }

                return render(
                    request,
                    "pregoes/propostas_iniciais.html",
                    {
                        "pregoes": pregoes_lista,
                        "modo": modo,
                        "pregao": pregao,
                        "itens_pregao": itens_pregao,
                        "item_pregao": None,
                        "fornecedores": fornecedores,
                        "fornecedor_selecionado": fornecedor_selecionado,
                        "propostas_salvas": propostas_digitadas,
                        "proposta_digital_import_token": proposta_digital_import_token,
            "pode_controlar_propostas_digitais": pode_controlar_propostas_digitais,
                    },
                )

            salvos = 0
            participantes = 0

            try:
                with transaction.atomic():
                    proposta_digital_bloqueada = None

                    if proposta_digital_para_importar_id:
                        pregao_bloqueado = Pregao.objects.select_for_update().get(pk=pregao.pk)
                        if pregao_bloqueado.status not in [Pregao.STATUS_NAO_INICIADO, Pregao.STATUS_EM_ANDAMENTO]:
                            raise ValidationError("O pregão não está mais disponível para importação.")
                        proposta_digital_bloqueada = (
                            PropostaDigital.objects.select_for_update()
                            .filter(
                                id=proposta_digital_para_importar_id,
                                pregao=pregao,
                            )
                            .first()
                        )

                        if (
                            not proposta_digital_bloqueada
                            or proposta_digital_bloqueada.status
                            != PropostaDigital.STATUS_FINALIZADA
                        ):
                            raise ValidationError(
                                "Esta Proposta Digital já foi importada, invalidada "
                                "ou não está mais disponível."
                            )

                        cnpj_fornecedor = _somente_digitos(
                            fornecedor_selecionado.cnpj
                        )
                        cnpj_hash_fornecedor = hashlib.sha256(
                            cnpj_fornecedor.encode("utf-8")
                        ).hexdigest()

                        if (
                            len(cnpj_fornecedor) != 14
                            or not hmac.compare_digest(
                                proposta_digital_bloqueada.cnpj_hash,
                                cnpj_hash_fornecedor,
                            )
                            or not hmac.compare_digest(
                                proposta_digital_bloqueada.codigo_hash,
                                str(dados_importacao.get("codigo_hash") or ""),
                            )
                            or not hmac.compare_digest(
                                proposta_digital_bloqueada.estrutura_hash,
                                str(dados_importacao.get("estrutura_hash") or ""),
                            )
                            or not hmac.compare_digest(
                                str(dados_importacao.get("assinatura_estrutura_atual") or ""),
                                _estrutura_atual_para_importacao_digital(pregao_bloqueado)[1],
                            )
                        ):
                            raise ValidationError(
                                "A Proposta Digital não corresponde ao "
                                "pregão/fornecedor selecionado."
                            )

                    if proposta_digital_bloqueada:
                        ids_validados = {dados["pregao_item"].pk for dados in dados_validados}
                        ids_atuais = set(itens_operacionais(pregao).values_list("pk", flat=True))
                        if not ids_atuais or ids_validados != ids_atuais:
                            raise ValidationError("A lista de itens mudou. Atualize a página e abra novamente a proposta.")

                    for dados in dados_validados:
                        PropostaInicialItem.objects.update_or_create(
                            pregao=pregao,
                            pregao_item=dados["pregao_item"],
                            fornecedor=fornecedor_selecionado,
                            defaults={
                                "participa": dados["participa"],
                                "marca": dados["marca"],
                                "preco_inicial": dados["preco_inicial"],
                            },
                        )
                        salvos += 1
                        if dados["participa"]:
                            participantes += 1

                    if proposta_digital_bloqueada:
                        proposta_digital_bloqueada.status = (
                            PropostaDigital.STATUS_IMPORTADA
                        )
                        proposta_digital_bloqueada.fornecedor_importado = (
                            fornecedor_selecionado
                        )
                        proposta_digital_bloqueada.importado_por = request.user
                        proposta_digital_bloqueada.importado_em = timezone.now()
                        proposta_digital_bloqueada.save(
                            update_fields=[
                                "status",
                                "fornecedor_importado",
                                "importado_por",
                                "importado_em",
                            ]
                        )

            except ValidationError as erro_importacao:
                messages.error(request, str(erro_importacao))
                return redirect(
                    f"{request.path}?modo=fornecedor&pregao={pregao.id}"
                    f"&fornecedor={fornecedor_selecionado.id}"
                )

            mensagem_sucesso = (
                f"Propostas do fornecedor {fornecedor_selecionado.razao_social} "
                f"salvas com sucesso. Itens participantes: {participantes}. "
                f"Registros processados: {salvos}."
            )

            if proposta_digital_para_importar_id:
                mensagem_sucesso += " Proposta Digital marcada como importada."

            messages.success(request, mensagem_sucesso)

            return redirect(
                f"{request.path}?modo=fornecedor&pregao={pregao.id}"
                f"&fornecedor={fornecedor_selecionado.id}"
            )

    return render(
        request,
        "pregoes/propostas_iniciais.html",
        {
            "pregoes": pregoes_lista,
            "modo": modo,
            "pregao": pregao,
            "itens_pregao": itens_pregao,
            "item_pregao": item_pregao,
            "fornecedores": fornecedores,
            "fornecedor_selecionado": fornecedor_selecionado,
            "propostas_salvas": propostas_salvas,
            "proposta_digital_import_token": proposta_digital_import_token,
            "pode_controlar_propostas_digitais": pode_controlar_propostas_digitais,
            "ajuste_marca_pos_pregao": bool(
                pregao and pregao.status == Pregao.STATUS_FINALIZADO
            ),
        },
    )

