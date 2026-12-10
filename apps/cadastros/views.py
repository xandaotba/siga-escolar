import json
import re
import unicodedata
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode
from urllib.request import Request, urlopen

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.core.exceptions import ValidationError
from django.core.paginator import Paginator
from django.http import JsonResponse
from django.shortcuts import get_object_or_404, redirect, render
from django.urls import reverse
from django.utils.cache import add_never_cache_headers
from django.views.decorators.http import require_GET

from .forms import EscolaForm, FornecedorForm, ItemForm, MunicipioForm
from .models import Escola, Fornecedor, Item, Municipio, UnidadeMedida, validar_cnpj



def paginar_queryset(request, queryset, por_pagina=25):
    paginator = Paginator(queryset, por_pagina)
    numero_pagina = request.GET.get("page")
    return paginator.get_page(numero_pagina)



def normalizar_codigo_unidade(texto):
    texto = (texto or "").strip().lower()
    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(ch for ch in texto if not unicodedata.combining(ch))
    texto = "".join(ch if ch.isalnum() else "_" for ch in texto)
    texto = "_".join(parte for parte in texto.split("_") if parte)
    return texto[:50]


def garantir_unidades_medida_padrao():
    unidades_padrao = [
        ("kg", "Quilograma", "KG"),
        ("litro", "Litro", "L"),
        ("unidade", "Unidade", "UND"),
        ("pacote", "Pacote", "PCT"),
        ("caixa", "Caixa", "CX"),
        ("duzia", "Dúzia", "DZ"),
    ]

    for codigo, nome, sigla in unidades_padrao:
        UnidadeMedida.objects.get_or_create(
            codigo=codigo,
            defaults={
                "nome": nome,
                "sigla": sigla,
                "ativo": True,
            },
        )


def unidades_medida(request):
    garantir_unidades_medida_padrao()

    if request.method == "POST":
        nome = request.POST.get("nome", "").strip()
        sigla = request.POST.get("sigla", "").strip().upper()
        codigo = request.POST.get("codigo", "").strip()

        if not codigo:
            codigo = normalizar_codigo_unidade(sigla or nome)
        else:
            codigo = normalizar_codigo_unidade(codigo)

        if not nome:
            messages.error(request, "Informe o nome da unidade de medida.")
            return redirect("cadastros:unidades_medida")

        if not codigo:
            messages.error(request, "Não foi possível gerar o código interno da unidade.")
            return redirect("cadastros:unidades_medida")

        if UnidadeMedida.objects.filter(codigo=codigo).exists():
            messages.error(request, "Já existe uma unidade de medida com este código interno.")
            return redirect("cadastros:unidades_medida")

        UnidadeMedida.objects.create(
            nome=nome,
            sigla=sigla,
            codigo=codigo,
        )

        messages.success(request, "Unidade de medida cadastrada com sucesso.")
        return redirect("cadastros:unidades_medida")

    unidades_lista = UnidadeMedida.objects.all().order_by("nome")

    return render(
        request,
        "cadastros/unidades_medida.html",
        {
            "unidades": unidades_lista,
            "modo_edicao": False,
            "unidade_edicao": None,
        },
    )


def editar_unidade_medida(request, unidade_id):
    garantir_unidades_medida_padrao()

    unidade = get_object_or_404(UnidadeMedida, id=unidade_id)

    if request.method == "POST":
        nome = request.POST.get("nome", "").strip()
        sigla = request.POST.get("sigla", "").strip().upper()
        codigo = request.POST.get("codigo", "").strip()

        if not codigo:
            codigo = unidade.codigo
        else:
            codigo = normalizar_codigo_unidade(codigo)

        if not nome:
            messages.error(request, "Informe o nome da unidade de medida.")
            return redirect("cadastros:editar_unidade_medida", unidade_id=unidade.id)

        if UnidadeMedida.objects.filter(codigo=codigo).exclude(id=unidade.id).exists():
            messages.error(request, "Já existe outra unidade de medida com este código interno.")
            return redirect("cadastros:editar_unidade_medida", unidade_id=unidade.id)

        unidade.nome = nome
        unidade.sigla = sigla
        unidade.codigo = codigo
        unidade.save(update_fields=["nome", "sigla", "codigo", "atualizado_em"])

        messages.success(request, "Unidade de medida atualizada com sucesso.")
        return redirect("cadastros:unidades_medida")

    unidades_lista = UnidadeMedida.objects.all().order_by("nome")

    return render(
        request,
        "cadastros/unidades_medida.html",
        {
            "unidades": unidades_lista,
            "modo_edicao": True,
            "unidade_edicao": unidade,
        },
    )


def alternar_status_unidade_medida(request, unidade_id):
    unidade = get_object_or_404(UnidadeMedida, id=unidade_id)

    unidade.ativo = not unidade.ativo
    unidade.save(update_fields=["ativo", "atualizado_em"])

    if unidade.ativo:
        messages.success(request, "Unidade de medida ativada com sucesso.")
    else:
        messages.success(request, "Unidade de medida inativada com sucesso.")

    return redirect("cadastros:unidades_medida")

def municipios(request):
    if request.method == "POST":
        form = MunicipioForm(request.POST)

        if form.is_valid():
            form.save()
            messages.success(request, "Município cadastrado com sucesso.")
            return redirect("cadastros:municipios")

        messages.error(request, "Verifique os dados informados no formulário.")
    else:
        form = MunicipioForm()

    municipios_lista = Municipio.objects.all().order_by("nome")

    return render(
        request,
        "cadastros/municipios.html",
        {
            "form": form,
            "municipios": municipios_lista,
            "modo_edicao": False,
            "municipio_edicao": None,
        },
    )


def editar_municipio(request, municipio_id):
    municipio = get_object_or_404(Municipio, id=municipio_id)

    if request.method == "POST":
        form = MunicipioForm(request.POST, instance=municipio)

        if form.is_valid():
            form.save()
            messages.success(request, "Município atualizado com sucesso.")
            return redirect("cadastros:municipios")

        messages.error(request, "Verifique os dados informados no formulário.")
    else:
        form = MunicipioForm(instance=municipio)

    municipios_lista = Municipio.objects.all().order_by("nome")

    return render(
        request,
        "cadastros/municipios.html",
        {
            "form": form,
            "municipios": municipios_lista,
            "modo_edicao": True,
            "municipio_edicao": municipio,
        },
    )


def alternar_status_municipio(request, municipio_id):
    municipio = get_object_or_404(Municipio, id=municipio_id)

    municipio.ativo = not municipio.ativo
    municipio.save(update_fields=["ativo", "atualizado_em"])

    if municipio.ativo:
        messages.success(request, "Município ativado com sucesso.")
    else:
        messages.success(request, "Município inativado com sucesso.")

    return redirect("cadastros:municipios")


def _somente_digitos_cnpj(valor):
    return re.sub(r"\D", "", str(valor or ""))


def _formatar_cnpj(valor):
    cnpj = _somente_digitos_cnpj(valor)
    if len(cnpj) != 14:
        return valor or ""

    return (
        f"{cnpj[0:2]}.{cnpj[2:5]}.{cnpj[5:8]}/"
        f"{cnpj[8:12]}-{cnpj[12:14]}"
    )


def _formatar_cep(valor):
    cep = re.sub(r"\D", "", str(valor or ""))
    if len(cep) == 8:
        return f"{cep[:5]}-{cep[5:]}"
    return str(valor or "").strip()


def _formatar_telefone_cnpj(valor):
    telefone = re.sub(r"\D", "", str(valor or ""))

    if len(telefone) == 11:
        return f"({telefone[:2]}) {telefone[2:7]}-{telefone[7:]}"

    if len(telefone) == 10:
        return f"({telefone[:2]}) {telefone[2:6]}-{telefone[6:]}"

    return str(valor or "").strip()


def _texto_endereco_cnpj(dados):
    tipo_logradouro = str(dados.get("descricao_tipo_de_logradouro") or "").strip()
    logradouro = str(dados.get("logradouro") or "").strip()

    if tipo_logradouro and logradouro:
        if not logradouro.casefold().startswith(tipo_logradouro.casefold()):
            logradouro = f"{tipo_logradouro} {logradouro}"
    elif tipo_logradouro and not logradouro:
        logradouro = tipo_logradouro

    numero = str(dados.get("numero") or "").strip()
    complemento = str(dados.get("complemento") or "").strip()
    bairro = str(dados.get("bairro") or "").strip()
    municipio = str(dados.get("municipio") or "").strip()
    uf = str(dados.get("uf") or "").strip().upper()
    cep = _formatar_cep(dados.get("cep"))

    partes = []

    if logradouro:
        partes.append(logradouro)

    if numero:
        partes.append(numero)

    if complemento:
        partes.append(complemento)

    if bairro:
        partes.append(bairro)

    if municipio and uf:
        partes.append(f"{municipio} - {uf}")
    elif municipio:
        partes.append(municipio)
    elif uf:
        partes.append(uf)

    if cep:
        partes.append(cep)

    return ", ".join(partes)[:255]


def _formatar_data_iso_br(valor):
    valor = str(valor or "").strip()
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", valor):
        ano, mes, dia = valor.split("-")
        return f"{dia}/{mes}/{ano}"
    return valor


def _normalizar_cnpj_ws(dados):
    """Adapta a API pública CNPJ.ws ao formato cadastral já usado pelo SIGA."""
    if not isinstance(dados, dict) or not isinstance(dados.get("estabelecimento"), dict):
        raise ValueError("Resposta cadastral incompleta")
    estabelecimento = dados["estabelecimento"]

    def descricao(objeto, campo="descricao"):
        return objeto.get(campo) if isinstance(objeto, dict) else ""

    def telefone(indice):
        numero = _somente_digitos_cnpj(estabelecimento.get(f"telefone{indice}"))
        ddd = _somente_digitos_cnpj(estabelecimento.get(f"ddd{indice}"))
        return ddd + numero if len(ddd) == 2 and len(numero) in (8, 9) else numero

    return {
        "cnpj": estabelecimento.get("cnpj"),
        "razao_social": dados.get("razao_social"),
        "nome_fantasia": estabelecimento.get("nome_fantasia"),
        "descricao_tipo_de_logradouro": estabelecimento.get("tipo_logradouro"),
        "logradouro": estabelecimento.get("logradouro"),
        "numero": estabelecimento.get("numero"),
        "complemento": estabelecimento.get("complemento"),
        "bairro": estabelecimento.get("bairro"),
        "municipio": descricao(estabelecimento.get("cidade"), "nome"),
        "uf": descricao(estabelecimento.get("estado"), "sigla"),
        "cep": estabelecimento.get("cep"),
        "ddd_telefone_1": telefone(1),
        "ddd_telefone_2": telefone(2),
        "email": estabelecimento.get("email"),
        "porte": descricao(dados.get("porte")),
        "descricao_situacao_cadastral": estabelecimento.get("situacao_cadastral"),
        "natureza_juridica": descricao(dados.get("natureza_juridica")),
        "cnae_fiscal_descricao": descricao(estabelecimento.get("atividade_principal")),
        "data_inicio_atividade": estabelecimento.get("data_inicio_atividade"),
        "descricao_identificador_matriz_filial": estabelecimento.get("tipo"),
    }


def _consultar_fontes_cnpj(cnpj):
    """Consulta sequencial, sem repetições e sem registrar dados cadastrais em logs."""
    fontes = (
        ("BrasilAPI", f"https://brasilapi.com.br/api/cnpj/v1/{cnpj}", None),
        ("CNPJ.ws", f"https://publica.cnpj.ws/cnpj/{cnpj}", _normalizar_cnpj_ws),
    )
    falhas = []
    for fonte, url, normalizador in fontes:
        requisicao = Request(url, headers={
            "Accept": "application/json", "User-Agent": "SIGA-Escolar/1.0",
        })
        try:
            with urlopen(requisicao, timeout=6) as resposta:
                dados = json.loads(resposta.read(2_000_001).decode("utf-8"))
            if normalizador:
                dados = normalizador(dados)
            # Nunca carregar informações de outro estabelecimento ou resposta vazia.
            if (not isinstance(dados, dict)
                    or _somente_digitos_cnpj(dados.get("cnpj")) != cnpj
                    or not str(dados.get("razao_social") or "").strip()):
                raise ValueError("Resposta cadastral incompatível")
            return dados, fonte, falhas
        except HTTPError as erro:
            falhas.append((fonte, erro.code))
            erro.close()
        except (OSError, URLError, ValueError):
            falhas.append((fonte, 503))
    return None, None, falhas


@login_required
@require_GET
def consultar_cnpj_fornecedor(request):
    """
    Consulta cadastral de CNPJ via BrasilAPI, com CNPJ.ws como alternativa.

    A rota devolve somente os dados necessários à tela de fornecedores.
    Se a API externa estiver indisponível, o cadastro manual continua funcionando.
    """
    cnpj = _somente_digitos_cnpj(request.GET.get("cnpj"))

    if len(cnpj) != 14:
        return JsonResponse(
            {
                "ok": False,
                "mensagem": "Informe um CNPJ com 14 dígitos.",
            },
            status=400,
        )

    try:
        validar_cnpj(cnpj)
    except ValidationError:
        return JsonResponse(
            {
                "ok": False,
                "mensagem": "CNPJ inválido. Confira os números informados.",
            },
            status=400,
        )

    dados, fonte, falhas = _consultar_fontes_cnpj(cnpj)
    if dados is None:
        codigos = [codigo for _, codigo in falhas]
        if codigos and all(codigo == 404 for codigo in codigos):
            mensagem = "CNPJ não localizado nas bases consultadas. Isso não significa que esteja inválido ou inativo. Consulte a Receita Federal e preencha os dados manualmente."
            status = 404
        elif 429 in codigos:
            mensagem = "Limite de consultas atingido em uma das bases. Tente novamente mais tarde ou preencha os dados manualmente."
            status = 429
        else:
            mensagem = "Não foi possível concluir a consulta nas bases externas. Confira o CNPJ na Receita Federal e preencha os dados manualmente."
            status = 503
        return JsonResponse({"ok": False, "mensagem": mensagem}, status=status)

    telefone = (
        dados.get("ddd_telefone_1")
        or dados.get("ddd_telefone_2")
        or ""
    )

    porte = str(
        dados.get("porte")
        or dados.get("descricao_porte")
        or ""
    ).strip()

    porte_normalizado = unicodedata.normalize("NFKD", porte.upper())
    porte_normalizado = "".join(
        ch for ch in porte_normalizado
        if not unicodedata.combining(ch)
    )

    if porte_normalizado in {"MICRO EMPRESA", "MICROEMPRESA", "EMPRESA DE PEQUENO PORTE"}:
        eh_me_epp = True
    elif porte_normalizado == "DEMAIS":
        eh_me_epp = False
    else:
        # Ausência de informação não deve desmarcar a opção preenchida pelo usuário.
        eh_me_epp = None

    situacao = str(
        dados.get("descricao_situacao_cadastral") or ""
    ).strip().upper()

    return JsonResponse(
        {
            "ok": True,
            "fonte": fonte,
            "dados": {
                "cnpj": _formatar_cnpj(dados.get("cnpj") or cnpj),
                "razao_social": str(dados.get("razao_social") or "").strip(),
                "nome_fantasia": str(dados.get("nome_fantasia") or "").strip(),
                "endereco": _texto_endereco_cnpj(dados),
                "telefone": _formatar_telefone_cnpj(telefone),
                "email": str(dados.get("email") or "").strip().lower(),
                "situacao_cadastral": situacao,
                "porte": porte,
                "fornecedor_me_epp": eh_me_epp,
                "natureza_juridica": str(
                    dados.get("natureza_juridica") or ""
                ).strip(),
                "cnae_principal": str(
                    dados.get("cnae_fiscal_descricao") or ""
                ).strip(),
                "data_abertura": _formatar_data_iso_br(
                    dados.get("data_inicio_atividade")
                ),
                "matriz_filial": str(
                    dados.get("descricao_identificador_matriz_filial") or ""
                ).strip(),
            },
        }
    )


def _busca_fornecedores(request):
    return request.GET.get("busca", "").strip()[:255]


def _pagina_fornecedores(request):
    busca = _busca_fornecedores(request)
    queryset = Fornecedor.objects.all().order_by("razao_social", "pk")
    # Filtra toda a base antes de paginar. Aceita partes do nome e
    # várias palavras, independentemente de maiúsculas/minúsculas.
    for termo in busca.split():
        queryset = queryset.filter(razao_social__icontains=termo)
    return {"fornecedores": paginar_queryset(request, queryset), "busca_fornecedores": busca}


def _resposta_lista_fornecedores(request):
    resposta = render(request, "cadastros/_lista_fornecedores.html", _pagina_fornecedores(request))
    resposta["X-SIGA-Lista-Fornecedores"] = "1"
    add_never_cache_headers(resposta)
    return resposta


def _voltar_lista_fornecedores(request):
    parametros = {}
    busca = _busca_fornecedores(request)
    if busca:
        parametros["busca"] = busca
    pagina = request.GET.get("page", "")
    if pagina.isascii() and pagina.isdigit() and len(pagina) <= 9:
        parametros["page"] = pagina
    url = reverse("cadastros:fornecedores")
    return redirect(f"{url}?{urlencode(parametros)}" if parametros else url)


def fornecedores(request):
    if request.method == "GET" and request.GET.get("lista") == "1":
        return _resposta_lista_fornecedores(request)
    if request.method == "POST":
        form = FornecedorForm(request.POST)

        if form.is_valid():
            form.save()
            messages.success(request, "Fornecedor cadastrado com sucesso.")
            return redirect("cadastros:fornecedores")

        messages.error(request, "Verifique os dados informados no formulário.")
    else:
        form = FornecedorForm()

    contexto_lista = _pagina_fornecedores(request)

    return render(
        request,
        "cadastros/fornecedores.html",
        {
            "form": form,
            **contexto_lista,
            "modo_edicao": False,
            "fornecedor_edicao": None,
        },
    )


def editar_fornecedor(request, fornecedor_id):
    fornecedor = get_object_or_404(Fornecedor, id=fornecedor_id)
    if request.method == "GET" and request.GET.get("lista") == "1":
        return _resposta_lista_fornecedores(request)

    if request.method == "POST":
        form = FornecedorForm(request.POST, instance=fornecedor)

        if form.is_valid():
            form.save()
            messages.success(request, "Fornecedor atualizado com sucesso.")
            return _voltar_lista_fornecedores(request)

        messages.error(request, "Verifique os dados informados no formulário.")
    else:
        form = FornecedorForm(instance=fornecedor)

    contexto_lista = _pagina_fornecedores(request)

    return render(
        request,
        "cadastros/fornecedores.html",
        {
            "form": form,
            **contexto_lista,
            "modo_edicao": True,
            "fornecedor_edicao": fornecedor,
        },
    )


def alternar_status_fornecedor(request, fornecedor_id):
    fornecedor = get_object_or_404(Fornecedor, id=fornecedor_id)

    fornecedor.ativo = not fornecedor.ativo
    fornecedor.save(update_fields=["ativo", "atualizado_em"])

    if fornecedor.ativo:
        messages.success(request, "Fornecedor ativado com sucesso.")
    else:
        messages.success(request, "Fornecedor inativado com sucesso.")

    return _voltar_lista_fornecedores(request)


def _busca_escolas(request):
    return request.GET.get("busca", "").strip()[:255]


def _pagina_escolas(request):
    busca = _busca_escolas(request)
    queryset = Escola.objects.all().select_related("municipio").order_by("nome_escola", "pk")
    # Filtra toda a base antes de paginar. Aceita partes do nome e
    # várias palavras, independentemente de maiúsculas/minúsculas.
    for termo in busca.split():
        queryset = queryset.filter(nome_escola__icontains=termo)
    return {"escolas": paginar_queryset(request, queryset), "busca_escolas": busca}


def _resposta_lista_escolas(request):
    resposta = render(request, "cadastros/_lista_escolas.html", _pagina_escolas(request))
    resposta["X-SIGA-Lista-Escolas"] = "1"
    add_never_cache_headers(resposta)
    return resposta


def _voltar_lista_escolas(request):
    parametros = {}
    busca = _busca_escolas(request)
    if busca:
        parametros["busca"] = busca
    pagina = request.GET.get("page", "")
    if pagina.isascii() and pagina.isdigit() and len(pagina) <= 9:
        parametros["page"] = pagina
    url = reverse("cadastros:escolas")
    return redirect(f"{url}?{urlencode(parametros)}" if parametros else url)


def escolas(request):
    if request.method == "GET" and request.GET.get("lista") == "1":
        return _resposta_lista_escolas(request)
    if request.method == "POST":
        form = EscolaForm(request.POST)

        if form.is_valid():
            form.save()
            messages.success(request, "Escola cadastrada com sucesso.")
            return redirect("cadastros:escolas")

        messages.error(request, "Verifique os dados informados no formulário.")
    else:
        form = EscolaForm()

    contexto_lista = _pagina_escolas(request)

    return render(
        request,
        "cadastros/escolas.html",
        {
            "form": form,
            **contexto_lista,
            "modo_edicao": False,
            "escola_edicao": None,
        },
    )


def editar_escola(request, escola_id):
    escola = get_object_or_404(Escola, id=escola_id)
    if request.method == "GET" and request.GET.get("lista") == "1":
        return _resposta_lista_escolas(request)

    if request.method == "POST":
        form = EscolaForm(request.POST, instance=escola)

        if form.is_valid():
            form.save()
            messages.success(request, "Escola atualizada com sucesso.")
            return _voltar_lista_escolas(request)

        messages.error(request, "Verifique os dados informados no formulário.")
    else:
        form = EscolaForm(instance=escola)

    contexto_lista = _pagina_escolas(request)

    return render(
        request,
        "cadastros/escolas.html",
        {
            "form": form,
            **contexto_lista,
            "modo_edicao": True,
            "escola_edicao": escola,
        },
    )


def alternar_status_escola(request, escola_id):
    escola = get_object_or_404(Escola, id=escola_id)

    escola.ativo = not escola.ativo
    escola.save(update_fields=["ativo", "atualizado_em"])

    if escola.ativo:
        messages.success(request, "Escola ativada com sucesso.")
    else:
        messages.success(request, "Escola inativada com sucesso.")

    return _voltar_lista_escolas(request)


def _busca_itens(request):
    return request.GET.get("busca", "").strip()[:255]


def _pagina_itens(request):
    busca = _busca_itens(request)
    queryset = Item.objects.all().order_by("nome_item", "pk")
    # Filtra toda a base antes de paginar. Aceita partes do nome e
    # várias palavras, independentemente de maiúsculas/minúsculas.
    for termo in busca.split():
        queryset = queryset.filter(nome_item__icontains=termo)
    return {"itens": paginar_queryset(request, queryset), "busca_itens": busca}


def _resposta_lista_itens(request):
    resposta = render(request, "cadastros/_lista_itens.html", _pagina_itens(request))
    resposta["X-SIGA-Lista-Itens"] = "1"
    add_never_cache_headers(resposta)
    return resposta


def _voltar_lista_itens(request):
    parametros = {}
    busca = _busca_itens(request)
    if busca:
        parametros["busca"] = busca
    pagina = request.GET.get("page", "")
    if pagina.isascii() and pagina.isdigit() and len(pagina) <= 9:
        parametros["page"] = pagina
    url = reverse("cadastros:itens")
    return redirect(f"{url}?{urlencode(parametros)}" if parametros else url)


def itens(request):
    if request.method == "GET" and request.GET.get("lista") == "1":
        return _resposta_lista_itens(request)
    garantir_unidades_medida_padrao()

    if request.method == "POST":
        form = ItemForm(request.POST)

        if form.is_valid():
            form.save()
            messages.success(request, "Item cadastrado com sucesso.")
            return redirect("cadastros:itens")

        messages.error(request, "Verifique os dados informados no formulário.")
    else:
        form = ItemForm()

    contexto_lista = _pagina_itens(request)
    unidades_medida_lista = UnidadeMedida.objects.filter(ativo=True).order_by("nome")

    return render(
        request,
        "cadastros/itens.html",
        {
            "form": form,
            **contexto_lista,
            "unidades_medida": unidades_medida_lista,
            "modo_edicao": False,
            "item_edicao": None,
        },
    )


def editar_item(request, item_id):
    item = get_object_or_404(Item, id=item_id)
    if request.method == "GET" and request.GET.get("lista") == "1":
        return _resposta_lista_itens(request)

    garantir_unidades_medida_padrao()

    if request.method == "POST":
        form = ItemForm(request.POST, instance=item)

        if form.is_valid():
            form.save()
            messages.success(request, "Item atualizado com sucesso.")
            return _voltar_lista_itens(request)

        messages.error(request, "Verifique os dados informados no formulário.")
    else:
        form = ItemForm(instance=item)

    contexto_lista = _pagina_itens(request)
    unidades_medida_lista = UnidadeMedida.objects.filter(ativo=True).order_by("nome")

    unidade_atual = None
    if item.unidade_medida:
        unidade_atual = UnidadeMedida.objects.filter(codigo=item.unidade_medida).first()

    if unidade_atual and not unidade_atual.ativo:
        unidades_medida_lista = list(unidades_medida_lista) + [unidade_atual]

    return render(
        request,
        "cadastros/itens.html",
        {
            "form": form,
            **contexto_lista,
            "unidades_medida": unidades_medida_lista,
            "modo_edicao": True,
            "item_edicao": item,
        },
    )


def alternar_status_item(request, item_id):
    item = get_object_or_404(Item, id=item_id)

    item.ativo = not item.ativo
    item.save(update_fields=["ativo", "atualizado_em"])

    if item.ativo:
        messages.success(request, "Item ativado com sucesso.")
    else:
        messages.success(request, "Item inativado com sucesso.")

    return _voltar_lista_itens(request)