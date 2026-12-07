"""Escopo de itens operacionais: o quantitativo positivo é a fonte de verdade."""
from django.db.models import Q
from .models import Pregao, PregaoItem, QuantitativoPregao, QuantitativoEscola


def quantitativos_validos(pregao):
    return QuantitativoPregao.objects.filter(pregao=pregao, quantidade__gt=0)


def itens_com_quantitativo(pregao):
    return PregaoItem.objects.filter(
        pregao=pregao,
        item_id__in=quantitativos_validos(pregao).values_list("item_id", flat=True),
    )


def itens_operacionais(pregao):
    # A finalização não deve fazer reaparecer resíduos sem disputa. Mantém
    # visíveis registros históricos efetivos de certames já finalizados,
    # mesmo se o quantitativo antigo estiver ausente por inconsistência legada.
    if pregao.status == Pregao.STATUS_FINALIZADO:
        return PregaoItem.objects.filter(pregao=pregao).filter(
            Q(item_id__in=quantitativos_validos(pregao).values_list("item_id", flat=True))
            | Q(pk__in=residuos_com_historico(pregao).order_by().values_list("pk", flat=True))
        )
    return itens_com_quantitativo(pregao)


def itens_residuais(pregao):
    return PregaoItem.objects.filter(pregao=pregao).exclude(
        item_id__in=quantitativos_validos(pregao).values_list("item_id", flat=True),
    )


def residuos_com_historico(pregao):
    """Não permite finalizar silenciosamente um item sem quantidade com disputa/resultado.
    A mera abertura da tela e as propostas iniciais não são disputa registrada.
    """
    return itens_residuais(pregao).filter(
        ~Q(status__in=(PregaoItem.STATUS_PENDENTE, PregaoItem.STATUS_EM_DISPUTA))
        | Q(menor_lance__isnull=False) | Q(fornecedor_vencedor__isnull=False)
        | Q(encerrado_em__isnull=False) | Q(lances__isnull=False)
        | Q(desistencias__isnull=False) | Q(resultado__isnull=False)
        | Q(beneficios_me_epp__isnull=False)
        | Q(item_id__in=QuantitativoEscola.objects.filter(pregao=pregao, quantidade__gt=0).values_list("item_id", flat=True))
    ).distinct()


def remover_residuos_sem_vinculos(pregao, registros):
    """Somente antes do início, sem apagar médias, propostas ou qualquer vínculo.
    Chamador mantém bloqueio do certame dentro de uma transação.
    Os pacotes digitais históricos permanecem intactos e identificados pelo produto.
    """
    if pregao.tipo_certame != Pregao.TIPO_PREGAO_PRESENCIAL or pregao.status != Pregao.STATUS_NAO_INICIADO:
        return set()
    ativos = set(quantitativos_validos(pregao).values_list("item_id", flat=True))
    escolas = set(QuantitativoEscola.objects.filter(pregao=pregao).values_list("item_id", flat=True))
    removidos = set()
    for registro in registros:
        if (registro.item_id in ativos or registro.item_id in escolas
            or registro.status != PregaoItem.STATUS_PENDENTE
            or registro.iniciado_em or registro.encerrado_em
            or registro.menor_lance is not None or registro.media_preco is not None
            or registro.fornecedor_atual_id or registro.fornecedor_vencedor_id):
            continue
        # Inspeciona relações reversas reais, inclusive modelos de outros apps.
        # Não usa CASCADE para apagar propostas ou registros de disputa.
        vinculado = any(
            rel.related_model._base_manager.filter(**{rel.field.attname: registro.pk}).exists()
            for rel in PregaoItem._meta.related_objects
            if rel.one_to_many or rel.one_to_one
        )
        if vinculado or any(rel.many_to_many for rel in PregaoItem._meta.related_objects):
            continue
        pk = registro.pk
        registro.delete()
        removidos.add(pk)
    return removidos
