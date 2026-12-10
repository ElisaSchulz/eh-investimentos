"""
Envio agendado dos emails mensais (botão "Agendar Envio" na aba Emails do admin).

O site grava os emails já montados em emails-agendados/agendamento.json, no bucket
privado tarefas-mensais. O workflow "Emails agendados" roda este script a cada 10
minutos: se houver agendamento com o horário já vencido, envia cada email pelo mesmo
Google Apps Script do botão "Disparar Emails" e grava o resumo em "Último disparo"
(email_templates, id ultimo_disparo), como o site faz.

Status do arquivo: agendado → enviando → enviado. Ele passa a "enviando" antes do
primeiro email, então uma segunda execução nunca reenvia.

Precisa das variáveis SUPABASE_URL e SUPABASE_SERVICE_ROLE_KEY (segredo do GitHub).
"""
import json
import os
import time
import urllib.parse
import urllib.request
from datetime import datetime, timezone

from supabase_storage import _objeto, _requisicao, baixar

ARQUIVO = "emails-agendados/agendamento.json"


def agora_iso():
    return datetime.now(timezone.utc).isoformat().replace("+00:00", "Z")


def ler_data(iso):
    return datetime.fromisoformat(iso.replace("Z", "+00:00"))


def salvar_agendamento(ag):
    _requisicao("POST", _objeto(ARQUIVO), json.dumps(ag, ensure_ascii=False).encode("utf-8"),
                {"Content-Type": "application/json", "x-upsert": "true"})


def rest(metodo, caminho, corpo, cabecalhos=None):
    """Chamada à API REST do Supabase (tabelas) com a service role key."""
    url = os.environ["SUPABASE_URL"].rstrip("/") + "/rest/v1/" + caminho
    chave = os.environ["SUPABASE_SERVICE_ROLE_KEY"]
    req = urllib.request.Request(url, data=json.dumps(corpo).encode("utf-8"), method=metodo, headers={
        "Authorization": f"Bearer {chave}", "apikey": chave, "Content-Type": "application/json",
        "Prefer": "return=minimal", **(cabecalhos or {})})
    with urllib.request.urlopen(req, timeout=60) as resp:
        return resp.read()


def salvar_ultimo_disparo(d, usuario):
    """Mesmo registro que o site grava em salvarUltimoDisparo()."""
    linha = {"id": "ultimo_disparo", "nome": "Último disparo", "assunto": d["inicio"],
             "corpo": json.dumps(d, ensure_ascii=False), "updated_at": agora_iso()}
    if usuario:
        linha["updated_by"] = usuario
    try:
        rest("POST", "email_templates?on_conflict=id", [linha],
             {"Prefer": "resolution=merge-duplicates,return=minimal"})
    except Exception as e:  # o envio continua mesmo se o resumo falhar
        print(f"Aviso: não consegui gravar o Último disparo ({e})")


def enviar_email(gas_url, para, assunto, html):
    """POST no Apps Script, igual ao site. O Google responde com um redirect (302) para o
    resultado; o urllib segue o redirect com GET, que é o esperado."""
    corpo = json.dumps({"to_email": para, "subject": assunto, "html_message": html}).encode("utf-8")
    req = urllib.request.Request(gas_url, data=corpo, method="POST",
                                 headers={"Content-Type": "text/plain;charset=utf-8"})
    with urllib.request.urlopen(req, timeout=120) as resp:
        resultado = json.loads(resp.read().decode("utf-8"))
    if not resultado.get("success"):
        raise RuntimeError(resultado.get("error") or "Erro desconhecido")


def main():
    conteudo = baixar(ARQUIVO)
    if not conteudo:
        print("Nenhum envio agendado.")
        return
    ag = json.loads(conteudo)
    if ag.get("status") != "agendado":
        print(f"Agendamento com status '{ag.get('status')}': nada a fazer.")
        return
    quando = ler_data(ag["enviar_em"])
    if quando > datetime.now(timezone.utc):
        print(f"Envio agendado para {ag['enviar_em']} (UTC): ainda não chegou a hora.")
        return

    clientes = ag.get("clientes") or []
    usuario = ag.get("criado_por")
    print(f"Enviando {len(clientes)} cliente(s) agendados para {ag['enviar_em']} (UTC).")

    # Marca como "enviando" antes do primeiro email: outra execução não reenvia
    ag["status"] = "enviando"
    ag["inicio"] = agora_iso()
    salvar_agendamento(ag)

    disparo = {"inicio": ag["inicio"], "fim": None, "total": len(clientes), "carta": bool(ag.get("carta")),
               "agendado": True, "agendado_para": ag["enviar_em"], "destinatarios": []}
    salvar_ultimo_disparo(disparo, usuario)

    enviados, erros = 0, []
    for c in clientes:
        erros_cliente = []
        for para in c.get("destinos") or []:
            try:
                enviar_email(ag["gas_url"], para, c["assunto"], c["html"])
                enviados += 1
                print(f"  ✓ {c['nome']} <{para}>")
            except Exception as e:
                erros_cliente.append(f"{para}: {e}")
                print(f"  ✕ {c['nome']} <{para}>: {e}")
        erros += erros_cliente
        disparo["destinatarios"].append({"nome": c["nome"], "email": c["email"],
                                         "ok": not erros_cliente, "erro": " | ".join(erros_cliente)})
        salvar_ultimo_disparo(disparo, usuario)
        time.sleep(1)

    disparo["fim"] = agora_iso()
    disparo["enviados"] = enviados
    disparo["erros"] = erros
    salvar_ultimo_disparo(disparo, usuario)

    ag["status"] = "enviado"
    ag["fim"] = disparo["fim"]
    ag["enviados"] = enviados
    ag["erros"] = erros
    salvar_agendamento(ag)

    # Como o site: sem erros, o rascunho de quem agendou fica marcado como enviado
    if not erros and usuario:
        try:
            rest("PATCH", "email_disparos?status=eq.pendente&created_by=eq." + urllib.parse.quote(usuario),
                 {"status": "enviado", "sent_at": disparo["fim"]})
        except Exception as e:
            print(f"Aviso: não consegui marcar o rascunho como enviado ({e})")

    print(f"Fim: {enviados} email(s) enviado(s), {len(erros)} erro(s).")
    if erros:
        raise SystemExit(1)  # deixa a execução vermelha no GitHub


if __name__ == "__main__":
    main()
