import os, sys
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from coupa_proposta import detectar_propostas, rotulo_proposta

AQUI = os.path.dirname(__file__)
sem = open(os.path.join(AQUI, "fixtures", "evento_324113_sem_asterisco.html"), encoding="utf-8").read()

# 1. Evento real 324113: os dois campos existem, nenhum com asterisco
d = detectar_propostas(sem)
assert (d["tecnica"], d["comercial"]) == (False, False), d
assert len(d["trechos"]) == 2
assert rotulo_proposta(d) == "Nenhuma"

# 2. Simulado: asterisco no padrao do Coupa (<span class="required">*</span>) so na tecnica
ast = '<span class="required" aria-hidden="true">*</span>'
so_tec = sem.replace("Resposta a Proposta Técnica", ast + "Resposta a Proposta Técnica")
assert rotulo_proposta(detectar_propostas(so_tec)) == "Tecnica"

# 3. Simulado: nos dois, e asterisco como texto puro no fim do rotulo
ambos = so_tec.replace("Resposta a Proposta Comercial", "Resposta a Proposta Comercial *")
assert rotulo_proposta(detectar_propostas(ambos)) == "Tecnica e Comercial"

# 4. "Proposta Técnica" do comprador (coluna da esquerda) nunca conta
assert "Proposta Técnica\n</h3>" in sem
# 5. Pagina que nao e a de edicao (erro, login) -> Nao verificado
assert rotulo_proposta(detectar_propostas("<html>Coupa: Erro interno</html>")) == "Nao verificado"
# 6. Pagina de edicao sem secao de anexos -> Nenhuma
assert rotulo_proposta(detectar_propostas('<div class="external_responses_edit_page"></div>')) == "Nenhuma"
print("ok: 6 casos")
