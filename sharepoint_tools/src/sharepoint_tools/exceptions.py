class CorrespondenciaAmbigua(Exception):
    """Levantada quando o nome dado bate com mais de um item.
 
    `opcoes` é uma lista de tuplas (tipo, caminho_relativo_ao_root) para o
    chamador decidir qual baixar (ex: reapresentando para o usuário, ou
    escolhendo automaticamente por algum critério).
    """
 
    def __init__(self, opcoes: list):
        self.opcoes = opcoes
        super().__init__(f"{len(opcoes)} correspondências encontradas: {opcoes}")