from src.analise_critica.atualizar import atualizar_analise_critica
from src.shared import config_global as g
from tests.conftest import linhas_bi
from tests.fake_excel import FakeExcel


def _arquivo(tmp_path):
    caminho = tmp_path / "ANALISE.xlsx"
    linhas_bi(list(range(1, 11))).to_excel(caminho, index=False)
    return caminho


def test_refresh_salva_e_cria_backup(tmp_path):
    caminho = _arquivo(tmp_path)
    excel = FakeExcel()
    r = atualizar_analise_critica(excel_factory=lambda: excel, caminho=caminho, nome_tabela=None)
    assert r.status == "ATUALIZADO"
    assert excel.ultimo.refresh_chamado and excel.encerrado
    assert len(list((g.PASTA_BACKUPS / "analise_critica").glob("*.xlsx"))) == 1


def test_falha_no_save_restaura(tmp_path):
    caminho = _arquivo(tmp_path)
    antes = caminho.read_bytes()
    r = atualizar_analise_critica(excel_factory=lambda: FakeExcel(falhar_save=True),
                                  caminho=caminho, nome_tabela=None)
    assert r.status == "FALHA" and caminho.read_bytes() == antes


def test_tenta_de_novo_quando_em_uso(tmp_path):
    """Reproduz o log de 10/11: 2 falhas por arquivo em uso e sucesso na 3a tentativa."""
    caminho = _arquivo(tmp_path)
    excel = FakeExcel(falhas_abertura=2)
    r = atualizar_analise_critica(excel_factory=lambda: excel, caminho=caminho, nome_tabela=None)
    assert r.status == "ATUALIZADO" and excel.aberturas == 3


def test_arquivo_inexistente(tmp_path):
    r = atualizar_analise_critica(caminho=tmp_path / "nao_existe.xlsx")
    assert r.status == "FALHA"
