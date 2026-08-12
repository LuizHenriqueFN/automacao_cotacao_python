"""Automação de cotação de peças com Selenium e planilha Excel.

As credenciais nunca ficam gravadas neste arquivo. Defina as variáveis de
ambiente COTACAO_EMAIL e COTACAO_SENHA ou informe os dados de forma interativa
ao iniciar o programa.
"""

from __future__ import annotations

import logging
import os
import re
import sys
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime
from getpass import getpass
from pathlib import Path
from time import sleep
from typing import Final

from keyboard import is_pressed
from openpyxl import load_workbook
from pyautogui import hotkey
from selenium import webdriver
from selenium.common.exceptions import (
    NoSuchElementException,
    StaleElementReferenceException,
    TimeoutException,
)
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait


LOGGER = logging.getLogger(__name__)

PASTA_PROJETO: Final = Path(__file__).resolve().parent
URL_PADRAO: Final = "https://ws.pecas.com.br/Home/Dashboard1"
PLANILHA_PADRAO: Final = "Cotacao 2024000674.xlsx"

MARCAS_PADRAO: Final = frozenset(
    {
        "AXIOS",
        "BOSCH",
        "CLICK",
        "COBRE",
        "COFAP",
        "DAYCO",
        "DYNA",
        "FRASL",
        "FREMA",
        "GATES",
        "IMA",
        "LUK",
        "MAHLE",
        "MANN",
        "MTE",
        "NAKAT",
        "PHILI",
        "SABO",
        "SACHS",
        "SIEME",
        "SKF",
        "SYL",
        "TECFIL",
        "TRW",
        "VALEO",
        "VIEMA",
        "VIEMAR",
        "WAHLE",
        "WIX",
    }
)


class ErroConfiguracao(RuntimeError):
    """Indica uma configuração ausente ou inválida."""


@dataclass(frozen=True, slots=True)
class Configuracao:
    """Configurações necessárias para executar a automação."""

    email: str
    senha: str
    planilha: Path
    url: str = URL_PADRAO
    linha_inicial: int = 500
    coluna_preco: int = 9
    coluna_qt_pedido: int = 5
    coluna_qt_estoque: int = 6
    timeout: int = 10
    tecla_parada: str = "]"
    cidades: tuple[str, ...] = ("Vitoria",)
    marcas: frozenset[str] = field(default_factory=lambda: MARCAS_PADRAO)
    pasta_erros: Path = PASTA_PROJETO / "erros_automacao"


def ler_inteiro_ambiente(nome: str, padrao: int, minimo: int = 1) -> int:
    """Lê um inteiro do ambiente e produz uma mensagem clara se for inválido."""
    valor = os.getenv(nome)
    if valor is None:
        return padrao

    try:
        numero = int(valor)
    except ValueError as exc:
        raise ErroConfiguracao(f"{nome} deve conter um número inteiro.") from exc

    if numero < minimo:
        raise ErroConfiguracao(f"{nome} deve ser maior ou igual a {minimo}.")
    return numero


def carregar_configuracao() -> Configuracao:
    """Obtém credenciais com segurança e carrega as demais configurações."""
    email = os.getenv("COTACAO_EMAIL", "").strip()
    senha = os.getenv("COTACAO_SENHA", "")

    if not email:
        if not sys.stdin.isatty():
            raise ErroConfiguracao("Defina a variável de ambiente COTACAO_EMAIL.")
        email = input("E-mail de acesso: ").strip()

    if not senha:
        if not sys.stdin.isatty():
            raise ErroConfiguracao("Defina a variável de ambiente COTACAO_SENHA.")
        senha = getpass("Senha de acesso: ")

    if not email or not senha:
        raise ErroConfiguracao("E-mail e senha são obrigatórios.")

    caminho_informado = Path(
        os.getenv("COTACAO_PLANILHA", PLANILHA_PADRAO)
    ).expanduser()
    planilha = (
        caminho_informado
        if caminho_informado.is_absolute()
        else PASTA_PROJETO / caminho_informado
    )

    cidades = tuple(
        cidade.strip()
        for cidade in os.getenv("COTACAO_CIDADES", "Vitoria").split(",")
        if cidade.strip()
    )
    if not cidades:
        raise ErroConfiguracao("COTACAO_CIDADES deve informar ao menos uma cidade.")

    return Configuracao(
        email=email,
        senha=senha,
        planilha=planilha,
        url=os.getenv("COTACAO_URL", URL_PADRAO).strip() or URL_PADRAO,
        linha_inicial=ler_inteiro_ambiente("COTACAO_LINHA_INICIAL", 500),
        timeout=ler_inteiro_ambiente("COTACAO_TIMEOUT", 10),
        tecla_parada=os.getenv("COTACAO_TECLA_PARADA", "]"),
        cidades=cidades,
    )


class AutomacaoCotacao:
    """Controla o navegador e a atualização da planilha de cotação."""

    def __init__(self, configuracao: Configuracao) -> None:
        self.config = configuracao
        self.driver: webdriver.Chrome | None = None
        self.codigo_peca = ""

    @property
    def navegador(self) -> webdriver.Chrome:
        if self.driver is None:
            raise RuntimeError("O navegador ainda não foi iniciado.")
        return self.driver

    def salvar_screenshot_erro(self, nome_erro: str = "erro") -> None:
        """Salva uma captura para diagnóstico sem interromper o encerramento."""
        if self.driver is None:
            return

        try:
            self.config.pasta_erros.mkdir(parents=True, exist_ok=True)
            nome_seguro = re.sub(r"[^A-Za-z0-9_-]+", "_", nome_erro)[:80]
            timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
            caminho = self.config.pasta_erros / f"{nome_seguro}_{timestamp}.png"
            self.driver.save_screenshot(str(caminho))
            LOGGER.warning("Screenshot do erro salva em: %s", caminho)
        except Exception as exc:  # A captura nunca deve ocultar o erro original.
            LOGGER.warning("Não foi possível salvar a screenshot: %s", exc)

    def abrir_planilha(self):
        if not self.config.planilha.is_file():
            raise FileNotFoundError(
                f"Planilha não encontrada: {self.config.planilha}"
            )
        return load_workbook(self.config.planilha)

    def login(self) -> None:
        """Inicia o Chrome e autentica sem registrar as credenciais no log."""
        opcoes = Options()
        opcoes.add_experimental_option("excludeSwitches", ["enable-logging"])

        self.driver = webdriver.Chrome(options=opcoes)
        self.driver.set_page_load_timeout(max(self.config.timeout * 3, 30))
        self.driver.get(self.config.url)
        self.driver.maximize_window()

        wait = WebDriverWait(self.driver, self.config.timeout)
        campo_email = wait.until(
            EC.visibility_of_element_located((By.ID, "ws-email"))
        )
        campo_senha = wait.until(
            EC.visibility_of_element_located((By.ID, "ws-senha"))
        )
        botao_entrar = wait.until(
            EC.element_to_be_clickable((By.ID, "submit-form"))
        )

        campo_email.clear()
        campo_email.send_keys(self.config.email)
        campo_senha.clear()
        campo_senha.send_keys(self.config.senha)
        botao_entrar.click()

    def preparar_pagina_vendas(self) -> None:
        """Abre Vendas e aguarda a etapa manual já existente no fluxo."""
        wait = WebDriverWait(self.navegador, self.config.timeout)
        botao_vendas = wait.until(
            EC.element_to_be_clickable((By.CSS_SELECTOR, 'a[href="/Vendas"]'))
        )
        botao_vendas.click()

        input(
            "\nFinalize a navegação manual, volte ao terminal e pressione ENTER...\n"
        )
        hotkey("alt", "tab")
        sleep(1)

        botao_novo_item = wait.until(
            EC.element_to_be_clickable((By.ID, "btn-new-item"))
        )
        botao_novo_item.click()

    @staticmethod
    def normalizar_codigo(valor: object) -> str:
        if valor is None:
            return ""
        return re.sub(r"[-.\s]+", "", str(valor)).upper()

    @staticmethod
    def normalizar_texto(valor: object) -> str:
        texto = unicodedata.normalize("NFKD", str(valor or ""))
        sem_acentos = "".join(
            caractere for caractere in texto if not unicodedata.combining(caractere)
        )
        return sem_acentos.strip().casefold()

    def pesquisar_codigo(self) -> None:
        wait = WebDriverWait(self.navegador, self.config.timeout)
        campo_busca = wait.until(
            EC.visibility_of_element_located((By.ID, "field-search-produtos"))
        )
        campo_busca.clear()
        campo_busca.send_keys(self.codigo_peca, Keys.RETURN)
        sleep(1)

    def produto_ja_incluido(self) -> bool:
        try:
            alerta = WebDriverWait(self.navegador, 3).until(
                EC.presence_of_element_located(
                    (By.CSS_SELECTOR, "div.alert-danger")
                )
            )
        except TimeoutException:
            return False

        mensagem = alerta.find_element(By.TAG_NAME, "p").text
        return "produto já incluído no pedido" in mensagem.casefold()

    def ler_quantidade_sugerida(self) -> int | None:
        """Retorna uma nova sugestão; nunca reaproveita a do produto anterior."""
        try:
            alerta = WebDriverWait(self.navegador, 3).until(
                EC.presence_of_element_located(
                    (By.CSS_SELECTOR, "div.alert-danger")
                )
            )
        except TimeoutException:
            return None

        mensagem = alerta.find_element(By.TAG_NAME, "p").text
        match = re.search(r"Sugestão:\s*(\d+)\s*peças", mensagem, re.IGNORECASE)
        if match is None:
            return None

        quantidade = int(match.group(1))
        LOGGER.info("Quantidade sugerida pelo sistema: %s", quantidade)
        return quantidade

    def abrir_tela_pedido(self) -> bool:
        wait = WebDriverWait(self.navegador, self.config.timeout)

        try:
            wait.until(EC.presence_of_element_located((By.ID, "table-produtos")))
            tabela = self.navegador.find_element(By.ID, "table-produtos")

            for linha in tabela.find_elements(By.TAG_NAME, "tr")[1:]:
                celulas = linha.find_elements(By.TAG_NAME, "td")
                if len(celulas) <= 1:
                    continue

                codigo_encontrado = self.normalizar_codigo(celulas[1].text)
                if self.codigo_peca not in codigo_encontrado:
                    continue

                icone = linha.find_element(By.TAG_NAME, "i")
                classes_icone = icone.get_attribute("class") or ""
                if "c-gray-light" in classes_icone:
                    return False

                ActionChains(self.navegador).double_click(celulas[1]).perform()
                return True
        except (
            TimeoutException,
            NoSuchElementException,
            StaleElementReferenceException,
        ) as exc:
            LOGGER.warning(
                "Não foi possível abrir o pedido para o código %s: %s",
                self.codigo_peca,
                type(exc).__name__,
            )
        return False

    def calcular_preco(self, quantidade: int, linha_elemento) -> str:
        wait = WebDriverWait(self.navegador, self.config.timeout)
        campo_pedido = wait.until(
            EC.visibility_of(
                linha_elemento.find_element(
                    By.CSS_SELECTOR, "td:nth-child(3) input"
                )
            )
        )

        self.navegador.execute_script(
            "arguments[0].scrollIntoView({block: 'center'});", campo_pedido
        )
        campo_pedido.click()
        campo_pedido.send_keys(Keys.CONTROL, "a")
        campo_pedido.send_keys(str(quantidade))

        campo_desconto = linha_elemento.find_element(
            By.CSS_SELECTOR, "td:nth-child(5) input"
        )
        campo_desconto.click()
        campo_desconto.send_keys(Keys.CONTROL, "a")
        campo_desconto.send_keys("0", Keys.TAB)

        campo_preco = linha_elemento.find_element(
            By.CSS_SELECTOR, "td:nth-child(6) input"
        )
        valor_exibido = wait.until(
            lambda _: (campo_preco.get_attribute("value") or "").strip()
        )
        preco = re.sub(r"^\s*R\$\s*", "", valor_exibido).strip()
        if not preco:
            raise RuntimeError("O preço calculado ficou vazio.")

        botao_concluir = wait.until(
            EC.element_to_be_clickable((By.CLASS_NAME, "btn-success"))
        )
        botao_concluir.click()
        return preco

    def verificar_cidades(self) -> str | None:
        cidades_aceitas = {
            self.normalizar_texto(cidade) for cidade in self.config.cidades
        }
        wait = WebDriverWait(self.navegador, self.config.timeout)
        seletores_expansao = {
            1: 'tr.bg-opacity-20[onclick="ToggleLista(2);"] > td > i.arrow-lista2',
            2: 'tr.bg-opacity-20[onclick="ToggleLista(3);"] > td > i.arrow-lista3',
        }

        for numero_lista in range(1, 4):
            sleep(0.8)
            tabela = self.navegador.find_element(By.ID, "table-estoques")
            linhas = tabela.find_elements(
                By.CSS_SELECTOR, f"tr.lista{numero_lista}"
            )

            for linha in linhas:
                celulas = linha.find_elements(By.TAG_NAME, "td")
                if not celulas:
                    continue
                if self.normalizar_texto(celulas[0].text) not in cidades_aceitas:
                    continue

                preco = self.calcular_preco(1, linha)
                quantidade_sugerida = self.ler_quantidade_sugerida()
                if quantidade_sugerida not in (None, 1):
                    preco = self.calcular_preco(quantidade_sugerida, linha)
                return preco

            seletor = seletores_expansao.get(numero_lista)
            if seletor is None:
                continue

            try:
                botao_expandir = wait.until(
                    EC.element_to_be_clickable((By.CSS_SELECTOR, seletor))
                )
                self.navegador.execute_script(
                    "arguments[0].click();", botao_expandir
                )
            except TimeoutException:
                LOGGER.warning(
                    "Não há lista %s para expandir.", numero_lista + 1
                )
                break

        LOGGER.warning(
            "Nenhuma das cidades %s foi encontrada para o código %s.",
            ", ".join(self.config.cidades),
            self.codigo_peca,
        )
        self.cancelar_item()
        return None

    def cancelar_item(self) -> None:
        try:
            WebDriverWait(self.navegador, 5).until(
                EC.invisibility_of_element_located(
                    (By.CSS_SELECTOR, "div.blockUI.blockOverlay")
                )
            )
        except TimeoutException:
            LOGGER.warning("A tela de carregamento demorou para desaparecer.")

        try:
            botao_cancelar = WebDriverWait(self.navegador, 3).until(
                EC.element_to_be_clickable((By.CLASS_NAME, "btn-danger"))
            )
            botao_cancelar.click()
        except TimeoutException:
            ActionChains(self.navegador).send_keys(Keys.ESCAPE).perform()
        sleep(1)

    def executar(self) -> None:
        workbook = self.abrir_planilha()
        atualizados = 0

        try:
            self.login()
            self.preparar_pagina_vendas()
            sheet = workbook.active

            for row in sheet.iter_rows(min_row=self.config.linha_inicial):
                if is_pressed(self.config.tecla_parada):
                    LOGGER.info("Parada solicitada pelo usuário.")
                    break

                marca = str(row[3].value or "").strip().upper()
                if marca not in self.config.marcas:
                    continue

                self.codigo_peca = self.normalizar_codigo(row[0].value)
                if not self.codigo_peca:
                    LOGGER.warning("Linha %s sem código de peça.", row[0].row)
                    continue

                try:
                    self.pesquisar_codigo()
                    if not self.abrir_tela_pedido():
                        continue
                    if self.produto_ja_incluido():
                        LOGGER.info(
                            "Código %s já incluído no pedido.", self.codigo_peca
                        )
                        continue

                    preco = self.verificar_cidades()
                    if preco is None:
                        continue

                    numero_linha = row[0].row
                    sheet.cell(
                        row=numero_linha,
                        column=self.config.coluna_preco,
                        value=preco,
                    )
                    quantidade_pedido = sheet.cell(
                        row=numero_linha,
                        column=self.config.coluna_qt_pedido,
                    ).value
                    sheet.cell(
                        row=numero_linha,
                        column=self.config.coluna_qt_estoque,
                        value=quantidade_pedido,
                    )
                    workbook.save(self.config.planilha)
                    atualizados += 1
                    LOGGER.info(
                        "Código %s atualizado com preço %s.",
                        self.codigo_peca,
                        preco,
                    )
                except TimeoutException:
                    LOGGER.exception(
                        "Tempo esgotado ao processar o código %s.",
                        self.codigo_peca,
                    )
                    self.salvar_screenshot_erro(
                        f"Timeout_{self.codigo_peca}"
                    )
                    continue
        finally:
            workbook.save(self.config.planilha)
            workbook.close()

        LOGGER.info("Processo concluído. Itens atualizados: %s", atualizados)

    def fechar(self) -> None:
        if self.driver is not None:
            LOGGER.info("Fechando o navegador...")
            self.driver.quit()
            self.driver = None


def configurar_logs() -> None:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)s | %(message)s",
        datefmt="%H:%M:%S",
    )


def main() -> int:
    configurar_logs()
    automacao: AutomacaoCotacao | None = None

    try:
        configuracao = carregar_configuracao()
        automacao = AutomacaoCotacao(configuracao)
        automacao.executar()
        return 0
    except (ErroConfiguracao, FileNotFoundError) as exc:
        LOGGER.error("%s", exc)
        return 2
    except KeyboardInterrupt:
        LOGGER.info("Execução interrompida pelo usuário.")
        return 130
    except Exception as exc:
        LOGGER.exception("Erro crítico durante a execução: %s", exc)
        if automacao is not None:
            automacao.salvar_screenshot_erro(type(exc).__name__)
        return 1
    finally:
        if automacao is not None:
            automacao.fechar()


if __name__ == "__main__":
    raise SystemExit(main())
