from automacoes.ambiente_trabalho.service import (
    WorkEnvironmentConfig,
    load_config,
    normalize_custom_links,
    save_config,
    selected_web_urls,
    startup_command,
)


def test_preferencias_sao_salvas_e_carregadas(tmp_path):
    path = tmp_path / 'preferencias.json'
    original = WorkEnvironmentConfig(
        whatsapp_mode='desktop',
        outlook_enabled=False,
        teams_mode='web',
        notepad_enabled=False,
    )
    save_config(original, path)
    assert load_config(path) == original


def test_urls_respeitam_modo_e_selecao():
    config = WorkEnvironmentConfig(
        whatsapp_mode='desktop',
        outlook_enabled=False,
        teams_mode='web',
        maxtrack_enabled=True,
        zendesk_enabled=False,
        chatgpt_enabled=True,
        downloads_enabled=False,
        notepad_enabled=False,
    )
    urls = selected_web_urls(config)
    assert 'https://web.whatsapp.com/' not in urls
    assert 'https://teams.cloud.microsoft/' in urls
    assert 'https://go.maxtrack.com.br/#List?name=suporte/visitaTecnica' in urls
    assert 'https://chatgpt.com/' in urls


def test_urls_abrem_na_ordem_operacional_e_depois_links_personalizados():
    config = WorkEnvironmentConfig(custom_links=[{
        'label': 'Painel extra', 'url': 'https://example.com/painel', 'enabled': True,
    }])
    assert selected_web_urls(config) == [
        'https://outlook.cloud.microsoft/mail/',
        'https://teams.cloud.microsoft/',
        'https://web.whatsapp.com/',
        'https://go.maxtrack.com.br/#List?name=suporte/visitaTecnica',
        'https://maxtrackhelp.zendesk.com/agent/home/tickets',
        'https://chatgpt.com/',
        'https://example.com/painel',
    ]


def test_links_personalizados_sao_validados():
    links = normalize_custom_links([
        {'label': 'Sistema', 'url': 'https://example.com', 'enabled': True},
        {'label': 'Vazio', 'url': '', 'enabled': True},
    ])
    assert links == [{'label': 'Sistema', 'url': 'https://example.com', 'enabled': True}]

    try:
        normalize_custom_links([{'label': 'Inválido', 'url': 'example.com'}])
    except ValueError as exc:
        assert 'http://' in str(exc)
    else:
        raise AssertionError('Links sem protocolo devem ser rejeitados.')


def test_configuracao_invalida_volta_para_web(tmp_path):
    path = tmp_path / 'preferencias.json'
    path.write_text('{"whatsapp_mode": "qualquer"}', encoding='utf-8')
    assert load_config(path).whatsapp_mode == 'web'


def test_preferencia_de_restauracao_do_chrome_e_persistida(tmp_path):
    path = tmp_path / 'preferencias.json'
    config = WorkEnvironmentConfig(chrome_restores_tabs=True)
    save_config(config, path)
    assert load_config(path).chrome_restores_tabs is True


def test_preferencia_de_inicio_automatico_e_persistida(tmp_path):
    path = tmp_path / 'preferencias.json'
    config = WorkEnvironmentConfig(start_with_windows=True)
    save_config(config, path)
    assert load_config(path).start_with_windows is True
    assert '--auto-ambiente' in startup_command()


def test_abertura_do_ambiente_no_inicio_e_uma_escolha_separada(tmp_path):
    path = tmp_path / 'preferencias.json'
    config = WorkEnvironmentConfig(
        start_with_windows=True,
        open_environment_on_startup=False,
    )
    save_config(config, path)
    loaded = load_config(path)
    assert loaded.start_with_windows is True
    assert loaded.open_environment_on_startup is False


def test_configuracao_antiga_preserva_abertura_automatica(tmp_path):
    path = tmp_path / 'preferencias.json'
    path.write_text('{"start_with_windows": true}', encoding='utf-8')
    loaded = load_config(path)
    assert loaded.start_with_windows is True
    assert loaded.open_environment_on_startup is True
