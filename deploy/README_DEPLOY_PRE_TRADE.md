# Deploy interno - Pre-Trade / Enquadramento

Este pacote publica somente o app de Enquadramento/Compliance do Pre-Trade em uma maquina interna, para acesso via navegador pela rede.

App configurado inicialmente:

```bat
X:\Projeto_Pre_Trade\app\app_pre_trade_enquadramento_v5.py
```

## Arquivos

- `iniciar_pre_trade.bat`: inicia o app para acesso pela rede.
- `teste_local_pre_trade.bat`: inicia o app para teste local.
- `diagnosticar_ambiente_pre_trade.py`: verifica Python, Streamlit, banco, tabelas e porta.
- `requirements_pre_trade.txt`: lista minima de bibliotecas.

## Diagnosticar o ambiente

Antes de publicar, rode:

```bat
python X:\Projeto_Pre_Trade\deploy\diagnosticar_ambiente_pre_trade.py
```

O diagnostico verifica:

- Python disponivel.
- Streamlit instalado.
- Existencia do banco `X:\Projeto_Pre_Trade\banco\pre_trade.sqlite`.
- Existencia do app configurado.
- Abertura do SQLite em modo somente leitura.
- Existencia das tabelas `everysk_regras_consolidado` e `everysk_ativos_consolidado`.
- Se a porta `8501` aparenta estar livre.

## Iniciar para acesso pela rede

Na maquina/servidor interno que vai hospedar o app, rode:

```bat
X:\Projeto_Pre_Trade\deploy\iniciar_pre_trade.bat
```

Esse arquivo executa:

```bat
python -m streamlit run X:\Projeto_Pre_Trade\app\app_pre_trade_enquadramento_v5.py --server.address 0.0.0.0 --server.port 8501
```

Depois de iniciar, o acesso local deve funcionar em:

```text
http://localhost:8501
```

Para outras pessoas da rede, use:

```text
http://IP_DA_MAQUINA:8501
```

ou, se o nome da maquina resolver na rede:

```text
http://NOME_DA_MAQUINA:8501
```

## Teste local

Para testar apenas na propria maquina:

```bat
X:\Projeto_Pre_Trade\deploy\teste_local_pre_trade.bat
```

Depois acesse:

```text
http://localhost:8501
```

## Descobrir o IP da maquina

No Prompt de Comando ou PowerShell, rode:

```bat
ipconfig
```

Procure o adaptador de rede ativo e o campo `Endereco IPv4`. Exemplo:

```text
Endereco IPv4 . . . . . . . . . . . . . : 192.168.0.25
```

Nesse caso, o link para enviar ao pessoal seria:

```text
http://192.168.0.25:8501
```

## Parar o app

Na janela em que o Streamlit estiver rodando, pressione:

```text
Ctrl+C
```

Se ele pedir confirmacao, confirme com `S` ou `Y`, conforme aparecer no terminal.

## Testar se a porta esta funcionando

Na propria maquina:

```bat
netstat -ano | findstr :8501
```

Se o Streamlit estiver rodando, deve aparecer uma linha em estado `LISTENING`.

De outra maquina da rede, no PowerShell:

```powershell
Test-NetConnection IP_DA_MAQUINA -Port 8501
```

Se `TcpTestSucceeded` aparecer como `True`, a porta esta acessivel.

## Windows Firewall

Se o app abrir localmente, mas nao abrir para outras pessoas na rede, o bloqueio mais comum e o Windows Firewall.

Ao iniciar o Streamlit pela primeira vez, o Windows pode perguntar se permite o acesso do Python na rede. Permita o acesso na rede interna/privada, conforme a politica da empresa.

Se precisar liberar manualmente, acione o time responsavel por infraestrutura ou seguranca para liberar entrada TCP na porta `8501` para a maquina que hospeda o app.

## Trocar de v5 para v6 quando a v6 estiver validada

Quando `app_pre_trade_enquadramento_v6.py` estiver validado, edite estes arquivos:

- `iniciar_pre_trade.bat`
- `teste_local_pre_trade.bat`
- `diagnosticar_ambiente_pre_trade.py`

Troque:

```text
app_pre_trade_enquadramento_v5.py
```

por:

```text
app_pre_trade_enquadramento_v6.py
```

Depois rode novamente o diagnostico.

## Instalar dependencias

Se o servidor ainda nao tiver as bibliotecas, use:

```bat
python -m pip install -r X:\Projeto_Pre_Trade\deploy\requirements_pre_trade.txt
```

Dependencias minimas:

- streamlit
- pandas
- openpyxl

## Execucao automatica no Windows

Depois que o funcionamento manual estiver validado, ha duas opcoes comuns:

- Agendador de Tarefas do Windows: criar uma tarefa ao iniciar o computador ou ao fazer logon, apontando para `X:\Projeto_Pre_Trade\deploy\iniciar_pre_trade.bat`.
- Servico Windows: usar uma ferramenta de servico, como NSSM, para executar o comando do Streamlit como servico.

Para uso interno simples, o Agendador de Tarefas costuma ser o primeiro caminho.

Antes de automatizar, valide:

- O app inicia manualmente sem erro.
- O caminho `X:\Projeto_Pre_Trade` esta disponivel para o usuario que executara a tarefa.
- A porta `8501` esta liberada.
- O link de rede abre a partir de outra maquina.
