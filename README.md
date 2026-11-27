# TDImportarHoras

Script do Google Planilhas (Apps Script) que busca as horas trabalhadas na API do
Time Doctor 2 (`api2.timedoctor.com`) e preenche as colunas **Chegada/Saída** da planilha
de horas. Substitui a extensão do Chrome [TDCopiarHoras](https://github.com/diogoan/TDCopiarHoras),
que só funciona no Time Doctor Classic.

Como a extensão, ele junta as tarefas seguidas (sem intervalo entre elas) e grava só a
primeira e a última hora de cada sequência:

| Time Doctor (horário local)         | Planilha                                  |
| ----------------------------------- | ----------------------------------------- |
| 9:17–13:56, 15:19–18:59, 19:16–19:42 | `9:17` `13:56` `15:19` `18:59` `19:16` `19:42` |

## Pré-requisito: senha no Time Doctor

A API só gera token com **e-mail e senha**. Se você entra no Time Doctor com o Google,
crie uma senha: na tela de login de https://2.timedoctor.com clique em
**Forgot password?** e siga o e-mail. O login com o Google continua funcionando.

## Instalação

1. Na planilha de horas, abra **Extensões > Apps Script**.
2. Crie um arquivo de script (**+ > Script**) chamado `TimeDoctor` e cole todo o arquivo
   [`TimeDoctor.gs`](TimeDoctor.gs).
3. Chame `addTimeDoctorMenu()` no `onOpen` do projeto. Se o projeto ainda não tiver um
   `onOpen`, crie (em qualquer arquivo):

   ```js
   function onOpen(e) {
     addTimeDoctorMenu();
   }
   ```

   O script não define o próprio `onOpen` para não substituir um que já exista.
4. Salve (Ctrl+S) e recarregue a planilha. Aparece o menu **Time Doctor**.
5. Na primeira vez que usar o menu, o Google pede autorização. Como o script é seu e não
   publicado, aparece "O Google não verificou este app": clique em **Avançado > Acessar
   (não seguro)**. O script pede só acesso a **esta planilha**, a **serviços externos**
   (a API do Time Doctor) e a **diálogos**.

## Uso

1. **Time Doctor > Conectar ao Time Doctor…**: informe e-mail, senha e, se usar, o código 2FA.
   A senha é usada uma vez para gerar um token **somente leitura** válido por 6 meses
   (guardado nas propriedades do seu usuário no script, que só você enxerga) e não é salva.
2. Abra a aba do mês (ex.: `Novembro-26`, criada como de costume).
3. Escolha:
   - **Importar horas do mês (dias vazios até ontem)**: preenche os dias até ontem que ainda
     não têm nenhuma hora. Dias já preenchidos não são alterados.
   - **Importar horas das linhas selecionadas**: selecione uma ou mais linhas (qualquer
     célula delas, pode ser o dia de hoje) para buscar de novo. Se algum dia já tiver horas,
     o script pergunta antes de substituir.

Ao final aparece um resumo com os dias preenchidos, os dias úteis sem horas no Time Doctor e
os dias não importados por terem períodos demais.

## Regras

- Os dias e as colunas são encontrados pelo cabeçalho (**Data**, **Chegada**, **Saída**),
  então funciona com qualquer quantidade de pares. As outras colunas (Horas Trabalhadas,
  Observações etc.) não são tocadas.
- Intervalos com até 1 minuto entre si contam como contínuos. Períodos de menos de 1 minuto
  (timer ligado por engano) são ignorados.
- Os segundos são descartados (`9:17:59` vira `9:17`), como o Time Doctor exibe.
- Contam como trabalho: computador, manual, mobile, offline e **reuniões** do calendário.
  Não contam: pausas (break) e licenças (leave).
- Se o dia tiver **mais períodos do que pares de colunas**, ele **não é importado** (a linha fica
  como está) e, antes de gravar os outros dias, aparece um aviso com os períodos e os intervalos
  entre eles. Assim você decide no Time Doctor se junta períodos (adicionando tempo no intervalo)
  e depois importa esse dia de novo com **Importar horas das linhas selecionadas**.
- Horários no fuso do seu usuário no Time Doctor (ou da planilha). Para fixar outro, altere
  `CONFIG.timeZone` no início do script, onde também ficam as demais configurações.

## Desconectar

**Time Doctor > Desconectar** invalida o token no Time Doctor e apaga os dados salvos
(exceto o e-mail, que fica para preencher o diálogo).
