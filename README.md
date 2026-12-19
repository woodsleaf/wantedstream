# wantedstream

Рабочая версия с разделением клиентского и админского фронтеда `index.html`

[Пример работы](https://woodsleaf.github.io/wantedstream/index.html)

ввод новых позиций и голосование `index_v1.html`
 
С защитой от спама `index_v2.html`
 
С контекстным поиском `index_v3.html`


## О таблицах

### Основной лист (первый лист или с именем из SHEET_NAME):

A (Название) B (Голоса) C (Интерес)

Название игры 5 7


### Лист "VoteLog" (скрытый):

A (voterToken) B (rowIndex) C (timestamp)

user_abc123_1234567890 2 2024-01-20T12:34:56.789Z


### Лист "Suggestions" (скрытый):

A (name) B (voterToken) C (timestamp)

Новая игра user_xyz789_9876543210 2024-01-20T13:45:23.456Z
