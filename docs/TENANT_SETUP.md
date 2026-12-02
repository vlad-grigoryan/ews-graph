# Тестовый тенант Microsoft 365: настройка, проверка, удаление

Инструкция для владельца проекта после покупки пробного Microsoft 365 Business Basic (PLAN.md, «Тестовый тенант»).
Знать Microsoft 365 не нужно: всё делают два скрипта, от вас нужны вход администратора и пара команд.

**Важно: скрипты ещё ни разу не запускались.** Когда их писали, не было ни тенанта, ни PowerShell, ни сети.
Проверено только то, что можно без них (раздел 10). Пометка **«не проверено»** значит: написано по документации
Microsoft и по памяти, на живом тенанте не запускалось. Полный список таких мест в разделе 11.
Если что-то упало, ничего страшного: скрипты можно запускать повторно (раздел 3.4). Пришлите вывод, поправим.

Что получится в конце:

- три приложения в Entra ID: `ewsgraph-test` (все нужные права), `ewsgraph-test-nosend` (без права на отправку, для теста ошибки прав) и `ewsgraph-test-delegated` (вход от имени пользователя, только делегированные права);
- EWS оставлен включённым для `ewsgraph-test`, чтобы сравнить `exchangelib` и `ewsgraph` на одном ящике (до 1 апреля 2027);
- файл `.env.live` в корне проекта со всеми настройками и секретами для живых тестов.

## 0. Вся последовательность коротко

```sh
# один раз: PowerShell 7 и модули (раздел 2)
brew install powershell
pwsh -Command 'Install-Module Microsoft.Graph.Authentication, ExchangeOnlineManagement -Scope CurrentUser'

cd ~/project/ews-graph
pwsh ./tools/tenant/setup.ps1                              # раздел 3: два входа в браузере
.venv/bin/python tools/tenant/check_env.py --doctor        # раздел 5: проверка .env.live и прав
.venv/bin/python tools/tenant/check_env.py --doctor --nosend
.venv/bin/python tools/tenant/delegated_login.py           # раздел 6.1: вход от имени пользователя, один раз
.venv/bin/pytest -m live tests/live                        # раздел 6: живые тесты
.venv/bin/python tools/compare_ews/compare.py              # раздел 6: сверка с exchangelib

# в конце (раздел 8)
pwsh ./tools/tenant/teardown.ps1
# и отменить пробную подписку в admin.microsoft.com
```

## 1. Учётная запись администратора

1. При покупке пробного периода Microsoft создаёт тенант и первую учётную запись вида
   `admin@<ваше-имя>.onmicrosoft.com` (часть до `@` вы выбираете сами). **Этой учётной записью входим везде.**
   У неё роль «Глобальный администратор» (Global Administrator): только она может создавать приложения и давать им права.
2. Проверьте, что у неё есть лицензия и почтовый ящик (он станет тестовым ящиком):
   - [admin.microsoft.com](https://admin.microsoft.com) → «Пользователи» → «Активные пользователи» → ваш пользователь →
     «Лицензии и приложения»: должна стоять галочка у Microsoft 365 Business Basic. **Не проверено**, что лицензия
     назначается первому пользователю сама; если галочки нет, поставьте её и сохраните.
   - Откройте [outlook.office.com](https://outlook.office.com) и отправьте письмо самому себе. Если ящик не открывается,
     подождите: после назначения лицензии ящик создаётся до часа (**не проверено**, обычно быстрее).
3. При первом входе Microsoft попросит настроить вторую проверку (приложение Microsoft Authenticator на телефоне):
   в новых тенантах включены «параметры безопасности по умолчанию» (security defaults). Настройте, без неё вход не пройдёт.
4. **Сразу выключите автопродление**, чтобы пробный период не превратился в платную подписку: раздел 8, шаг 3.

## 2. PowerShell 7 и модули на macOS

Нужен Homebrew ([brew.sh](https://brew.sh)). В обычном Терминале:

```sh
brew install powershell            # формула, не cask (проверено 10.11.2026: cask "powershell" больше нет)
pwsh --version                     # нужно 7.2 или новее
```

Модули ставятся один раз, в вашу учётную запись macOS (без sudo):

```sh
pwsh -Command 'Install-Module Microsoft.Graph.Authentication, ExchangeOnlineManagement -Scope CurrentUser'
```

- Вопрос «Untrusted repository… PSGallery… Are you sure you want to install?» — это обычный каталог модулей
  Microsoft. Ответьте `A` (Yes to All) и Enter.
- Скрипту из всего набора Microsoft.Graph нужен только `Microsoft.Graph.Authentication`: все запросы к Graph идут
  через `Invoke-MgGraphRequest`. Полный `Install-Module Microsoft.Graph` тоже подойдёт, но он ставится долго (десятки модулей).
- Скрипт сам проверяет версии: Microsoft.Graph.Authentication от 2.0, ExchangeOnlineManagement от 3.2
  (**не проверено**, что этих версий достаточно; если скрипт попросит, выполните `Update-Module <имя>`).

Python-окружение проекта уже есть (`.venv`), `exchangelib` 5.6 в нём установлен.

## 3. Настройка: `setup.ps1`

### 3.1 Запуск

```sh
cd ~/project/ews-graph
pwsh ./tools/tenant/setup.ps1
```

Без параметров скрипт берёт тестовым ящиком ящик того администратора, которым вы вошли, и делает всё, кроме
необязательного теста 403 (раздел 7). Занимает несколько минут.

### 3.2 Что происходит и что значит каждое окно

1. **Проверка модулей.** Если чего-то нет, скрипт напишет точную команду установки и остановится, ничего не меняя.
2. **Первое окно браузера: вход в Microsoft Graph.** Откроется страница входа Microsoft. Выберите
   `admin@….onmicrosoft.com`, введите пароль, подтвердите в Authenticator. Затем страница
   «Запрошенные разрешения» (Permissions requested) от приложения **Microsoft Graph Command Line Tools** — это
   официальный инструмент PowerShell от Microsoft. Он просит (**не проверено**: точные тексты):
   - читать и изменять все приложения (`Application.ReadWrite.All`) — чтобы создать два наших приложения и секреты;
   - управлять назначением прав приложениям (`AppRoleAssignment.ReadWrite.All`) — это и есть «согласие администратора» для наших приложений;
   - выдавать делегированные права приложениям (`DelegatedPermissionGrant.ReadWrite.All`) — согласие
     администратора для `ewsgraph-test-delegated`;
   - читать сведения об организации (`Organization.Read.All`) — чтобы узнать домен тенанта;
   - вход и профиль (`User.Read`, `openid` и подобное) — для самого входа.

   Галочку «Согласие от имени организации» (Consent on behalf of your organization) ставить **не нужно**:
   хватает вашего согласия. Нажмите «Принять» (Accept). Браузер напишет, что вход завершён; вернитесь в Терминал.
3. **Создание приложений, без вопросов.** Скрипт пишет каждый шаг: создаёт или находит `ewsgraph-test`,
   `ewsgraph-test-nosend` и `ewsgraph-test-delegated`, выдаёт права и согласие администратора, создаёт секреты
   на 30 дней. У `ewsgraph-test-delegated` нет прав приложения, только делегированные (`User.Read`,
   `Mail.ReadWrite`, `Mail.Send`, `Calendars.ReadWrite`, `MailboxSettings.ReadWrite`, `Contacts.ReadWrite`, `offline_access`, и
   `EWS.AccessAsUser.All`, если EWS не выключен), согласие дано сразу за всех пользователей тенанта. Адреса
   возврата: `http://localhost:8400/ewsgraph-callback` (веб, для `delegated_login.py`) и `http://localhost`
   («Мобильные и настольные приложения», для `O365InteractiveConfiguration`).
   Сразу после создания Entra ID иногда отвечает «объект не найден»: скрипт сам повторяет запрос
   (строки «retrying in 5 s» — это нормально).
4. **Второе окно браузера: вход в Exchange Online.** Тот же администратор. Экрана разрешений здесь, скорее всего,
   не будет (**не проверено**). Эта часть запускается отдельным процессом PowerShell (модули Exchange и Graph
   мешают друг другу в одном процессе), поэтому вход второй.
   - Если Exchange спросит про `Enable-OrganizationCustomization` или «Are you sure?», ответьте `Y`: это разовый
     переключатель для новых тенантов, он ничего не ломает.
5. **Итог.** Скрипт пишет `.env.live` (права только у вас, `chmod 600`) и печатает блок между строками
   `==== Send these lines back ====`. Секретов в этом блоке нет.

Если окно браузера не открылось или вход завис, запустите с `-UseDeviceCode`: Терминал покажет код и адрес
`https://microsoft.com/devicelogin`, откройте его в любом браузере и введите код (**не проверено** на macOS).

### 3.3 Параметры

| Параметр | Что делает |
|---|---|
| `-Mailbox адрес` | тестовый ящик с лицензией; по умолчанию значение из `.env.live`, иначе ваш администратор |
| `-Mailbox2 адрес` | второй ящик (`EWSGRAPH_MAILBOX_2`); `-NoMailbox2` убирает |
| `-OutOfScopeMailbox адрес` | ящик для теста 403, раздел 7; `-NoOutOfScopeMailbox` выключает этот режим |
| `-CreateSharedMailboxes` | создать ящики из `-Mailbox2` / `-OutOfScopeMailbox` как общие (shared), лицензия не нужна |
| `-CreateDistributionLists` | создать списки рассылки `ewsgraph-dl-nested` (в нём ящик) и `ewsgraph-dl` (ящик, комната и `ewsgraph-dl-nested`) для `account.protocol.expand_dl()` / `resolve_names()` и шага `directory` сверки. `teardown.ps1` их удаляет |
| `-CreateRooms` | создать комнату `ewsgraph-room-1` и список комнат `ewsgraph-rooms` с ней (лицензия не нужна) для теста `account.protocol.get_roomlists()` / `get_rooms()`; Graph `/places` показывает новый список не сразу. `teardown.ps1` их удаляет |
| `-SecretDays N` | срок новых секретов, от 1 до 180 дней, по умолчанию 30 |
| `-RotateSecrets` | создать новые секреты, даже если старые ещё действуют |
| `-SkipEws` | без EWS: забрать у приложения `full_access_as_app`, настройки EWS в Exchange не трогать, `EWSGRAPH_EWS_ENABLED=0` |
| `-UseDeviceCode` | вход по коду вместо окна браузера |
| `-TenantId` | id или домен тенанта, если ваша учётная запись видит несколько тенантов |

Справка в самом PowerShell: `pwsh -Command 'Get-Help ./tools/tenant/setup.ps1 -Detailed'`.

### 3.4 Повторный запуск

Безопасен, его и надо делать после любой ошибки. Скрипт находит приложения по имени, добавляет недостающие права
и убирает лишние, ящики проверяет заново. Секреты из `.env.live` сохраняются, пока до конца их срока больше двух
дней; иначе создаются новые, а старые секреты, созданные этим скриптом, удаляются. Выбранные ранее ящики
(`-Mailbox2`, `-OutOfScopeMailbox`) запоминаются в `.env.live`, повторять параметры не нужно.

Служебные файлы (без секретов) скрипт кладёт в `tools/tenant/out/`: `state.json` (id приложений, id секретов,
созданные ящики) и JSON-файлы шага Exchange. Папка в `.gitignore`, как и `.env.live`.

## 4. Что прислать обратно

Только блок, который `setup.ps1` печатает в конце, между строками `====`: домен тенанта, tenant id, два client id,
адреса ящиков, режим прав, состояние EWS, сроки секретов, предупреждения и ошибки. Ни одно из этих значений не секрет.

**Никогда не присылайте** `.env.live`, значения `EWSGRAPH_CLIENT_SECRET` / `EWSGRAPH_NOSEND_CLIENT_SECRET`,
пароль администратора и коды из Authenticator. Вывод `check_env.py` и `ewsgraph doctor` секретов не содержит,
его можно присылать целиком.

## 5. Проверка: `check_env.py` и `ewsgraph doctor`

Подождите 2–5 минут после первого запуска `setup.ps1`: новое приложение и секрет доходят до серверов входа
не сразу (ошибки `AADSTS700016` или `AADSTS7000215` в первые минуты нормальны).

```sh
.venv/bin/python tools/tenant/check_env.py
```

Проверяет `.env.live` так же, как его читают живые тесты (`load_live_config`): все ли значения на месте и в правильном
виде, какие необязательные тесты включены, не истёк ли секрет, не вставлен ли «идентификатор секрета» вместо
его значения, не перекрывают ли файл переменные окружения в этом Терминале. Секреты не печатает.
Код выхода: 0 — готово, 1 — есть проблемы (каждая названа).

```sh
.venv/bin/python tools/tenant/check_env.py --doctor
```

То же, а потом `ewsgraph doctor` для `ewsgraph-test`: получает токен, читает из него права и делает один запрос
к ящику. Секрет передаётся через переменную окружения, а не в командной строке. Ожидаемо: `Result: ready (exit code 0)`.
В режиме теста 403 (раздел 7) ожидаемо `could not verify (exit code 3)`: права тогда даёт RBAC в Exchange, а его
в токене не видно.

```sh
.venv/bin/python tools/tenant/check_env.py --doctor --nosend
```

`doctor` для `ewsgraph-test-nosend`. Здесь **правильный** результат — `could not verify (exit code 3)`: `Mail.Send`
помечен `UNSEEN` (нет в токене), потому что этому приложению право на отправку специально не дали. Код 3, а не 1:
по токену `doctor` не видит права из RBAC for Applications, поэтому не может утверждать, что отправка запрещена.
Что отправка действительно не проходит, проверяет живой тест (раздел 6). Проверено на тенанте 11.11.2026.

Если нужен `doctor` вручную (то же самое):

```sh
set -a; source .env.live; set +a
.venv/bin/ewsgraph doctor --tenant-id "$EWSGRAPH_TENANT_ID" --client-id "$EWSGRAPH_CLIENT_ID" --mailbox "$EWSGRAPH_MAILBOX"
```

(`ewsgraph doctor` берёт секрет из `EWSGRAPH_CLIENT_SECRET`. После этого закройте окно Терминала: секрет остаётся
в переменных окружения этого окна.)

## 6. Живые тесты и сверка с exchangelib

Из корня проекта, когда `check_env.py --doctor` показал готовность:

```sh
.venv/bin/pytest -m live tests/live
```

Тесты идут по одному (один платный ящик, не больше 4 запросов одновременно), каждое письмо и папка получают уникальный
префикс и удаляются в конце, даже при ошибке. Наблюдения пишутся в `tests/live/out/*.json`; эти файлы и вывод
pytest пришлите обратно (секретов в них нет; адреса тестового ящика могут быть).

Сверка `exchangelib` (EWS) и `ewsgraph` (Graph) на одном ящике, только чтение; нужна строка `EWSGRAPH_EWS_ENABLED=1`
в `.env.live` (её ставит `setup.ps1`, если настройка EWS прошла):

```sh
.venv/bin/python tools/compare_ews/compare.py
.venv/bin/python tools/compare_ews/compare.py --list-steps     # какие шаги есть
```

Подробности и коды выхода — в начале `tools/compare_ews/compare.py`. Запись ответов Graph для офлайн-тестов
(поток T3): `.venv/bin/python -m tools.record.record`, см. `tools/record/`.

Перед сверкой отправьте самому себе несколько писем через outlook.office.com, чтобы было что сравнивать, и не
трогайте ящик во время прогона. Шаги `msg_folder_root_walk`, `inbox_walk`, `tree_glob_*` и `tree_text` сравнивают
дерево папок; им нужны вложенные папки, например `ewsgraph-tree` в корне ящика с подпапками на двух уровнях (имя без
квадратных скобок: в шаблоне `glob` скобки означают набор символов). Календари, контакты и другие не почтовые папки
EWS показывает, а Graph нет: сверка их пропускает и перечисляет в заметке. Шаги `inbox_search_*` ищут слово
`compare` (строка запроса, `filter("compare")`): нужны письма со словом «compare» в теме, например
`[ewsgraph-compare] …`. Новое письмо поиск находит не сразу, а через несколько секунд после доставки: дайте ящику
постоять перед сверкой.

### 6.1 Вход от имени пользователя

Тесты `tests/live/test_delegated.py` работают от имени пользователя тестового ящика. Для них нужен его refresh
token. Один раз после `setup.ps1`:

```sh
.venv/bin/python tools/tenant/delegated_login.py
```

Откроется страница входа Microsoft. Войдите как владелец тестового ящика: пароль и MFA вводите вы, скрипт их не
видит. Microsoft вернёт браузер на `http://localhost:8400/ewsgraph-callback`, скрипт обменяет код через
`OAuth2AuthorizationCodeCredentials` и сохранит refresh token в `tools/tenant/out/delegated-token.json` (права
только у вас; `teardown.ps1` его удаляет). Ни токен, ни секрет скрипт не печатает. Без этого файла тесты
`test_delegated.py` пропускаются.

- `--check`: проверить, что сохранённый токен ещё работает (он живёт 90 дней без использования);
- `--interactive`: войти через `O365InteractiveConfiguration` (браузер открывает MSAL) и прочитать «Входящие»,
  ничего не сохраняя.

## 7. Необязательно: тест 403 (ящик вне RBAC-scope)

Проверяет, что `ewsgraph` превращает отказ Exchange (`403`) в понятную ошибку с подсказкой (PLAN.md, «План тестов», п. 4).

**Почему нужен отдельный режим.** Права, выданные в Entra ID (как в разделе 3), действуют на все ящики тенанта.
Ограничение «только эти ящики» делает RBAC for Applications в Exchange, но права из Entra ID и из RBAC
складываются (PLAN.md, «Вход и права»): пока у приложения есть `Mail.ReadWrite` в Entra ID, ограничение не работает.
Поэтому в этом режиме `setup.ps1`:

1. создаёт в Exchange область (management scope) `ewsgraph-test-scope` только с тестовыми ящиками (`-Mailbox` и `-Mailbox2`);
2. даёт `ewsgraph-test` в этой области роли `Application Mail.ReadWrite`, `Application Mail.Send`,
   `Application Calendars.ReadWrite`, `Application MailboxSettings.ReadWrite`, `Application Contacts.ReadWrite`;
3. **только после этого** забирает у `ewsgraph-test` права Microsoft Graph в Entra ID (если шаг 2 не удался,
   права остаются, а тест 403 остаётся выключенным);
4. пишет ящик в `EWSGRAPH_OUT_OF_SCOPE_MAILBOX`.

Запуск (общий ящик создастся сам, лицензия не нужна; имя придумайте любое в домене вашего тенанта):

```sh
pwsh ./tools/tenant/setup.ps1 -OutOfScopeMailbox ewsgraph-outside@<ваше-имя>.onmicrosoft.com -CreateSharedMailboxes
```

- В конце скрипт покажет строки `RBAC check: … InScope=True/False` (команда `Test-ServicePrincipalAuthorization`):
  для тестового ящика ожидается `True`, для внешнего `False`.
- **Подождите от 30 минут до 2 часов**: Exchange применяет изменения RBAC с задержкой. До этого живые тесты могут
  получать 403 и на тестовом ящике.
- `doctor` в этом режиме отвечает `could not verify (exit code 3)` — так и должно быть.
- Если внешний ящик всё равно доступен (тест 403 падает, потому что ошибки нет), повторите с `-SkipEws`: так скрипт
  заберёт и EWS-право `full_access_as_app`. **Не проверено**, влияет ли оно на Graph; сверка с exchangelib в этом
  случае выключится.
- Вернуть обычный режим (права в Entra ID на весь тенант, тест 403 выключен):

  ```sh
  pwsh ./tools/tenant/setup.ps1 -NoOutOfScopeMailbox
  ```

## 8. Удаление всего в конце

1. Удалить приложения и настройки:

   ```sh
   pwsh ./tools/tenant/teardown.ps1
   ```

   Скрипт покажет список и спросит подтверждение (введите `yes`). Два входа, как при настройке. Удаляет:
   - в Exchange Online: роли и область RBAC, регистрацию приложений в Exchange, client id из списка разрешённых
     для EWS, общие ящики, которые создал `setup.ps1` (ящики с лицензией не трогает никогда);
   - в Entra ID: все три приложения `ewsgraph-test`, `ewsgraph-test-nosend` и `ewsgraph-test-delegated` (все с
     такими именами) и их
     служебные записи; затем окончательно стирает приложения из «удалённых» (иначе они хранятся 30 дней);
   - на диске: `.env.live` и `tools/tenant/out/`.

   Если что-то не удалилось, файлы остаются, а повторный запуск доделает остальное. Параметры: `-KeepMailboxes`,
   `-KeepEnvFile`, `-SkipExchange` (только приложения), `-Yes` (без вопроса).

   Не удаляются: настройка `EwsEnabled=True` в организации и в ящике и запись «Microsoft Graph Command Line Tools»
   в корпоративных приложениях (её создаёт сам вход PowerShell). Вместе с тенантом они исчезнут сами.

2. Если хотите удалить и пользователей, которых создавали вручную: admin.microsoft.com → «Пользователи».

3. **Отменить пробную подписку до конца пробного месяца, иначе спишут деньги.** **Не проверено** (интерфейс
   меняется): [admin.microsoft.com](https://admin.microsoft.com) → «Выставление счетов» (Billing) →
   «Ваши продукты» (Your products) → Microsoft 365 Business Basic → выключить «Периодическое выставление счетов»
   (Recurring billing) или «Отменить подписку» (Cancel subscription). Проверьте дату окончания пробного периода
   там же и запишите её. Лучше выключить автопродление в первый же день: пробный период при этом работает до конца.

4. После отмены Microsoft сначала отключает подписку, а данные стирает позже, примерно через 90 дней
   (**не проверено**). Ничего делать не нужно.

## 9. Если что-то пошло не так

| Сообщение | Что делать |
|---|---|
| `pwsh: command not found` | закройте и откройте Терминал; проверьте `brew info powershell` |
| `PowerShell modules are missing or too old` | выполните команду, которую скрипт напечатал, и запустите снова |
| `Untrusted repository` | ответьте `A` |
| окно входа не открылось, вход завис | запуск с `-UseDeviceCode` |
| `Authorization_RequestDenied`, `Insufficient privileges` | вошли не тем пользователем: нужен глобальный администратор |
| `The sign-in did not grant: …` | на экране разрешений нажали «Отмена»; запустите снова и нажмите «Принять» |
| `Could not load file or assembly … Microsoft.Identity.Client` | конфликт модулей: `Update-Module Microsoft.Graph.Authentication`, `Update-Module ExchangeOnlineManagement`, новое окно Терминала |
| `The service principal of 'Office 365 Exchange Online' … is not in this tenant` | Exchange ещё не подготовлен (лицензия назначена только что): подождите час; или `-SkipEws` |
| `The mailbox … was not found` | у пользователя нет лицензии или ящик ещё создаётся: раздел 1, шаг 2 |
| `Enable-OrganizationCustomization` | скрипт запускает его сам; если ошибка повторилась, подождите 30–60 минут и запустите снова |
| `Set-OrganizationConfig has no EWSAllowedAppIDs parameter` | пришлите строку `Ews* parameters: …` из итога: имя параметра списка EWS у Microsoft другое |
| `doctor`: `AADSTS700016` или `AADSTS7000215` | приложение или секрет ещё не дошли до серверов: подождите 5 минут |
| `check_env.py`: `… expired on …` | `pwsh ./tools/tenant/setup.ps1 -RotateSecrets` |
| сверка с exchangelib: 401/403 от EWS | EWS выключен в тенанте; пришлите итог `setup.ps1` и вывод `pwsh -Command 'Connect-ExchangeOnline; Get-OrganizationConfig \| Format-List Ews*'` |

## 10. Что проверено без тенанта

- `tools/tenant/check_env.py` полностью покрыт тестами (`.venv/bin/pytest tools/tenant`): разбор файла совпадает с
  `load_live_config`, секреты не печатаются ни в каком сообщении, `--doctor` передаёт секрет только через окружение.
- Тест сверяет, что `setup.ps1` пишет каждую переменную, которую читает `src/ewsgraph/testing/live.py`.
- PowerShell-скрипты на этой машине не запускались и не разбирались настоящим парсером (PowerShell не установлен).
  Тест делает только лексическую проверку: скобки, кавычки, конструкции вида `"$x:"` и `"$x?"`, которые PowerShell
  понимает не так, как кажется, и отсутствие вывода переменных с секретами. Если `pwsh` установлен, тот же тест
  дополнительно разбирает скрипты парсером PowerShell (без входа и без сети).

## 11. Не проверено (список для первого запуска)

Названия команд, параметры, идентификаторы и поведение ниже взяты из документации Microsoft и по памяти.
Каждое место, где скрипт не уверен, он проверяет сам во время работы, если это возможно (отмечено «проверяется»).

**Установка.** Проверено 10.11.2026: `brew install powershell` (формула, PowerShell 7.6.9), модули
Graph.Authentication 2.41.2 и ExchangeOnlineManagement 3.10.1 ставятся и загружаются, все четыре `.ps1` разбираются
без синтаксических ошибок. Ещё не проверено: хватает ли минимальных версий (Graph.Authentication ≥ 2.0,
ExchangeOnlineManagement ≥ 3.2) и что модули Graph и Exchange конфликтуют в одном процессе (скрипт всё равно их разделяет).

**Microsoft Graph PowerShell.** `Connect-MgGraph` с `-Scopes`, `-ContextScope Process`, `-TenantId`, `-UseDeviceCode`,
`-NoWelcome` (проверяется, есть ли параметр); поля `Get-MgContext`: `Account`, `TenantId`, `Scopes`;
`Invoke-MgGraphRequest -OutputType PSObject` с телом-строкой JSON и `-ContentType`; `Disconnect-MgGraph`.

**Graph REST v1.0** (сами адреса стабильны и документированы, но нами не вызывались): `GET /organization`;
`GET/POST /applications`, `PATCH/DELETE /applications/{id}`, `$filter=displayName eq '…'`;
`POST /applications/{id}/addPassword` и `/removePassword`; `GET/POST /servicePrincipals`, `$filter=appId eq '…'`,
`DELETE /servicePrincipals/{id}`; `GET/POST /servicePrincipals/{id}/appRoleAssignments`, `DELETE …/{assignmentId}`;
`DELETE /directory/deletedItems/{id}`.

**Поведение Graph и Entra ID.** Что назначение роли приложения (`appRoleAssignments`) равно кнопке
«Предоставить согласие администратора» в портале. Задержка репликации после создания приложения (скрипт
повторяет до 8 раз через 5 секунд). Что токен выдаётся и без прав Graph в Entra ID (режим теста 403, права из RBAC).
Что разрешение Exchange `full_access_as_app` не даёт доступа к ящикам через Graph (важно для теста 403).

**Идентификаторы.** Application ID ресурсов, одинаковые во всех тенантах: Microsoft Graph
`00000003-0000-0000-c000-000000000000`, Office 365 Exchange Online `00000002-0000-0ff1-ce00-000000000000`
(Microsoft Learn, «Verify first-party Microsoft applications in sign-in reports»; проверяется по отображаемому
имени). ID прав не зашиты: скрипт ищет их по имени (`Mail.ReadWrite`, `Mail.Send`, `Calendars.ReadWrite`,
`MailboxSettings.ReadWrite`, `Contacts.ReadWrite`, `Place.Read.All`, `User.Read.All`, `GroupMember.Read.All`,
`Tasks.ReadWrite.All`, `full_access_as_app`) в `appRoles` ресурса и останавливается, если имени нет.

**Exchange Online PowerShell.** `Connect-ExchangeOnline` с `-UserPrincipalName`, `-ShowBanner:$false`, `-Device`
на macOS; `Get-EXOMailbox -Identity` (поля `PrimarySmtpAddress`, `RecipientTypeDetails`);
`New-Mailbox -Shared -Name -Alias -DisplayName -PrimarySmtpAddress`; `Remove-Mailbox`;
`Get-OrganizationConfig` / `Set-OrganizationConfig -EwsEnabled $true`; поле `EwsApplicationAccessPolicy`;
`Get-CASMailbox` / `Set-CASMailbox -EwsEnabled $true`; `Enable-OrganizationCustomization` (запускается, только если
Exchange сам о нём просит).

**Список разрешённых приложений EWS — главная неизвестная.** PLAN.md называет его `EWSAllowedAppIDs`. Скрипт ищет
параметр с таким именем у `Set-OrganizationConfig` (проверяется), читает текущий список из одноимённого поля
`Get-OrganizationConfig`, добавляет client id и записывает весь список целиком (массивом, или строкой через запятую,
если параметр строковый). Не проверены: имя параметра, имя поля, формат значения, нужен ли ещё какой-то переключатель.
Если параметра нет, скрипт печатает все параметры `Ews*` — пришлите эту строку.

**RBAC for Applications.** `Get/New/Remove-ServicePrincipal` (`-AppId`, `-DisplayName`; id приложения в
`-ObjectId` или `-ServiceId`, проверяется, какой есть; поле `Identity` для удаления);
`Get/New/Set/Remove-ManagementScope` с `-RecipientRestrictionFilter "PrimarySmtpAddress -eq '…' -or …"`;
`Get/New/Remove-ManagementRoleAssignment -Name -App -Role -CustomResourceScope` (что принимает `-App`: скрипт
пробует id служебной записи Entra ID, потом client id); имена ролей `Application Mail.ReadWrite`,
`Application Mail.Send`, `Application Calendars.ReadWrite`, `Application MailboxSettings.ReadWrite`,
`Application Contacts.ReadWrite`; `Test-ServicePrincipalAuthorization -Identity <client id> -Resource <ящик>` и его поля `RoleName`, `InScope`.
Задержка применения 30 минут – 2 часа (PLAN.md).

**Ящики.** Что общий ящик без лицензии доступен через Graph в режиме приложения (PLAN.md: «не проверено»).
Что у созданного общего ящика вход (UPN) совпадает с адресом (так должно быть в домене `onmicrosoft.com`).

**Пробный период и оплата.** Путь в admin.microsoft.com к автопродлению и отмене; что выключенное автопродление
не обрывает пробный месяц; что первому пользователю лицензия назначается сама; сроки хранения данных после отмены.
